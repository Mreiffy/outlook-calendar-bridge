#!/usr/bin/env python3
import argparse
import copy
import fcntl
import hashlib
import json
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path
import plistlib
import re
import subprocess
import sys
import tempfile
import time
from uuid import UUID
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import two_way
import availability
import delta_sync
import direct_graph

RESOURCES = Path(__file__).resolve().parent


def support_folder(library):
    """Stay with the folder an earlier release created. Moving it could strand Busy blocks in Outlook."""
    current, earlier = library / "Syncalo", library / "Outlook Calendar Bridge"
    return earlier if earlier.is_dir() and not current.is_dir() else current


SUPPORT = support_folder(Path.home() / "Library" / "Application Support")
TOOLS = SUPPORT / "tools"
STATE = SUPPORT / "state"
CONFIG = STATE / "config.json"
SNAPSHOT = STATE / "events.json"
STATUS = STATE / "status.json"
LEGACY_AGENT = "local.outlook-calendar-bridge"
UTC = timezone.utc
ZONES = json.loads((RESOURCES / "windows-zones.json").read_text(encoding="utf-8"))
NATIVE = None


class BridgeError(Exception):
    pass


def atomic_write(path, data):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as tmp:
        tmp.write(data)
        # Receipts must survive a power loss. A half-written ledger would strand Busy blocks in Outlook.
        tmp.flush()
        os.fsync(tmp.fileno())
        tmp_path = Path(tmp.name)
    try:
        tmp_path.replace(path)
    finally:
        tmp_path.unlink(missing_ok=True)


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path, value):
    atomic_write(path, (json.dumps(value, indent=2) + "\n").encode())


def config():
    if not CONFIG.exists():
        raise BridgeError("Open Syncalo to connect your account.")
    return read_json(CONFIG)


def timestamp():
    return datetime.now(UTC).isoformat(timespec="seconds")


def parse_date(value):
    # Microsoft Graph can return seven fractional-second digits and no offset.
    iso = re.sub(r"(\.\d{6})\d+", r"\1", value["dateTime"]).replace("Z", "+00:00")
    date = datetime.fromisoformat(iso)
    if date.tzinfo is None:
        name = value["timeZone"]
        date = date.replace(tzinfo=ZoneInfo(ZONES.get(name, name)))
    return date


def event_date(value, original_zone, all_day):
    date = parse_date(value)
    if all_day:
        # Graph usually returns a nominal midnight for all-day dates. If it
        # returns a converted instant, recover the date in the source zone.
        if any((date.hour, date.minute, date.second, date.microsecond)) and original_zone:
            try:
                date = date.astimezone(ZoneInfo(ZONES.get(original_zone, original_zone)))
            except (ZoneInfoNotFoundError, ValueError):
                # Legacy custom Windows zones have no standard mapping.
                pass
        return date.strftime("%Y%m%d")
    return date.astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")


def event_dates(event, fallback_zone=None):
    all_day = event.get("isAllDay", False)
    start = event_date(event["start"], event.get("originalStartTimeZone") or fallback_zone, all_day)
    end = event_date(event["end"], event.get("originalEndTimeZone") or fallback_zone, all_day)
    if all_day and start == end:
        # Some single-day events have the same nominal date at both ends.
        end = (datetime.strptime(start, "%Y%m%d") + timedelta(days=1)).strftime("%Y%m%d")
    return start, end


def outlook_reminder(event):
    enabled = event.get("isReminderOn")
    if enabled is False:
        return {"minutesBeforeStart": None}
    minutes = event.get("reminderMinutesBeforeStart")
    if enabled is True and type(minutes) is int and 0 <= minutes <= 2**31 - 1:
        return {"minutesBeforeStart": minutes}
    # Missing Graph fields leave the existing Apple alert alone.
    return None


def normalize_events(events, writable=False):
    normalized = {}
    for event in events:
        if event.get("isCancelled"):
            continue
        uid = hashlib.sha256(event["id"].encode()).hexdigest()
        all_day = event.get("isAllDay", False)
        start, end = event_dates(event)
        private = event.get("sensitivity") in {"private", "confidential", "personal"}
        normalized[uid] = {
            "uid": uid,
            "title": "Private event" if private else (event.get("subject") or "Untitled event"),
            "location": None if private else ((event.get("location") or {}).get("displayName") or None),
            "start": start,
            "end": end,
            "allDay": all_day,
            "free": event.get("showAs") == "free",
            "reminder": outlook_reminder(event),
            "link": None if private else event.get("webLink"),
            "joinLink": None if private else (event.get("onlineMeeting") or {}).get("joinUrl"),
        }
        if writable:
            kind = "appointment"
            is_invited = event.get("isOrganizer") is False
            if private:
                kind = "private"
            elif is_invited:
                kind = "invitation"
            elif event.get("type") != "singleInstance":
                kind = "series"
            elif event.get("isOrganizer") is not True:
                kind = "readOnly"
            elif event.get("bridgeHasGuests"):
                kind = "organizedMeeting"
            key = event.get("changeKey")
            normalized[uid].update(
                graphId=event["id"], kind=kind, version=event.get("@odata.etag") or (f'W/"{key}"' if key else ""),
                transaction=event.get("transactionId"),
                response=(event.get("responseStatus") or {}).get("response"),
                meeting=is_invited or bool(event.get("bridgeHasGuests")),
            )
    return [normalized[uid] for uid in sorted(normalized)]


def graph_events(settings, interactive, start, end, changes=None, *, availability_only=False, include_mirror=False):
    kwargs = dict(availability_only=availability_only, include_mirror=include_mirror)
    if (changes is not None or settings.get("two_way") or interactive
            or (availability_only and not include_mirror)):
        return graph_request(settings, interactive, start, end, changes, **kwargs)

    def full(a, b):
        return graph_request(settings, False, a, b, **kwargs)

    def delta(a, b, cursor):
        return graph_request(settings, False, a, b, delta={"cursor": cursor}, **kwargs)

    mode = "combined" if include_mirror else "view"
    return delta_sync.view(STATE / "calendar-delta.json", account_key(settings), mode, start, end,
                           delta, full, parse_date, write_json, int(time.time()))


def graph_request(settings, interactive, start, end, changes=None, *, availability_only=False,
                  include_mirror=False, delta=None):
    if NATIVE is not None:
        try:
            return NATIVE.run(settings, start, end, changes, availability_only, include_mirror, delta)
        except direct_graph.GraphError as error:
            raise BridgeError(str(error)) from None
        except (ValueError, KeyError, TypeError) as error:
            if str(error) == "Account mismatch":
                raise BridgeError("Account mismatch") from None
            raise BridgeError("The calendar response could not be processed.") from None
    with tempfile.TemporaryDirectory(dir=STATE) as tmp:
        output = Path(tmp) / "events.json"
        command = [str(TOOLS / "powershell/pwsh"), "-NoProfile"]
        if not interactive:
            command.append("-NonInteractive")
        command.extend(["-File", str(RESOURCES / "graph.ps1"),
                        "-ModulePath", str(TOOLS / "graph/Microsoft.Graph.Authentication.psd1"),
                        "-Tenant", settings["tenant"], "-Account", settings["account"],
                        "-OutputFile", str(output), "-Start", start, "-End", end])
        env = dict(os.environ, POWERSHELL_TELEMETRY_OPTOUT="1", POWERSHELL_UPDATECHECK="Off",
                   NO_COLOR="1", TERM="dumb")
        if availability_only:
            command.append("-Availability")
            if include_mirror:
                command.append("-IncludeMirror")
        elif settings.get("two_way"):
            command.append("-WriteAccess")
        elif (STATE / "busy-blocks.json").exists():
            command.append("-IncludeTransactions")
        if delta is not None:
            request = Path(tmp) / "delta.json"
            write_json(request, delta)
            command.extend(["-DeltaFile", str(request)])
        if changes is not None:
            if not (settings.get("two_way") or availability_only):
                raise BridgeError("Enable two-way sync to update Outlook.")
            requests = Path(tmp) / "changes.json"
            write_json(requests, changes)
            command.extend(["-ChangesFile", str(requests)])
        if interactive:
            error_marker = ""
            with subprocess.Popen(command, env=env, stdout=subprocess.PIPE,
                                  stderr=subprocess.STDOUT, text=True, errors="replace") as process:
                for line in process.stdout:
                    if line.startswith("OUTLOOK_BRIDGE_FAILURE: "):
                        error_marker = line.strip().partition(": ")[2]
                    else:
                        print(line, end="", flush=True)
                return_code = process.wait()
        else:
            try:
                result = subprocess.run(command, env=env, stdin=subprocess.DEVNULL,
                                        capture_output=True, check=False, timeout=180 if delta and not delta["cursor"] else 90)
                return_code = result.returncode
                marker = re.search(rb"(?m)^OUTLOOK_BRIDGE_FAILURE: ([^\r\n]+)", result.stderr)
                error_marker = marker.group(1).decode() if marker else ""
            except subprocess.TimeoutExpired as exc:
                raise BridgeError("The Outlook calendar request timed out.") from exc
        if return_code or not output.exists():
            safe_marker = re.fullmatch(r"(Sign-in|Account mismatch|Calendar read|Calendar write)( \(AADSTS[0-9]+\))?", error_marker)
            detail = f" ({safe_marker.group(0)})" if safe_marker else ""
            raise BridgeError(f"Microsoft Graph could not sync the calendar{detail}.")
        events = read_json(output)
        if delta is not None:
            return events
        if not isinstance(events, list):
            raise BridgeError("Microsoft Graph returned an unexpected calendar response.")
        return events


def save_snapshot(settings, start, end, attempt, events):
    fetched_at = timestamp()
    write_json(SNAPSHOT, {"accountKey": account_key(settings), "windowStart": start, "windowEnd": end,
                          "fetchedAt": fetched_at, "events": events})
    write_json(STATUS, {"attempt": attempt, "last_success": fetched_at, "events": len(events)})


def update_snapshot(settings, interactive=False):
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        if CONFIG.exists():
            saved = config()
            if saved.get("two_way"):
                settings = {**settings, "two_way": True}
            if "busySelection" in saved:
                settings = {**settings, "busySelection": saved["busySelection"]}
        previous = read_json(STATUS) if STATUS.exists() else {}
        now = datetime.now(UTC)
        attempt = now.isoformat(timespec="seconds")
        start = (now - timedelta(days=30)).isoformat(timespec="seconds")
        end = (now + timedelta(days=365)).isoformat(timespec="seconds")
        try:
            events = visible_events(settings, interactive, start, end)
            save_snapshot(settings, start, end, attempt, events)
            write_json(CONFIG, settings)
        except (BridgeError, OSError, ValueError, TypeError, KeyError) as exc:
            message = str(exc) if isinstance(exc, BridgeError) else "The calendar response could not be processed."
            write_json(STATUS, {**previous, "attempt": attempt, "error": message})
            raise BridgeError(message) from exc


def account_key(settings):
    return hashlib.sha256(settings["account"].casefold().encode()).hexdigest()


def pending_test(settings):
    path = STATE / "connection-test.json"
    if path.exists():
        test = read_json(path)
        if test["accountKey"] != account_key(settings):
            raise BridgeError("The unfinished connection test belongs to a different Outlook account.")
        return test
    return None


def test_handle(test):
    return {key: test.get(key) for key in ("token", "calendarID", "start", "localID")}


def visible_events(settings, interactive, start, end):
    raw = graph_events(settings, interactive, start, end)
    return mirror_events(settings, raw, busy_ledger(settings)["holds"])


def mirror_events(settings, raw, holds):
    test = pending_test(settings)
    if test:
        raw = [row for row in raw if row.get("id") != test.get("remoteID")
               and row.get("transactionId") != test["token"]]
    if holds:
        ids = {h["id"] for h in holds.values() if h.get("id")}
        raw = [r for r in raw if not ((r["id"] in ids or r.get("transactionId") in holds)
               and r.get("sensitivity") == "private" and r.get("subject") in (None, "", "Busy", "Private event"))]
    return normalize_events(raw, bool(settings.get("two_way")))


def busy_ledger(settings):
    path = STATE / "busy-blocks.json"
    owner = account_key(settings)
    if not path.exists():
        return {"accountKey": owner, "holds": {}}
    ledger = read_json(path)
    if ledger["accountKey"] != owner:
        raise BridgeError("The Busy blocks belong to a different Outlook account.")
    return ledger


def hours_rule(value):
    if value is None:
        return None
    days, start, end = value["days"], value["start"], value["end"]
    if (not days or any(type(d) is not int or not 1 <= d <= 7 for d in days)
            or any(type(m) is not int for m in (start, end)) or not 0 <= start < 1440 or not 0 < end <= 1440 or start == end):
        raise BridgeError("Check the protected hours in Outlook Availability.")
    return {"days": sorted(set(days)), "start": start, "end": end}


def hours_argument(text):
    """Weekdays and minutes after midnight, such as 1,2,3,4,5@540-1080."""
    match = re.fullmatch(r"([1-7](?:,[1-7])*)@([0-9]{1,4})-([0-9]{1,4})", text)
    if not match:
        raise argparse.ArgumentTypeError("Use weekdays and minutes, such as 1,2,3,4,5@540-1080.")
    return {"days": [int(d) for d in match[1].split(",")], "start": int(match[2]), "end": int(match[3])}


def busy_selection(selection):
    # Older active setups shared every event. Keep that behavior until the user saves a change.
    active = selection["mode"] != "off"
    result = {**selection, "hours": hours_rule(selection.get("hours"))}
    for rule in ("includeAllDay", "includeFree"):
        result[rule] = selection.get(rule, active)
        if not isinstance(result[rule], bool):
            raise BridgeError("Check the event rules in Outlook Availability.")
    for side in ("before", "after"):
        result[side] = selection.get(side, 0)
        if type(result[side]) is not int or not 0 <= result[side] <= 120:
            raise BridgeError("Check the travel time in Outlook Availability.")
    return result


def set_busy_sources(args):
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        if args.owner != account_key(settings):
            raise BridgeError("The Outlook account changed. Reopen Outlook availability.")
        ids = sorted(set(args.calendar))
        if (args.mode == "selected") != bool(ids) or any(not i for i in ids):
            raise BridgeError("Choose at least one Apple calendar.")
        active = args.mode != "off"
        selection = busy_selection({
            "mode": args.mode, "calendars": ids, "includeAllDay": active and args.include_all_day,
            "includeFree": active and args.include_free, "hours": args.hours if active else None,
            "before": args.before if active else 0, "after": args.after if active else 0})
        if args.mode != "off":
            now = timestamp()
            # Verify delegated write consent and mailbox ownership without enabling ordinary two-way edits.
            graph_events(settings, not args.cached, now, now, changes=[], availability_only=True)
        settings["busySelection"] = selection
        write_json(CONFIG, settings)


def busy_row(row, owner, local_zone):
    def midnight(field, compact):
        zone = row.get("original" + field.capitalize() + "TimeZone") or local_zone
        try:
            timezone_for_day = ZoneInfo(ZONES.get(zone, zone))
        except (ZoneInfoNotFoundError, ValueError):
            timezone_for_day = ZoneInfo(local_zone)
        day = datetime.strptime(compact, "%Y%m%d")
        return int(day.replace(tzinfo=timezone_for_day).timestamp())
    if row.get("isAllDay"):
        start_day, end_day = event_dates(row, local_zone)
        start, end = midnight("start", start_day), midnight("end", end_day)
    else:
        start, end = (int(parse_date(row[field]).timestamp()) for field in ("start", "end"))
    return {"id": row["id"], "token": row.get("transactionId"),
            "start": start, "end": end, "showAs": row.get("showAs"), "allDay": bool(row.get("isAllDay")),
            "name": row.get("nameDigest") or availability.fingerprint(owner, row.get("subject") or ""),
            "uid": availability.fingerprint(owner, row.get("iCalUId")),
            "private": row.get("sensitivity") in ("private", "confidential", "personal"),
            "manageable": row.get("subject") == "Busy" and row.get("sensitivity") == "private"
            and row.get("showAs") == "busy" and row.get("isOrganizer") is True
            and row.get("type") == "singleInstance" and row.get("isReminderOn") is False}


def publish_busy_changes(settings, start, end, ledger, changes, status):
    """Checkpoint each batch. Yield to a fresh calendar read on a slow connection."""
    path = STATE / "busy-blocks.json"
    holds = ledger["holds"]
    if not changes:
        # A steady-state sync usually leaves the entire receipt history unchanged.
        if not path.exists() or read_json(path) != ledger:
            write_json(path, ledger)
        return
    deadline = time.monotonic() + 20
    for offset in range(0, len(changes), availability.BATCH):
        batch = changes[offset:offset + availability.BATCH]
        for change in batch:
            if change["op"] == "create":
                holds[change["key"]].setdefault("submitted", int(time.time()))
        # A lost POST response must reuse the original transaction ID.
        write_json(path, ledger)
        replies = graph_events(settings, False, start, end, changes=batch, availability_only=True)
        availability.acknowledge(batch, replies, holds, status, int(time.time()))
        write_json(path, ledger)
        if time.monotonic() >= deadline or len(replies) != len(batch) or any(not r.get("ok") for r in replies):
            break


def capture_time(capture):
    now = int(time.time())
    if not capture["start"] <= now < capture["end"] or abs(now - capture["capturedAt"]) > 300:
        raise BridgeError("The Apple Calendar availability needs a fresh read.")
    return now


def outlook_uids(ledger, rows, now):
    # Exchange and subscriptions can lag behind cancellations in Outlook.
    # Retain only local digests to recognize those copies on later refreshes.
    known = {uid: expiry for uid, expiry in ledger.get("outlookUIDs", {}).items() if expiry > now}
    for row in rows:
        uid = row.get("uid")
        if uid and row["end"] > now:
            known[uid] = max(known.get(uid, 0), row["end"] + 30 * availability.DAY)
    return known


def preview_busy(ticket):
    """Show what a selection would do. Nothing is written to Outlook or to the saved records."""
    ticket = str(UUID(ticket))
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        capture = read_json(STATE / f"busy-capture-{ticket}.json")
        if capture["accountKey"] != account_key(settings):
            raise BridgeError("The Outlook account changed. Reopen Outlook availability.")
        capture["selection"] = busy_selection(capture["selection"])
        now = capture_time(capture)
        ledger = busy_ledger(settings)
        holds = copy.deepcopy(ledger["holds"])
        # Until availability is on, preview with the permission the user already granted.
        writing = settings.get("busySelection", availability.OFF)["mode"] != "off" or bool(holds)
        start, end = (datetime.fromtimestamp(capture[side], UTC).isoformat() for side in ("start", "end"))
        raw = graph_request(settings, False, start, end, availability_only=writing)
        now = capture_time(capture)
        rows = [busy_row(r, capture["accountKey"], capture["zone"]) for r in raw if not r.get("isCancelled")]
        known = outlook_uids(ledger, rows, now)
        neutral = {key: expiry for key, expiry in ledger.get("appleNeutral", {}).items() if expiry > now}
        originals, _ = availability.observed_holds(rows, copy.deepcopy(holds))
        spans = availability.desired_spans(capture, originals, holds, now, known, dict(neutral))
        changes, _ = availability.plan(capture, rows, holds, now, known, neutral)
        return {"blocks": len(spans), "add": sum(c["op"] == "create" for c in changes),
                "remove": sum(c["op"] == "delete" for c in changes),
                "next": [{"start": a, "end": b} for a, b in spans[:5]]}


def sync_busy(ticket, refresh=False, adopt=False):
    ticket = str(UUID(ticket))
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        owner = account_key(settings)
        capture = read_json(STATE / f"busy-capture-{ticket}.json")
        capture["selection"] = busy_selection(capture["selection"])
        selection = busy_selection(settings.get("busySelection", availability.OFF))
        if (capture["accountKey"] != owner or capture["selection"] != selection
                or selection["mode"] == "off" and capture["events"]):
            raise BridgeError("The availability selection changed. Refresh it before syncing.")
        now = capture_time(capture)
        ledger = busy_ledger(settings)
        holds = ledger["holds"]
        if adopt or selection["mode"] != "off" or any(not h.get("retired") and h["end"] > now for h in holds.values()):
            # The view-only mirror and availability can use the same paged calendarView.
            # Two-way reconciliation needs its own versions and a fresh read after edits.
            combined = refresh and not settings.get("two_way")
            lower, upper = capture["start"], capture["end"]
            if combined:
                lower = now - 30 * availability.DAY
                upper = max(upper, now + 365 * availability.DAY)
            start, end = (datetime.fromtimestamp(t, UTC).isoformat() for t in (lower, upper))
            attempt = timestamp()
            raw = graph_events(settings, False, start, end, availability_only=True, include_mirror=combined)
            # The Mac may have slept during the download. Never publish a stale capture.
            now = capture_time(capture)
            rows = [busy_row(r, owner, capture["zone"]) for r in raw if not r.get("isCancelled")]
            if adopt:
                availability.adopt(owner, rows, holds, now)
            if combined:
                save_snapshot(settings, start, end, attempt, mirror_events(settings, raw, holds))
            known = outlook_uids(ledger, rows, now)
            ledger["outlookUIDs"] = known
            neutral = {key: expiry for key, expiry in ledger.get("appleNeutral", {}).items() if expiry > now}
            ledger["appleNeutral"] = neutral
            changes, status = availability.plan(capture, rows, holds, now, known, neutral)
            changes = availability.check_sources(capture, ledger, changes)
            if combined:
                status["refreshed"] = True
            publish_busy_changes(settings, start, end, ledger, changes, status)
        else:
            status = {"blocks": 0, "confirmed": 0, "protected": 0, "pending": 0, "earlier": 0, "overlaps": []}
        status["checked"] = timestamp()
        write_json(STATE / "busy-status.json", status)
        return status


def run_connection_test(args):
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        if not settings.get("two_way"):
            raise BridgeError("Enable two-way sync before testing calendar writes.")
        token = str(UUID(args.token))
        if token != args.token or not args.calendar:
            raise BridgeError("Invalid connection test.")
        path = STATE / "connection-test.json"
        test = pending_test(settings)
        new = test is None
        if new:
            if args.action != "start":
                raise BridgeError("This connection test has already ended.")
            start = (datetime.now(UTC) - timedelta(days=2)).replace(second=0, microsecond=0)
            test = {"token": token, "accountKey": account_key(settings), "calendarID": args.calendar,
                    "start": start.isoformat(timespec="seconds")}
            # Persist ownership before either calendar receives an appointment.
            write_json(path, test)
        if (test["token"], test["calendarID"]) != (token, args.calendar):
            raise BridgeError("Finish cleaning up the previous connection test first.")
        start = datetime.fromisoformat(test["start"])
        end = start + timedelta(minutes=5)

        def request(op, *, allow_missing=False, **params):
            replies = graph_events(settings, False, test["start"], end.isoformat(), changes=[
                {"op": op, "key": token, "probe": token, **params}])
            if len(replies) != 1 or replies[0].get("key") != token:
                raise BridgeError("Microsoft did not confirm the test operation.")
            reply = replies[0]
            if op == "create" and new and reply.get("status") in (400, 401, 403):
                # Microsoft rejected this first POST. There cannot be a prior accepted attempt for this token.
                path.unlink()
            if allow_missing and reply.get("status") == 404:
                return None
            if reply.get("protected"):
                raise BridgeError("The test appointment changed or gained guests. Check it in Outlook.")
            if not reply.get("ok"):
                raise BridgeError("Microsoft did not confirm the test operation.")
            return reply

        def inspect():
            reply = request("inspect", id=test["remoteID"], allow_missing=True)
            if reply is None:
                return None
            row, = normalize_events([reply["event"]], writable=True)
            if (row["transaction"], row["graphId"], row["kind"]) != (token, test["remoteID"], "appointment") or not row["version"]:
                raise BridgeError("Microsoft could not identify the temporary appointment.")
            if not test.get("seen"):
                test["seen"] = True
                write_json(path, test)
            return row

        def read_back(expected):
            for delay in (0, 0.5, 2):
                if delay:
                    time.sleep(delay)
                row = inspect()
                if expected(row):
                    return row
            raise BridgeError("Microsoft has not confirmed the test change. Run the check again.")

        if args.action == "finish":
            if not test.get("removed"):
                raise BridgeError("Outlook cleanup is still pending.")
            path.unlink()
            return {}
        if test.get("removed"):
            if args.action != "remove":
                raise BridgeError("Finish cleaning up the previous connection test first.")
            return {}

        if not test.get("remoteID"):
            if not new:
                # A successful POST may have lost its reply. Recover its immutable ID before replaying.
                rows = graph_events(settings, False, test["start"], end.isoformat())
                matches = [row["id"] for row in rows if row.get("transactionId") == token]
                if len(matches) > 1:
                    raise BridgeError("Microsoft returned multiple test appointments. Check them in Outlook.")
                if matches:
                    test["remoteID"] = matches[0]
            if not test.get("remoteID"):
                body = {"transactionId": token, "subject": "Syncalo connection test",
                        "isReminderOn": False, "showAs": "free",
                        "start": {"dateTime": start.strftime("%Y-%m-%dT%H:%M:%S"), "timeZone": "UTC"},
                        "end": {"dateTime": end.strftime("%Y-%m-%dT%H:%M:%S"), "timeZone": "UTC"}}
                test["submittedAt"] = timestamp()
                write_json(path, test)
                test["remoteID"] = request("create", body=body)["id"]
            write_json(path, test)
        if args.action == "remove":
            row = inspect()
            if row is None and not test.get("seen") and test.get("submittedAt"):
                age = datetime.now(UTC) - datetime.fromisoformat(test["submittedAt"])
                if age < timedelta(minutes=5):
                    # A new POST can reach the event endpoint after its acknowledgement.
                    row = read_back(lambda item: item is not None)
            if row:
                request("delete", id=row["graphId"], version=row["version"], kind="appointment", allow_missing=True)
                read_back(lambda item: item is None)
            test["removed"] = True
            write_json(path, test)
            return {}

        row = read_back(lambda item: item is not None)
        if args.action == "start":
            test["initial"] = two_way.fields(row)
            write_json(path, test)
        else:
            if not args.local_id or (test.get("localID") and test["localID"] != args.local_id):
                raise BridgeError("The local test appointment changed.")
            test["localID"] = args.local_id
            write_json(path, test)
            if args.action == "push":
                if args.location != "Checked in Apple Calendar":
                    raise BridgeError("Apple Calendar did not confirm the test edit.")
                initial = test["initial"]
                uid = row["uid"]
                item = {**initial, "marker": uid, "location": args.location}
                capture = {"calendarID": args.calendar, "accountKey": test["accountKey"], "zone": "UTC",
                           "items": {args.local_id: item}}
                ledger = {"calendarID": args.calendar, "accountKey": test["accountKey"],
                          "entries": {uid: {"localId": args.local_id, "local": initial, "outlook": initial}}}
                plan = two_way.reconcile(capture, ledger, [row], {})
                changes = plan["mutations"]
                if len(changes) != 1 or changes[0]["op"] != "patch" or set(changes[0]["body"]) != {"location"}:
                    raise BridgeError("The test edit could not be synced safely.")
                body = changes[0]["body"]
            else:
                if row["location"] != "Checked in Apple Calendar":
                    raise BridgeError("The test appointment changed in Outlook.")
                body = {"location": {"displayName": "Checked in Outlook"}}
            request("patch", id=row["graphId"], version=row["version"], kind="appointment", body=body)
            row = read_back(lambda item: item and item["location"] == body["location"]["displayName"])
        return {"probe": test_handle(test), "event": row}


def sync_two_way():
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        capture = read_json(STATE / "capture.json")
        owner = account_key(settings)
        if not settings.get("two_way") or capture.get("accountKey") != owner:
            raise BridgeError("The Outlook account or two-way permission has changed.")
        ledger_path = STATE / "two-way-ledger.json"
        ledger = read_json(ledger_path) if ledger_path.exists() else {}
        receipt_path = STATE / "create-receipts.json"
        journal = read_json(receipt_path) if receipt_path.exists() else {}
        if journal and (journal["accountKey"], journal["calendarID"]) != (owner, capture["calendarID"]):
            raise BridgeError("The linked local calendar has changed. Reconnect the dedicated calendar.")
        receipts = journal.get("receipts", {})
        start, end = capture["windowStart"], capture["windowEnd"]
        decision = capture.get("decision") or {}

        def fetch():
            return visible_events(settings, False, start, end)

        remote = fetch()
        plan = two_way.reconcile(capture, ledger, remote, receipts, decision)
        changes = plan["mutations"]
        message = None
        if decision.get("choice") in ("accept", "tentativelyAccept", "decline"):
            row = next((e for e in remote if e["uid"] == decision.get("uid")), {})
            desired = {"accept": "accepted", "tentativelyAccept": "tentativelyAccepted", "decline": "declined"}
            if row.get("kind") == "invitation" and row.get("response") == desired[decision["choice"]]:
                message = "Outlook already has your response."
            elif row.get("kind") == "invitation" and row.get("version") and row["version"] == decision.get("version"):
                changes.append({"op": decision["choice"], "key": row["uid"], "id": row["graphId"],
                                "version": row["version"]})
            else:
                message = "This invitation changed. Review the latest version before replying."
        if changes:
            replies = graph_events(settings, False, start, end, changes=changes)
            requests = {change["key"]: change for change in changes}
            for reply in replies:
                action = requests[reply["key"]]
                if reply.get("ok") and action["op"] == "create":
                    receipts[action["key"]] = hashlib.sha256(reply["id"].encode()).hexdigest()
                if reply.get("ok") and action["op"] in ("accept", "tentativelyAccept", "decline"):
                    message = "Your response was sent to Outlook."
                if reply.get("stale"):
                    message = "Outlook changed during sync. Review the refreshed calendar."
                elif not reply.get("ok"):
                    message = "Outlook could not save every change. Your pending edits are kept on this Mac."
            # Keep create acknowledgements across a crash or a delayed calendarView response.
            write_json(receipt_path, {"accountKey": owner, "calendarID": capture["calendarID"], "receipts": receipts})
            remote = fetch()
            plan = two_way.reconcile(capture, ledger, remote, receipts, decision)
        if plan.pop("mutations"):
            message = message or "Pending changes will be checked on the next refresh."
        # Receipt protection is no longer needed after EventKit acknowledges the pair in its ledger.
        entries = ledger.get("entries", {})
        receipts = {key: uid for key, uid in receipts.items() if entries.get(uid, {}).get("localId") != key}
        write_json(receipt_path, {"accountKey": owner, "calendarID": capture["calendarID"], "receipts": receipts})
        fetched = timestamp()
        snapshot = {"accountKey": owner, "windowStart": start, "windowEnd": end, "fetchedAt": fetched, "events": remote}
        plan.update(ticket=capture["ticket"], calendarID=capture["calendarID"], message=message)
        write_json(STATE / "two-way-result.json", {**snapshot, "plan": plan})
        write_json(SNAPSHOT, snapshot)
        write_json(STATUS, {"attempt": fetched, "last_success": fetched, "events": len(remote)})


def retire_subscription():
    plist = Path.home() / "Library" / "LaunchAgents" / f"{LEGACY_AGENT}.plist"
    if plist.exists():
        with plist.open("rb") as handle:
            agent = plistlib.load(handle)
        if agent.get("Label") != LEGACY_AGENT or agent.get("ProgramArguments", [])[-1:] != ["serve"]:
            raise BridgeError("The earlier subscription service could not be identified.")
        target = f"gui/{os.getuid()}/{LEGACY_AGENT}"
        running = subprocess.run(["/bin/launchctl", "print", target],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode == 0
        if running:
            subprocess.run(["/bin/launchctl", "bootout", target], check=True)
        plist.unlink()
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        if CONFIG.exists():
            settings = config()
            if "feed_key" in settings:
                del settings["feed_key"]
                write_json(CONFIG, settings)
        (STATE / "calendar.ics").unlink(missing_ok=True)


def connection_settings(account, tenant):
    if CONFIG.exists():
        settings = config()
        if ((account and settings["account"].casefold() != account.casefold())
                or (tenant and settings["tenant"].casefold() != tenant.casefold())):
            raise BridgeError("This Mac is already linked to a different Outlook account.")
        return settings
    if not account or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", account):
        raise BridgeError("Enter the primary email address of your Microsoft account.")
    if tenant and not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9.-]*", tenant):
        raise BridgeError("Use a Microsoft directory ID or tenant domain for --tenant.")
    return {"account": account, "tenant": tenant or "common"}


def account_action(action, owner):
    """Only erase this installation's own state. Keep write receipts until cleanup is verified."""
    with (STATE / "sync.lock").open("a") as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        settings = config()
        if not owner or account_key(settings) != owner:
            raise BridgeError("The linked account changed.")
        if action == "reset-sync":
            (STATE / "calendar-delta.json").unlink(missing_ok=True)
            (STATE / "calendar-rows.json").unlink(missing_ok=True)
            return
        if action != "forget-local" and pending_test(settings):
            raise BridgeError("Finish the connection test before disconnecting.")
        if action == "stop-editing":
            receipts = STATE / "create-receipts.json"
            if receipts.exists() and read_json(receipts).get("receipts"):
                raise BridgeError("Some saved appointments still need confirmation. Sync again first.")
            settings["two_way"] = False
            write_json(CONFIG, settings)
            for name in ("capture.json", "two-way-ledger.json", "two-way-result.json",
                         "create-receipts.json", "calendar-delta.json", "calendar-rows.json"):
                (STATE / name).unlink(missing_ok=True)
            return
        if action == "prepare-disconnect":
            settings.update(disconnecting=True, two_way=False, busySelection=availability.OFF)
            write_json(CONFIG, settings)
            return
        local = action == "forget-local"
        if not local and (action != "disconnect" or not settings.get("disconnecting")):
            raise BridgeError("Confirm disconnect in Account settings.")
        if not local and (settings.get("busySelection", {}).get("mode") != "off" or settings.get("two_way")):
            raise BridgeError("Stop calendar writes first.")
        if not local and any(not h.get("retired") and h["end"] > time.time() for h in busy_ledger(settings)["holds"].values()):
            raise BridgeError("Upcoming Busy blocks are still linked.")
        phone = STATE / "iphone-calendar.json"
        if not local and phone.exists():
            saved = read_json(phone)
            if (saved.get("mode") != "off" or saved.get("items") or saved.get("pairing")
                    or saved.get("previous") or saved.get("needsUpdate")):
                raise BridgeError("Finish removing iCloud copies first.")
        names = {"events.json", "status.json", "calendar-delta.json", "calendar-rows.json", "busy-status.json",
                 "busy-blocks.json", "iphone-calendar.json", "mac-event-links.json",
                 "two-way-ledger.json", "two-way-result.json", "create-receipts.json",
                 "calendar.ics", "capture.json", "connection-test.json"}
        for path in STATE.iterdir():
            if path.name in names or re.fullmatch(r"busy-capture-[0-9a-f-]{36}\.json", path.name):
                path.unlink()
        CONFIG.unlink()


def connect(args):
    credentials = connection_settings(args.account, args.tenant)
    update_snapshot(credentials, interactive=not args.cached)
    print(f"Outlook is connected. {read_json(STATUS)['events']} events fetched.")


def main():
    global NATIVE
    parser = argparse.ArgumentParser(description="Mirror your Outlook calendar on this Mac.")
    commands = parser.add_subparsers(dest="command", required=True)
    maintenance = ("reset-sync", "stop-editing", "prepare-disconnect", "disconnect", "forget-local")
    for action in maintenance:
        commands.add_parser(action).add_argument("--owner", required=True)
    setup = commands.add_parser("connect")
    setup.add_argument("--tenant", help="Microsoft tenant ID or domain. Defaults to common.")
    setup.add_argument("--account", type=str.strip, help="Primary Outlook email address.")
    setup.add_argument("--cached", action="store_true", help="Try an existing Microsoft sign-in.")
    writer = commands.add_parser("enable-two-way")
    writer.add_argument("--cached", action="store_true", help="Use a previously granted calendar permission.")
    busy = commands.add_parser("set-busy-sources")
    busy.add_argument("--owner", required=True)
    busy.add_argument("--mode", required=True, choices=("off", "all", "selected"))
    busy.add_argument("--calendar", action="append", default=[])
    busy.add_argument("--include-all-day", action="store_true", help="Also reserve time for all-day Apple events.")
    busy.add_argument("--include-free", action="store_true", help="Also reserve time for events marked Free.")
    busy.add_argument("--hours", type=hours_argument, help="Protect only these weekdays and minutes, such as 1,2,3,4,5@540-1080.")
    busy.add_argument("--before", type=int, default=0, help="Minutes to reserve before each timed event.")
    busy.add_argument("--after", type=int, default=0, help="Minutes to reserve after each timed event.")
    busy.add_argument("--cached", action="store_true")
    publish = commands.add_parser("sync-busy")
    publish.add_argument("--ticket", required=True)
    publish.add_argument("--refresh", action="store_true", help="Refresh the view-only mirror from the same read.")
    publish.add_argument("--adopt", action="store_true", help="Manage Busy blocks left by an earlier installation.")
    commands.add_parser("preview-busy").add_argument("--ticket", required=True)
    probe = commands.add_parser("connection-test")
    probe.add_argument("action", choices=("start", "push", "return", "remove", "finish"))
    probe.add_argument("--calendar", required=True)
    probe.add_argument("--token", required=True)
    probe.add_argument("--local-id")
    probe.add_argument("--location")
    for name in ("install", "status", "refresh", "retire-subscription", "sync-two-way"):
        commands.add_parser(name)
    args = parser.parse_args()
    os.umask(0o077)
    if os.environ.get("CALENDAR_BRIDGE_AUTH") == "native":
        # A private pipe from the Mac app. Never put authorization in argv, the
        # environment, a file, or diagnostics. Refresh credentials stay in Keychain.
        bearer = sys.stdin.buffer.read(65536)
        if not bearer or len(bearer) == 65536:
            raise BridgeError("Microsoft sign-in required (invalid_grant).")
        NATIVE = direct_graph.Client(bearer.decode("ascii"))
    STATE.mkdir(mode=0o700, parents=True, exist_ok=True)
    if args.command in maintenance:
        account_action(args.command, args.owner)
    elif args.command == "connect":
        connect(args)
    elif args.command == "install":
        subprocess.run(["/bin/bash", str(RESOURCES / "install-tools.sh"), str(SUPPORT)], check=True)
    elif args.command == "status":
        status = read_json(STATUS) if STATUS.exists() else {}
        if CONFIG.exists():
            settings = config()
            status.update(account=settings["account"], accountKey=account_key(settings),
                          twoWay=bool(settings.get("two_way")), disconnecting=bool(settings.get("disconnecting")))
            status["busySelection"] = busy_selection(settings.get("busySelection", availability.OFF))
            now = time.time()
            status["busyCleanup"] = any(not h.get("retired") and h["end"] > now
                                        for h in busy_ledger(settings)["holds"].values())
            if test := pending_test(settings):
                status["probe"] = test_handle(test)
        print(json.dumps(status))
    elif args.command == "connection-test":
        print(json.dumps(run_connection_test(args)))
    elif args.command == "enable-two-way":
        update_snapshot({**config(), "two_way": True}, interactive=not args.cached)
        print("Two-way calendar permission verified.")
    elif args.command == "sync-two-way":
        sync_two_way()
    elif args.command == "set-busy-sources":
        set_busy_sources(args)
    elif args.command == "sync-busy":
        print(json.dumps(sync_busy(args.ticket, refresh=args.refresh, adopt=args.adopt)))
    elif args.command == "preview-busy":
        print(json.dumps(preview_busy(args.ticket)))
    elif args.command == "retire-subscription":
        retire_subscription()
    else:
        update_snapshot(config())
        print("Calendar refreshed.")


if __name__ == "__main__":
    try:
        main()
    except (BridgeError, OSError, subprocess.CalledProcessError) as error:
        sys.exit(str(error))
    except (ValueError, KeyError, TypeError):
        # A traceback can quote file contents. Report the condition only.
        sys.exit("The saved sync records could not be read.")
