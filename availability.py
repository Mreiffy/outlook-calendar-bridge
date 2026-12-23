"""Project Apple event intervals into private Outlook availability appointments."""

from datetime import datetime, timedelta, timezone
import hashlib
import os
import unicodedata
import uuid
from zoneinfo import ZoneInfo


OFF = {"mode": "off", "calendars": []}
BATCH = 20
DAY = 86400
OVERLAP_DAYS = 30


def fingerprint(account, value):
    if not value:
        return None
    value = unicodedata.normalize("NFC", value.strip().lower())
    return hashlib.sha256((account + "\n" + value).encode()).hexdigest()


def mark(owner, seed):
    # Receipts in people's calendars depend on this label. It must outlive any product name.
    return hashlib.sha256(b"calendar-bridge-busy\n" + (owner or "").encode() + b"\n" + seed).digest()[:6]


def mint(owner):
    """A random receipt that any Mac signed in to the same mailbox can recognize as ours."""
    seed = os.urandom(10)
    return str(uuid.UUID(bytes=seed + mark(owner, seed)))


def minted(owner, token):
    try:
        value = uuid.UUID(token)
    except (ValueError, TypeError, AttributeError):
        return False
    return str(value) == token and value.bytes[10:] == mark(owner, value.bytes[:10])


def earlier_blocks(owner, rows, holds, now):
    """Blocks this mailbox received from an installation whose records are gone."""
    known = {h["id"] for h in holds.values() if h.get("id")}
    return [r for r in rows if r["manageable"] and r["end"] > now and r["id"] not in known
            and r.get("token") not in holds and minted(owner, r.get("token"))]


def adopt(owner, rows, holds, now):
    found = earlier_blocks(owner, rows, holds, now)
    for row in found:
        holds[row["token"]] = {"start": row["start"], "end": row["end"], "id": row["id"], "submitted": now}
    return len(found)


def union(spans):
    result = []
    for start, end in sorted(spans):
        if end <= start:
            continue
        if result and start <= result[-1][1]:
            result[-1] = (result[-1][0], max(result[-1][1], end))
        else:
            result.append((start, end))
    return result


def intersect(first, second):
    """Both inputs are sorted and disjoint."""
    result = []
    i = j = 0
    while i < len(first) and j < len(second):
        start = max(first[i][0], second[j][0])
        end = min(first[i][1], second[j][1])
        if start < end:
            result.append((start, end))
        if first[i][1] < second[j][1]:
            i += 1
        else:
            j += 1
    return result


def protected_hours(hours, zone, lower, upper):
    """Turn weekdays and wall-clock minutes into intervals. Daylight saving shifts keep the clock time."""
    tz = ZoneInfo(zone)

    def moment(day, minutes):
        clock = datetime(day.year, day.month, day.day) + timedelta(minutes=minutes)
        return int(clock.replace(tzinfo=tz).timestamp())

    # An overnight window belongs to the day it starts on.
    finish = hours["end"] + (1440 if hours["end"] <= hours["start"] else 0)
    day = datetime.fromtimestamp(lower, tz).date() - timedelta(days=1)
    last = datetime.fromtimestamp(upper, tz).date()
    windows = []
    while day <= last:
        if day.isoweekday() in hours["days"]:
            windows.append((moment(day, hours["start"]), moment(day, finish)))
        day += timedelta(days=1)
    return union(windows)


def uncovered(personal, occupied):
    """Both inputs can contain overlapping events, including expanded recurrences."""
    busy = union(occupied)
    result = []
    i = 0
    for start, end in union(personal):
        while i < len(busy) and busy[i][1] <= start:
            i += 1
        j = i
        while j < len(busy) and busy[j][0] < end:
            a, b = busy[j]
            if a > start:
                result.append((start, a))
            start = max(start, b)
            if start >= end:
                break
            j += 1
        if start < end:
            result.append((start, end))
    return result


def observed_holds(rows, holds):
    known_ids = {v["id"]: k for k, v in holds.items() if v.get("id")}
    observed = {}
    originals = []
    for row in rows:
        token = row.get("token")
        if token not in holds:
            if row["id"] in known_ids:
                raise ValueError("Outlook could not confirm ownership of a Busy block.")
            originals.append(row)
            continue
        record = holds[token]
        if token in observed or record.get("id", row["id"]) != row["id"]:
            raise ValueError("Outlook returned conflicting Busy block identifiers.")
        observed[token] = row
        record["id"] = row["id"]
        if row.get("uid"):
            record["uid"] = row["uid"]
    return originals, observed


def personal_events(capture, originals, holds, now, known_uids=(), apple_neutral=None):
    """Leave out copies of Outlook appointments and echoes of our own blocks."""
    lower, upper = capture["start"], capture["end"]
    if lower >= upper:
        raise ValueError("Invalid availability window.")
    after = 60 * ((capture.get("selection") or {}).get("after") or 0)
    identifiers = set(known_uids)
    identifiers.update(r["uid"] for r in originals if r.get("uid"))
    identifiers.update(h["uid"] for h in holds.values() if h.get("uid"))
    signatures = {(r["start"], r["end"], r["name"]) for r in originals if r.get("name")}
    appointments = capture["events"]
    work_calendars = {e["calendar"] for e in appointments if e.get("uid") in identifiers}
    matches = {}
    for event in appointments:
        signature = (event["start"], event["end"], event.get("name"))
        if not event["neutral"] and signature in signatures:
            matches.setdefault(event["calendar"], set()).add(signature)
    work_calendars.update(calendar for calendar, hits in matches.items() if len(hits) > 1)
    # A native Exchange or subscription copy can use a different UID. Keep a short
    # local history of our time slots so a delayed copy cannot resurrect a removed hold.
    shadows = {(h["start"], h["end"]) for h in holds.values()}
    private_times = {(r["start"], r["end"]) for r in originals if r.get("private")}
    personal = []
    if apple_neutral is None:
        apple_neutral = {}
    for event in appointments:
        a, b = event["start"], event["end"]
        if event.get("uid") in identifiers:
            continue
        work_source = event["workSource"] or event["calendar"] in work_calendars
        if work_source and (a, b, event.get("name")) in signatures:
            continue
        local_key = event.get("localKey")
        if (work_source and event["neutral"] and local_key not in apple_neutral
                and ((a, b) in shadows or (a, b) in private_times)):
            continue
        # Keep the trip home after an appointment has ended.
        if b + after > now and a < upper:
            personal.append(event)
            if local_key and event["neutral"]:
                apple_neutral[local_key] = max(apple_neutral.get(local_key, 0), b + 30 * DAY)
    return personal


def desired_spans(capture, originals, holds, now, known_uids=(), apple_neutral=None, personal=None):
    lower, upper = capture["start"], capture["end"]
    if personal is None:
        personal = personal_events(capture, originals, holds, now, known_uids, apple_neutral)
    rules = capture.get("selection") or {}
    before, after = (60 * (rules.get(side) or 0) for side in ("before", "after"))
    spans = []
    for event in personal:
        a, b = event["start"], event["end"]
        # An unrecognized echo of our own block is called Busy. Padding it would widen
        # the block on every pass. All-day entries have no travel time either.
        if not event["neutral"] and not event.get("allDay"):
            a, b = a - before, b + after
        spans.append((max(a, lower), min(b, upper)))
    spans = union(spans)
    if rules.get("hours"):
        spans = intersect(spans, protected_hours(rules["hours"], capture["zone"], lower, upper))
    occupied = [(r["start"], r["end"]) for r in originals if r["showAs"] in ("busy", "oof")]
    return [span for span in uncovered(spans, occupied) if span[1] > now]


def overlaps(personal, originals, now):
    """Upcoming work appointments booked over personal time. Returns digests, never titles."""
    limit = now + OVERLAP_DAYS * DAY
    work = [r for r in originals if r["showAs"] in ("busy", "oof", "tentative") and not r.get("allDay")
            and r["end"] > now and r["start"] < limit]
    found = {}
    for event in personal:
        if event["neutral"] or event.get("allDay") or not event.get("localKey") or event["start"] >= limit:
            continue
        for row in work:
            start, end = max(event["start"], row["start"]), min(event["end"], row["end"])
            if start < end and end > now:
                work_key = hashlib.sha256(row["id"].encode()).hexdigest()
                found[event["localKey"], work_key, start] = {
                    "start": start, "end": end, "local": event["localKey"], "work": work_key}
    return sorted(found.values(), key=lambda o: (o["start"], o["end"], o["local"], o["work"]))[:50]


def iso_time(seconds):
    return datetime.fromtimestamp(seconds, timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")


def check_sources(capture, ledger, changes):
    """Wait for a second Apple read before retiring blocks after a calendar disappears."""
    mode = capture["selection"]["mode"]
    calendars = capture.get("calendars", [])
    missing = mode == "all" and not set(ledger.get("calendars", [])).issubset(calendars)
    if mode != "off" and (missing or not capture["events"]) and any(c["op"] == "delete" for c in changes):
        suspect = {"calendars": calendars, "empty": not capture["events"]}
        if ledger.get("recheck") != suspect:
            ledger["recheck"] = suspect
            return [change for change in changes if change["op"] != "delete"]
    ledger.pop("recheck", None)
    ledger["calendars"] = calendars
    return changes


def plan(capture, rows, holds, now, known_uids=(), apple_neutral=None):
    originals, observed = observed_holds(rows, holds)
    owner = capture.get("accountKey")
    personal = personal_events(capture, originals, holds, now, known_uids, apple_neutral)
    wanted = set(desired_spans(capture, originals, holds, now, personal=personal))
    active = {}
    for token, hold in list(holds.items()):
        if hold.get("retired") and token not in observed:
            if hold["retired"] < now - 40 * DAY:
                del holds[token]
            continue
        if hold["end"] <= now and token not in observed and hold["end"] < now - 40 * DAY:
            del holds[token]
            continue
        if not hold.get("retired"):
            active.setdefault((hold["start"], hold["end"]), token)
    for span in sorted(wanted):
        if span not in active:
            token = mint(owner)
            holds[token] = {"start": span[0], "end": span[1]}
            active[span] = token
    changes = []
    waiting = 0
    protected = 0
    for token, h in holds.items():
        row = observed.get(token)
        span = (h["start"], h["end"])
        keep = span in wanted and active.get(span) == token
        if h["end"] <= now and (not row or row["end"] <= now):
            continue
        if h.get("retired") and not row:
            continue
        if row and not row["manageable"]:
            protected += 1
            continue
        if keep and row and span == (row["start"], row["end"]):
            continue
        if keep:
            op = "ensure" if h.get("id") else "create"
        elif h.get("id"):
            op = "delete"
        else:
            # A POST may have succeeded just before a lost response. Watch for it
            # after deselection without replaying a creation the user no longer wants.
            if not h.get("submitted") or h["submitted"] < now - DAY:
                h["retired"] = now
            else:
                waiting += 1
            continue
        change = {"op": op, "key": token}
        if h.get("id"):
            change["id"] = h["id"]
        if op != "delete":
            change.update(start=iso_time(span[0]), end=iso_time(span[1]))
        changes.append(change)
    # Publish new availability before removing superseded appointments.
    changes.sort(key=lambda c: (c["op"] == "delete", holds[c["key"]]["start"], c["key"]))
    confirmed = sum(1 for span in wanted if active[span] in observed and
                    observed[active[span]]["manageable"] and
                    (observed[active[span]]["start"], observed[active[span]]["end"]) == span)
    earlier = earlier_blocks(owner, originals, holds, now)
    leftover = {r["id"] for r in earlier}
    return changes, {"blocks": len(wanted), "confirmed": confirmed,
                     "pending": waiting + len(changes), "protected": protected, "earlier": len(earlier),
                     "overlaps": overlaps(personal, [r for r in originals if r["id"] not in leftover], now)}


def acknowledge(changes, replies, holds, status, now):
    for change, reply in zip(changes, replies):
        token = change["key"]
        if reply.get("key") != token:
            raise ValueError("Outlook returned an unexpected Busy block receipt.")
        hold = holds[token]
        if reply.get("protected"):
            status["protected"] += 1
        elif reply.get("ok"):
            if change["op"] == "delete":
                hold["retired"] = now
            elif change["op"] == "create":
                if not reply.get("id"):
                    raise ValueError("Outlook did not identify the new Busy block.")
                hold["id"] = reply["id"]
        elif reply.get("status") == 404 and change["op"] in ("ensure", "delete"):
            if change["op"] == "ensure" and now - hold.get("submitted", 0) < 120:
                continue
            hold["retired"] = now
            if change["op"] == "ensure":
                continue
        else:
            # A throttled or overloaded service will take the change on a later sync.
            status["slowed" if reply.get("status") in (429, 503, 504) else "failed"] = True
            continue
        status["pending"] -= 1
