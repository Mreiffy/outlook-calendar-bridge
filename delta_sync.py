"""Incremental, read-only calendarView. A cursor and its view are one atomic checkpoint."""

from datetime import datetime, timedelta, timezone
import hashlib
import json
from urllib.parse import urlsplit

from availability import fingerprint


class InvalidDelta(Exception):
    """Graph cannot safely advance the saved view."""


def page_url(url, delta=True):
    try:
        parts = urlsplit(url)
        path = "/v1.0/me/calendarView" + ("/delta" if delta else "")
        return (parts.scheme == "https" and parts.netloc == "graph.microsoft.com"
                and parts.path.lower() == path.lower() and bool(parts.query) and not parts.fragment)
    except (ValueError, TypeError, AttributeError):
        return False


def project(row, owner):
    # Delta doesn't accept $select. Never cache bodies, guests or private event details.
    fields = ("id", "isAllDay", "isCancelled", "sensitivity", "showAs", "type", "isOrganizer",
              "transactionId", "iCalUId", "originalStartTimeZone", "originalEndTimeZone",
              "isReminderOn", "reminderMinutesBeforeStart")
    entry = {k: row[k] for k in fields if k in row}
    for key in ("start", "end"):
        entry[key] = {k: row[key][k] for k in ("dateTime", "timeZone")}
    if row.get("sensitivity") in ("private", "personal", "confidential"):
        entry["nameDigest"] = fingerprint(owner, row.get("subject"))
        if row.get("subject") in ("Busy", "Private event", "", None):
            entry["subject"] = row.get("subject")
        else:
            # Distinct from a blank, bridge-owned Busy marker.
            entry["subject"] = "[redacted]"
    else:
        entry.update(subject=row.get("subject"), webLink=row.get("webLink"),
                     location={"displayName": (row.get("location") or {}).get("displayName")},
                     onlineMeeting={"joinUrl": (row.get("onlineMeeting") or {}).get("joinUrl")})
    return entry


def merge(previous, rows, owner):
    result = dict(previous)
    seen = set()
    for change in rows:
        key = change.get("id")
        if not key or key in seen:
            return None
        seen.add(key)
        if "@removed" in change:
            # Tombstones for a series master may refer to many expanded rows.
            if key not in result or result[key].get("type") != "singleInstance":
                return None
            result.pop(key)
            continue
        if change.get("type") != "singleInstance" or (key in result and result[key].get("type") != "singleInstance"):
            return None
        if change.get("isCancelled") is True:
            result.pop(key, None)
            continue
        if not all(k in change for k in ("start", "end", "sensitivity", "isAllDay", "isReminderOn",
                                         "isCancelled", "showAs", "subject", "iCalUId", "isOrganizer", "webLink")):
            return None
        # An omitted property may be unchanged. Only an explicit null can clear
        # a known link or location without checking the full calendar view.
        old = result.get(key, {})
        if ((change["isReminderOn"] and type(change.get("reminderMinutesBeforeStart")) is not int)
                or ((old.get("onlineMeeting") or {}).get("joinUrl") and "onlineMeeting" not in change)
                or ((old.get("location") or {}).get("displayName") and "location" not in change)
                or (old.get("transactionId") and old["transactionId"] != change.get("transactionId"))):
            return None
        result[key] = project(change, owner)
    return result


def view(path, owner, mode, start, end, changes, full, parse_date, save, now):
    # Keep a fixed cursor for the UTC day. Filter the padded edges back to the exact
    # rolling window so entries age out even when no events change on the server.
    start_time, end_time = datetime.fromisoformat(start), datetime.fromisoformat(end)
    lower = start_time.astimezone(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
    upper = end_time.astimezone(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0) + timedelta(days=1)
    bounds = [lower.isoformat(), upper.isoformat()]
    identity = [1, owner, mode, *bounds]
    state = {}
    if path.exists():
        try:
            candidate = json.loads(path.read_bytes())
            if (isinstance(candidate, dict) and candidate.get("identity") == identity
                    and isinstance(candidate.get("checked"), int)
                    and 0 <= now - candidate["checked"] < 86400):
                state = candidate
        except (ValueError, OSError):
            pass
    if state.get("unavailable") and now - state["checked"] < 3600:
        return full(start, end)
    cursor = state.get("cursor")
    # Most polls change the cursor alone. Match it to a digest so an interrupted
    # update cannot combine a new set of events with an unrelated checkpoint.
    rows_path = path.with_name("calendar-rows.json")
    prev = None
    try:
        if cursor:
            data = rows_path.read_bytes()
            if hashlib.sha256(data).hexdigest() == state.get("digest"):
                prev = json.loads(data)
    except (OSError, ValueError):
        pass
    if not (page_url(cursor) and isinstance(prev, dict)
            and all(isinstance(v, dict) and k == v.get("id") for k, v in prev.items())):
        cursor = None
    try:
        page = changes(*bounds, cursor)
        if not (isinstance(page, dict) and page_url(page.get("cursor")) and isinstance(page.get("rows"), list)):
            raise InvalidDelta()
        cache = None
        if cursor and not page.get("reset"):
            cache = merge(prev, page["rows"], owner)
        if cache is None:
            # Acquire the checkpoint BEFORE reading the baseline, so a concurrent
            # change is observed again on the next round instead of being lost.
            cache = {r["id"]: project(r, owner) for r in full(*bounds) if not r.get("isCancelled")}
        rows = [r for r in cache.values() if parse_date(r["end"]) > start_time and parse_date(r["start"]) < end_time]
    except (InvalidDelta, KeyError, TypeError, ValueError, AttributeError):
        # A partial page or expired cursor must never appear as an empty calendar.
        save(path, {"identity": identity, "unavailable": True, "checked": now})
        rows_path.unlink(missing_ok=True)
        return full(start, end)
    if cache != prev or cursor != page["cursor"]:
        if cache != prev:
            save(rows_path, cache)
            digest = hashlib.sha256(rows_path.read_bytes()).hexdigest()
        else:
            digest = state["digest"]
        save(path, {"identity": identity, "checked": now, "digest": digest, "cursor": page["cursor"]})
    return rows
