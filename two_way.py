"""Reconcile the dedicated Apple calendar against its last successful sync."""

from datetime import datetime
import hashlib
import json
import uuid


FIELDS = ("title", "location", "start", "end", "allDay", "free")
TIME_FIELDS = ("start", "end", "allDay")


def fields(event):
    return {key: event.get(key) for key in FIELDS}


def stamp(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, separators=(",", ":")).encode()).hexdigest()


def transaction(calendar, local_id):
    # Microsoft uses this value to reject duplicates. It must outlive any product name.
    return str(uuid.uuid5(uuid.NAMESPACE_URL, f"outlook-calendar-bridge/{calendar}/{local_id}"))


def graph_time(compact, all_day, zone):
    pattern = "%Y%m%d" if all_day else "%Y%m%dT%H%M%SZ"
    wall_time = datetime.strptime(compact, pattern).isoformat(timespec="seconds")
    return {"dateTime": wall_time, "timeZone": zone if all_day else "UTC"}


def graph_body(local, changes, zone):
    body = {}
    if "title" in changes:
        body["subject"] = local["title"] or "Untitled event"
    if "location" in changes:
        body["location"] = {"displayName": local.get("location") or ""}
    if "free" in changes and local.get("free") is not None:
        body["showAs"] = "free" if local["free"] else "busy"
    if set(TIME_FIELDS).intersection(changes):
        body["isAllDay"] = local["allDay"]
        body["start"] = graph_time(local["start"], local["allDay"], zone)
        body["end"] = graph_time(local["end"], local["allDay"], zone)
    return body


def local_changes(local, baseline):
    return {key for key in FIELDS if local.get(key) != baseline.get(key)
            and (key != "free" or local.get(key) is not None)}


def ambiguous_edits(changed, local, remote, baseline):
    groups = [("title",), ("location",), ("free",), TIME_FIELDS]
    return any(changed.intersection(group)
               and any(remote.get(k) != baseline.get(k) for k in group)
               and any(local.get(k) != remote.get(k) for k in group)
               for group in groups)


def reconcile(capture, ledger, remote_events, receipts, decision=None):
    """Return changes for Graph and conditional instructions for EventKit.

    An EventKit identifier pairs an item even when its URL is edited. URLs also
    recover the old read-only mirror on upgrade or after identifiers change.
    """
    calendar = capture["calendarID"]
    if ledger and (ledger["calendarID"] != calendar or ledger["accountKey"] != capture["accountKey"]):
        raise ValueError("The two-way calendar or account changed.")
    previous = ledger.get("entries", {})
    native = capture["items"]
    remote = {event["uid"]: event for event in remote_events}
    markers = {}
    for key, item in native.items():
        marker = item.get("marker")
        if marker:
            markers.setdefault(marker, []).append(key)
    transactions = {event["transaction"]: uid for uid, event in remote.items() if event.get("transaction")}
    links = dict(receipts)
    for local_id in native:
        uid = transactions.get(transaction(calendar, local_id))
        if uid:
            links[local_id] = uid
    by_uid = {uid: key for key, uid in links.items()}
    supplies = {"apply": [], "remove": [], "forget": [], "issues": [], "mutations": []}
    used = set()
    elsewhere = set(capture.get("elsewhere", []))
    missing_all = len(previous) > 1 and not any(
        b["localId"] in native or uid in markers for uid, b in previous.items())
    decision = decision or {}

    def issue(uid, local_id, row, current, title, reason, options):
        revision = row.get("version", "") if row else ""
        fingerprint = stamp(current)
        supplies["issues"].append({"uid": uid, "localId": local_id, "title": title,
                                   "reason": reason, "options": options, "version": revision,
                                   "stamp": fingerprint, "link": row.get("link") if row else None})
        if (decision.get("uid"), decision.get("version"), decision.get("stamp")) == (
                uid, revision, fingerprint) and decision.get("choice") in options:
            supplies["issues"].pop()
            return decision["choice"]
        return None

    for uid in sorted(remote.keys() | previous.keys() | markers.keys() | by_uid.keys()):
        row = remote.get(uid)
        base = previous.get(uid)
        local_id = base["localId"] if base else by_uid.get(uid)
        candidates = markers.get(uid, [])
        if local_id not in native and candidates:
            local_id = candidates[0]
        item = native.get(local_id)
        if local_id:
            used.add(local_id)
        used.update(candidates)
        if len(candidates) > 1:
            issue(uid, local_id, row, None, row["title"] if row else "Outlook event",
                  "Multiple Apple copies share this Outlook event. Keep the copy you want in the dedicated calendar.", [])
            continue
        local = fields(item) if item else None
        if not row:
            if not base and uid in by_uid and item:
                issue(uid, local_id, None, local, local["title"],
                      "Waiting for the appointment to appear in Outlook’s calendar view.", [])
                continue
            if item and (not base or local_changes(local, base["local"])):
                choice = issue(uid, local_id, None, local, local["title"],
                               "The Outlook event was removed or moved outside the sync dates.", ["useOutlook"])
                if choice != "useOutlook":
                    continue
            if item:
                supplies["remove"].append({"uid": uid, "localId": local_id})
            elif base:
                supplies["forget"].append(uid)
            continue
        if local_id in elsewhere:
            # A move to another calendar cannot authorize changing that calendar or deleting Outlook data.
            supplies["forget"].append(uid)
            local_id, base = None, None
        editable = row.get("kind") in ("appointment", "organizedMeeting")
        title = row["title"]
        if base and not item:
            # Only an actual disappearance from a complete, still-bound calendar can remove a remote item.
            if (row.get("kind") != "appointment" or not row.get("version") or
                    base.get("version") != row["version"] or missing_all):
                options = ["useOutlook"]
                if editable and row.get("version"):
                    options.append("deleteOutlook")
                reason = ("Deleting this meeting sends a cancellation to its attendees." if row.get("kind") == "organizedMeeting"
                          else "This copy was removed on your Mac. Choose what happens in Outlook.")
                choice = issue(uid, local_id, row, None, title, reason, options)
                if not choice:
                    continue
                if choice == "useOutlook":
                    supplies["apply"].append({"uid": uid})
                    continue
            supplies["mutations"].append({"op": "delete", "id": row["graphId"], "version": row["version"],
                                          "key": uid, "kind": row["kind"]})
            continue
        if item and base:
            changed = local_changes(local, base["local"])
            needed = {k for k in changed if local.get(k) != row.get(k)}
            if needed:
                if not editable or not row.get("version") or item.get("recurring") or item.get("hasGuests"):
                    choice = issue(uid, local_id, row, local, title,
                                   "Manage this invitation, series, or private event in Outlook.", ["useOutlook"])
                    if not choice:
                        continue
                else:
                    reason = None
                    if row["kind"] == "organizedMeeting":
                        reason = "Sending these changes updates the meeting for its attendees."
                    elif ambiguous_edits(changed, local, row, base["outlook"]):
                        reason = "The same details changed in both calendars."
                    choice = issue(uid, local_id, row, local, title, reason, ["useOutlook", "sendMac"]) if reason else "sendMac"
                    if not choice:
                        continue
                    if choice == "sendMac":
                        body = graph_body(local, changed, capture["zone"])
                        if body:
                            supplies["mutations"].append({"op": "patch", "key": uid, "id": row["graphId"],
                                                          "version": row["version"], "kind": row["kind"], "body": body})
                            continue
        step = {"uid": uid}
        if item:
            step["localId"] = local_id
        supplies["apply"].append(step)

    for local_id, item in native.items():
        if local_id in used or item.get("marker"):
            continue
        txn = transaction(calendar, local_id)
        if item.get("recurring") or item.get("hasGuests"):
            issue(txn, local_id, None, fields(item), item["title"],
                  "Create meetings with guests and recurring series in Outlook.", [])
            continue
        body = graph_body(item, FIELDS, capture["zone"])
        body["transactionId"] = txn
        supplies["mutations"].append({"op": "create", "key": local_id, "body": body})
    return supplies
