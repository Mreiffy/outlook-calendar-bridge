"""Graph transport for registered Mac builds. The host app owns sign-in and Keychain."""

from datetime import datetime
import http.client
import json
from pathlib import Path
import ssl
import time
from urllib.parse import quote, urlencode, urlsplit
from uuid import UUID

from delta_sync import InvalidDelta, page_url

ROOT = "https://graph.microsoft.com/v1.0/me"
EVENTS = ROOT + "/calendar/events"
FIELDS = ("id,subject,start,end,isAllDay,isCancelled,location,sensitivity,showAs,originalStartTimeZone,"
          "originalEndTimeZone,webLink,onlineMeeting,isReminderOn,reminderMinutesBeforeStart,type")
BUSY_FIELDS = ("id,iCalUId,subject,start,end,isAllDay,originalStartTimeZone,originalEndTimeZone,"
               "isCancelled,showAs,sensitivity,type,isOrganizer,isReminderOn,transactionId")
RETRIES = 3
LONGEST_PAUSE = 30
NORMAL_EDIT = {"start", "end", "location", "subject", "showAs", "isAllDay"}


class GraphError(Exception):
    def __init__(self, status=0, pause=None):
        self.status = status
        self.pause = pause
        super().__init__("Microsoft sign-in required (invalid_grant)." if status == 401 else
                         "Microsoft Graph could not sync the calendar.")


class Client:
    def __init__(self, token):
        if not token or "\n" in token or "\r" in token:
            raise GraphError(401)
        self.token = token
        self.checked = None

    def request(self, method, url, body=None, version=None):
        """Honor Microsoft's requested pause. A 429 was never processed, so any method can repeat it."""
        for attempt in range(RETRIES + 1):
            try:
                return self.send(method, url, body, version)
            except GraphError as error:
                repeatable = error.status == 429 or (method == "GET" and error.status in (503, 504))
                pause = 2 ** attempt if error.pause is None else error.pause
                if not repeatable or attempt == RETRIES or pause > LONGEST_PAUSE:
                    raise
            time.sleep(pause)

    def send(self, method, url, body, version):
        if not url.startswith(ROOT + "/"):
            raise GraphError()
        headers = {"Authorization": "Bearer " + self.token,
                   "Prefer": 'outlook.timezone="UTC", IdType="ImmutableId", odata.maxpagesize=1000'}
        if version:
            headers["If-Match"] = version
        if body is not None:
            headers["Content-Type"] = "application/json"
        parts = urlsplit(url)
        ca = Path("/etc/ssl/cert.pem")
        context = ssl.create_default_context(cafile=str(ca) if ca.is_file() else None)
        connection = http.client.HTTPSConnection("graph.microsoft.com", timeout=45, context=context)
        try:
            path = parts.path + ("?" + parts.query if parts.query else "")
            connection.request(method, path, None if body is None else json.dumps(body).encode(), headers)
            reply = connection.getresponse()
            if not 200 <= reply.status < 300:
                pause = reply.getheader("Retry-After") or ""
                raise GraphError(reply.status, int(pause) if pause.isdecimal() else None)
            data = reply.read()
            return json.loads(data) if data else {}
        except (OSError, ValueError, http.client.HTTPException):
            raise GraphError() from None
        finally:
            connection.close()

    def run(self, settings, start, end, changes, availability, combined, delta):
        if self.checked != settings["account"].casefold():
            owner = self.request("GET", ROOT + "/calendar?$select=owner")
            if (owner.get("owner", {}).get("address") or "").casefold() != settings["account"].casefold():
                raise ValueError("Account mismatch")
            self.checked = settings["account"].casefold()
        editing = bool(settings.get("two_way"))
        if changes is not None:
            if not (editing or availability):
                raise GraphError()
            results = []
            for item in changes:
                try:
                    result = self.busy_change(item) if availability else self.calendar_change(item)
                except GraphError as error:
                    if error.status == 401:
                        raise
                    result = {"ok": False, "status": error.status, "stale": error.status in (404, 409, 412)}
                results.append(dict(result, key=item["key"]))
                if not any(result.get(key) for key in ("ok", "stale", "protected")):
                    break
            return results

        incremental = delta is not None
        if incremental and (editing or (availability and not combined)):
            raise GraphError()
        fields = FIELDS + ",transactionId"
        if availability:
            fields = fields + ",iCalUId,isOrganizer" if combined else BUSY_FIELDS
        elif editing:
            fields += ",changeKey,isOrganizer,attendees,responseStatus"
        else:
            # Lets a preview recognize copies of work appointments before write access is granted.
            fields += ",iCalUId"
        params = {"startDateTime": start, "endDateTime": end}
        if incremental:
            url = delta["cursor"] or ROOT + "/calendarView/delta?" + urlencode(params)
        else:
            url = ROOT + "/calendarView?" + urlencode({**params, "$select": fields, "$top": 1000})
        reset = incremental and not delta["cursor"]
        result, visited = [], set()
        while url:
            if not page_url(url, incremental) or url in visited or len(visited) >= 200:
                raise GraphError()
            visited.add(url)
            try:
                page = self.request("GET", url)
            except GraphError as error:
                if incremental and error.status in (400, 403, 404, 410, 501):
                    raise InvalidDelta() from None
                raise
            if not isinstance(page.get("value"), list):
                raise GraphError()
            if not reset:
                for row in page["value"]:
                    if editing and not availability:
                        row["bridgeHasGuests"] = bool(row.pop("attendees", None))
                    if incremental and "@removed" not in row and row.get("type") != "singleInstance":
                        reset = True
                        result.clear()
                        break
                    result.append(row)
            url = page.get("@odata.nextLink")
        return {"rows": result, "cursor": page.get("@odata.deltaLink"), "reset": reset} if incremental else result

    @staticmethod
    def version(current):
        return current.get("@odata.etag") or ('W/"' + current["changeKey"] + '"' if current.get("changeKey") else None)

    @staticmethod
    def item_url(change):
        if not change.get("id") or change["id"] in (".", ".."):
            raise GraphError()
        return EVENTS + "/" + quote(change["id"], safe="")

    def busy_change(self, item):
        key, op = item["key"], item["op"]
        if (set(item) - {"op", "key", "id", "start", "end"} or str(UUID(key)) != key
                or op not in ("ensure", "delete", "create")):
            raise GraphError()
        body = None
        if op != "delete":
            times = [datetime.strptime(item[k], "%Y-%m-%dT%H:%M:%S") for k in ("start", "end")]
            if times[1] <= times[0]:
                raise GraphError()
            body = {k: {"dateTime": item[k], "timeZone": "UTC"} for k in ("start", "end")}
        if op == "create":
            body.update(subject="Busy", showAs="busy", sensitivity="private", isReminderOn=False, transactionId=key)
            created = self.request("POST", EVENTS, body)
            if not created.get("id"):
                raise GraphError()
            return {"ok": True, "id": created["id"]}
        url = self.item_url(item)
        fields = ("transactionId,changeKey,subject,sensitivity,showAs,isReminderOn,isCancelled,isOrganizer,"
                  "type,attendees,bodyPreview,location,hasAttachments")
        row = self.request("GET", url + "?$select=" + fields)
        version = self.version(row)
        if (not version or row.get("transactionId") != key or row.get("subject") != "Busy"
                or row.get("sensitivity") != "private" or row.get("showAs") != "busy"
                or row.get("isReminderOn") is not False or row.get("isCancelled") is not False
                or row.get("isOrganizer") is not True or row.get("type") != "singleInstance"
                or row.get("attendees") != [] or row.get("bodyPreview") or row.get("hasAttachments") is not False
                or (row.get("location") or {}).get("displayName")):
            return {"protected": True}
        self.request("PATCH" if op == "ensure" else "DELETE", url, body, version)
        return {"ok": True}

    def calendar_change(self, item):
        op, probe = item["op"], item.get("probe")
        if probe and (str(UUID(probe)) != probe or op not in ("create", "patch", "delete", "inspect")):
            raise GraphError()
        body = item.get("body") or {}
        if op == "create":
            if not body.get("transactionId") or set(body) - NORMAL_EDIT - {"transactionId"} - ({"isReminderOn"} if probe else set()):
                raise GraphError()
            if probe and (body["transactionId"] != probe or body.get("isReminderOn") is not False or body.get("showAs") != "free"):
                raise GraphError()
            row = self.request("POST", EVENTS, body)
            if not row.get("id"):
                raise GraphError()
            return {"ok": True, "id": row["id"]}
        url = self.item_url(item)
        fields = "id,changeKey,isOrganizer,attendees,type,sensitivity,responseStatus,isCancelled"
        if probe:
            fields += ",transactionId,subject,start,end,isAllDay,location,showAs"
        current = self.request("GET", url + "?$select=" + fields)
        plain = (current.get("type") == "singleInstance" and current.get("isOrganizer") is True
                 and current.get("sensitivity") == "normal" and current.get("isCancelled") is False)
        if probe:
            if not plain or current.get("transactionId") != probe or current.get("attendees") != []:
                return {"protected": True}
            if op == "inspect":
                return {"ok": True, "event": current}
        version = self.version(current)
        if not version or version != item.get("version") or current.get("isCancelled") is not False:
            return {"stale": True}
        if op in ("accept", "tentativelyAccept", "decline"):
            if current.get("isOrganizer") is not False or current.get("sensitivity") != "normal":
                return {"stale": True}
            self.request("POST", url + "/" + op, {"sendResponse": True}, version)
        else:
            if not plain or (current.get("attendees") != [] and item.get("kind") != "organizedMeeting"):
                return {"stale": True}
            if op not in ("patch", "delete") or set(body) - NORMAL_EDIT:
                raise GraphError()
            self.request(op.upper(), url, body if op == "patch" else None, version)
        return {"ok": True}
