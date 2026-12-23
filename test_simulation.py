"""Run whole sync rounds against a stateful Outlook and compare them with a slot-by-slot oracle."""
from datetime import datetime, timezone
import hashlib
import json
from pathlib import Path
import random
import tempfile
import unittest
from unittest.mock import patch
from uuid import uuid4
from zoneinfo import ZoneInfo

import availability
import bridge


UTC, DAY, SLOT = timezone.utc, 86400, 900
SETTINGS = {"account": "work@example.com", "tenant": "common"}
OWNER = bridge.account_key(SETTINGS)
ZONE = ZoneInfo("America/New_York")


def iso(seconds):
    return datetime.fromtimestamp(seconds, UTC).strftime("%Y-%m-%dT%H:%M:%S")


def epoch(field):
    return int(datetime.fromisoformat(field["dateTime"]).replace(tzinfo=UTC).timestamp())


class Outlook:
    """Idempotent creates, lost replies and an overloaded server."""

    def __init__(self, rng):
        self.rng, self.rows, self.count, self.writes = rng, {}, 0, 0
        self.lost = self.overloaded = 0

    def add(self, start, end, subject="Work meeting", **fields):
        self.count += 1
        key = f"item-{self.count}"
        self.rows[key] = {
            "id": key, "subject": subject, "start": {"dateTime": iso(start), "timeZone": "UTC"},
            "end": {"dateTime": iso(end), "timeZone": "UTC"}, "isAllDay": False, "isCancelled": False,
            "showAs": "busy", "sensitivity": "normal", "type": "singleInstance", "isOrganizer": True,
            "isReminderOn": False, "transactionId": None, "iCalUId": "uid-" + key, **fields}
        return key

    def __call__(self, settings, interactive, start, end, changes=None, **kwargs):
        if changes is None:
            lower, upper = (datetime.fromisoformat(value).timestamp() for value in (start, end))
            return [json.loads(json.dumps(row)) for row in self.rows.values()
                    if epoch(row["end"]) > lower and epoch(row["start"]) < upper]
        replies = []
        for change in changes:
            self.writes += 1
            reply = {"key": change["key"], "ok": True}
            if self.rng.random() < self.overloaded:
                return replies + [{"key": change["key"], "ok": False, "status": 503}]
            if change["op"] == "create":
                match = [key for key, row in self.rows.items() if row["transactionId"] == change["key"]]
                reply["id"] = match[0] if match else self.add(
                    *(epoch({"dateTime": change[side]}) for side in ("start", "end")),
                    subject="Busy", sensitivity="private", transactionId=change["key"])
                if self.rng.random() < self.lost:
                    raise bridge.BridgeError("The reply was lost.")
            elif change["id"] not in self.rows:
                reply = {"key": change["key"], "ok": False, "stale": True, "status": 404}
            elif change["op"] == "delete":
                del self.rows[change["id"]]
            else:
                for side in ("start", "end"):
                    self.rows[change["id"]][side]["dateTime"] = change[side]
            replies.append(reply)
        return replies

    def spans(self, ours):
        return [(epoch(row["start"]), epoch(row["end"])) for row in self.rows.values()
                if bool(row["transactionId"]) == ours and (ours or row["showAs"] in ("busy", "oof"))]


class Mac:
    def __init__(self, outlook, selection, now):
        folder = tempfile.TemporaryDirectory()
        self.folder, self.root = folder, Path(folder.name)
        self.outlook, self.now, self.personal = outlook, now, {}
        self.selection = bridge.busy_selection(selection)
        self.echo = False

    def events(self):
        after = self.selection["after"] * 60
        rows = [{"start": a, "end": b, "uid": hashlib.sha256(key.encode()).hexdigest(), "name": "name-" + key,
                 "calendar": "home", "localKey": key, "neutral": False, "workSource": False, "allDay": False}
                for key, (a, b) in self.personal.items() if b + after > self.now]
        if self.echo:
            # A calendar service re-imported our blocks with new identifiers and no Exchange marker.
            rows += [{"start": epoch(row["start"]), "end": epoch(row["end"]), "uid": "echo-" + key, "name": "busy",
                      "calendar": "import", "localKey": "echo-" + key, "neutral": True, "workSource": False, "allDay": False}
                     for key, row in self.outlook.rows.items() if row["transactionId"]]
        return rows

    def sync(self, **options):
        midnight = datetime.fromtimestamp(self.now, ZONE).replace(hour=0, minute=0, second=0)
        start = int(midnight.timestamp())
        ticket = str(uuid4())
        state = dict(STATE=self.root, CONFIG=self.root / "config.json", SNAPSHOT=self.root / "events.json",
                     STATUS=self.root / "status.json", graph_events=self.outlook, graph_request=self.outlook)
        with patch.multiple(bridge, **state), patch.object(bridge.time, "time", lambda: self.now), \
                patch.object(bridge.os, "fsync"):
            bridge.write_json(bridge.CONFIG, {**SETTINGS, "busySelection": self.selection})
            bridge.write_json(self.root / f"busy-capture-{ticket}.json", {
                "accountKey": OWNER, "selection": self.selection, "capturedAt": self.now, "start": start,
                "end": start + 365 * DAY, "zone": ZONE.key, "calendars": ["home"], "events": self.events()})
            if options.pop("preview", False):
                return bridge.preview_busy(ticket)
            return bridge.sync_busy(ticket, **options)

    def settle(self, rounds=14):
        for _ in range(rounds):
            try:
                self.sync()
            except bridge.BridgeError:
                pass

    def expected(self, slot):
        """Decide one quarter hour on its own, without any interval arithmetic."""
        middle = slot + SLOT // 2
        before, after, hours = (self.selection[key] for key in ("before", "after", "hours"))
        if not any(a - before * 60 <= middle < b + after * 60 for a, b in self.personal.values()):
            return False
        if any(a <= middle < b for a, b in self.outlook.spans(ours=False)):
            return False
        if hours is None:
            return True
        clock = datetime.fromtimestamp(middle, ZONE)
        minutes = clock.hour * 60 + clock.minute
        if hours["start"] < hours["end"]:
            return clock.isoweekday() in hours["days"] and hours["start"] <= minutes < hours["end"]
        yesterday = (clock.isoweekday() - 2) % 7 + 1
        return (clock.isoweekday() in hours["days"] and minutes >= hours["start"]
                or yesterday in hours["days"] and minutes < hours["end"])


RULES = ({}, {"before": 15, "after": 30}, {"hours": {"days": [1, 2, 3, 4, 5], "start": 540, "end": 1080}},
         {"hours": {"days": [1, 3, 5, 7], "start": 1320, "end": 360}, "before": 45},
         {"hours": {"days": [6, 7], "start": 0, "end": 1440}, "after": 60})


class Simulation(unittest.TestCase):
    def history(self, seed, rules, start):
        rng = random.Random(seed)
        outlook = Outlook(rng)
        mac = Mac(outlook, {"mode": "all", "calendars": [], **rules}, int(start.timestamp()))
        self.addCleanup(mac.folder.cleanup)
        for step in range(7):
            base = mac.now - mac.now % SLOT
            for _ in range(rng.randint(1, 5)):
                choice, begin = rng.random(), base + rng.randint(-6, 380) * SLOT
                if choice < 0.5 or not mac.personal:
                    mac.personal[f"event-{rng.random()}"] = (begin, begin + rng.randint(1, 10) * SLOT)
                elif choice < 0.65:
                    mac.personal.pop(rng.choice(sorted(mac.personal)))
                elif choice < 0.8:
                    mac.personal[rng.choice(sorted(mac.personal))] = (begin, begin + rng.randint(1, 10) * SLOT)
                else:
                    outlook.add(begin, begin + rng.randint(1, 8) * SLOT, showAs=rng.choice(["busy", "tentative", "free", "oof"]))
            outlook.lost, outlook.overloaded = 0.15, 0.1
            mac.settle()
            outlook.lost = outlook.overloaded = 0
            mac.settle(6)
            writes = outlook.writes
            status = mac.sync()
            self.assertEqual(outlook.writes, writes, "A settled calendar must stay untouched.")
            self.assertEqual((status["confirmed"], status["pending"], status["earlier"]), (status["blocks"], 0, 0))
            ours = outlook.spans(ours=True)
            for slot in range(base, base + 500 * SLOT, SLOT):
                covering = [span for span in ours if span[0] <= slot + SLOT // 2 < span[1]]
                # Blocks touching the current moment can start earlier. Only the future is guaranteed.
                if slot >= mac.now:
                    self.assertEqual(len(covering), int(mac.expected(slot)), (seed, step, iso(slot)))
            mac.now += rng.randint(1, 40) * 1800
        return mac

    def test_every_rule_matches_the_oracle_through_failures_and_clock_changes(self):
        for seed in range(2):
            for index, rules in enumerate(RULES):
                with self.subTest(seed=seed, rules=rules):
                    self.history(seed * 10 + index, rules, datetime(2026, 12, 23, 15, tzinfo=UTC))
                    # Clocks move forward on March 14 and back on November 7, 2027.
                    self.history(seed * 10 + index, rules, datetime(2027, 3, 12, 15, tzinfo=UTC))
                    self.history(seed * 10 + index, rules, datetime(2027, 11, 5, 15, tzinfo=UTC))

    def test_preview_matches_what_sync_then_writes(self):
        for index, rules in enumerate(RULES):
            mac = self.history(500 + index, rules, datetime(2026, 12, 23, 15, tzinfo=UTC))
            mac.selection = bridge.busy_selection({"mode": "all", "calendars": [], **RULES[(index + 1) % len(RULES)]})
            before = {path.name: path.read_bytes() for path in mac.root.glob("busy-blocks.json")}
            writes, blocks = mac.outlook.writes, set(mac.outlook.spans(ours=True))
            preview = mac.sync(preview=True)
            self.assertEqual(mac.outlook.writes, writes)
            self.assertEqual(before, {path.name: path.read_bytes() for path in mac.root.glob("busy-blocks.json")})
            mac.settle()
            after = {span for span in mac.outlook.spans(ours=True) if span[1] > mac.now}
            blocks = {span for span in blocks if span[1] > mac.now}
            self.assertEqual((preview["blocks"], preview["add"], preview["remove"]),
                             (len(after), len(after - blocks), len(blocks - after)))
            self.assertEqual([(row["start"], row["end"]) for row in preview["next"]], sorted(after)[:5])

    def test_travel_time_never_grows_through_an_unrecognized_echo(self):
        mac = Mac(Outlook(random.Random(1)), {"mode": "all", "calendars": [], "before": 30, "after": 30}, 1798000200)
        self.addCleanup(mac.folder.cleanup)
        start = mac.now - mac.now % DAY + 2 * DAY
        mac.personal["dentist"] = (start, start + 3600)
        mac.sync()
        mac.echo = True
        for _ in range(6):
            mac.sync()
        self.assertEqual(mac.outlook.spans(ours=True), [(start - 1800, start + 5400)])

    def test_replacement_mac_takes_over_and_cleans_up(self):
        outlook = Outlook(random.Random(2))
        old = Mac(outlook, {"mode": "all", "calendars": []}, 1798000200)
        new = Mac(outlook, {"mode": "all", "calendars": []}, 1798000200)
        for mac in (old, new):
            self.addCleanup(mac.folder.cleanup)
        start = old.now - old.now % DAY + 2 * DAY
        old.personal = {"kept": (start, start + 3600), "cancelled": (start + 7200, start + 9000)}
        old.sync()
        # A person can create a private Busy appointment. It carries no receipt of ours.
        for token in (None, str(uuid4()), availability.mint("another mailbox")):
            outlook.add(start + DAY, start + DAY + 3600, "Busy", sensitivity="private", transactionId=token)
        new.personal = {"kept": (start, start + 3600)}
        status = new.sync()
        self.assertEqual((status["earlier"], status["blocks"], len(outlook.rows)), (2, 0, 5))
        new.sync(adopt=True)
        status = new.sync()
        self.assertEqual((status["earlier"], status["blocks"], status["confirmed"], len(outlook.rows)), (0, 1, 1, 4))
        self.assertIn((start, start + 3600), outlook.spans(ours=True))


if __name__ == "__main__":
    unittest.main()
