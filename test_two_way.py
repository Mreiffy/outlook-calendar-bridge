from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import bridge
import two_way as sync


def event(uid="e", **updates):
    return dict({"uid": uid, "graphId": "graph-" + uid, "version": "v1", "kind": "appointment",
                 "title": "Planning", "location": None, "start": "20261203T160000Z",
                 "end": "20261203T170000Z", "allDay": False, "free": False}, **updates)


def copy(row, **changes):
    return dict({"marker": row["uid"], **sync.fields(row)}, **changes)


def ledger(*rows):
    return {"calendarID": "local", "accountKey": "account",
            "entries": {r["uid"]: {"localId": "mac-" + r["uid"], "version": r["version"],
                                   "outlook": sync.fields(r), "local": sync.fields(r)} for r in rows}}


def capture(items, **updates):
    return {"calendarID": "local", "accountKey": "account", "items": items, "zone": "America/New_York", **updates}


class TwoWayTest(unittest.TestCase):
    def test_outlook_reminder_only_change_updates_existing_mac_copy(self):
        row = event(reminder={"minutesBeforeStart": 15})
        saved = ledger(row)
        native = capture({"mac-e": copy(row, reminder=row["reminder"])})
        updated = {**row, "version": "v2", "reminder": {"minutesBeforeStart": None}}
        plan = sync.reconcile(native, saved, [updated], {})
        self.assertEqual(plan["apply"], [{"uid": "e", "localId": "mac-e"}])
        self.assertEqual(plan["mutations"], [])
        self.assertEqual(plan["issues"], [])

    def test_upgrade_adopts_markers_and_never_deletes_missing_legacy_copies(self):
        row = event()
        plan = sync.reconcile(capture({"copy": copy(row)}), {}, [row], {})
        self.assertEqual(plan["mutations"], [])
        self.assertEqual(plan["apply"], [{"uid": "e", "localId": "copy"}])
        self.assertFalse(sync.reconcile(capture({}), {}, [row], {})["mutations"])

    def test_create_recovers_without_duplicates_including_all_day_and_dst(self):
        row = event(allDay=True, start="20260308", end="20260310")
        native = capture({"draft": copy(row, marker=None)})
        create, = sync.reconcile(native, {}, [], {})["mutations"]
        self.assertEqual(create["op"], "create")
        self.assertNotIn("attendees", create["body"])
        self.assertEqual(create["body"]["end"], {"dateTime": "2026-03-10T00:00:00", "timeZone": "America/New_York"})
        self.assertEqual(sync.reconcile(native, {}, [], {})["mutations"], [create])
        for receipts in ({}, {"draft": "e"}):
            posted = {**row, "transaction": create["body"]["transactionId"]}
            plan = sync.reconcile(native, {}, [posted], receipts)
            self.assertEqual(plan["mutations"], [])
            self.assertEqual(plan["apply"], [{"uid": "e", "localId": "draft"}])

    def test_disjoint_edits_preserve_remote_fields_and_unavailable_free_busy(self):
        row = event()
        state = ledger(row)
        state["entries"]["e"]["local"]["free"] = None
        native = capture({"mac-e": copy(row, title="Mac", free=None)})
        other = event(version="v2", location="Remote edit", free=True)
        patch, = sync.reconcile(native, state, [other], {})["mutations"]
        self.assertEqual((patch["body"], patch["version"]), ({"subject": "Mac"}, "v2"))
        plan = sync.reconcile(native, state, [{**other, "title": "Mac"}], {})
        self.assertEqual((plan["mutations"], len(plan["apply"])), ([], 1))

    def test_review_applies_to_the_exact_versions_shown(self):
        row = event()
        native = capture({"mac-e": copy(row, title="Mac")})
        other = event(title="Outlook", version="v2")
        result = sync.reconcile(native, ledger(row), [other], {})
        self.assertEqual((result["mutations"], result["apply"]), ([], []))
        choice = {**result["issues"][0], "choice": "sendMac"}
        self.assertEqual(sync.reconcile(native, ledger(row), [other], {}, choice)["mutations"][0]["body"], {"subject": "Mac"})
        for n, r in [(native, {**other, "version": "v3"}), (capture({"mac-e": copy(row, title="Later")}), other)]:
            self.assertTrue(sync.reconcile(n, ledger(row), [r], {}, choice)["issues"])

    def test_moves_and_missing_calendar_do_not_delete_outlook_events(self):
        a, b = event(), event("b")
        state = ledger(a, b)
        moved = capture({"mac-b": copy(b)}, elsewhere=["mac-e"])
        self.assertFalse(sync.reconcile(moved, state, [a, b], {})["mutations"])
        self.assertFalse(sync.reconcile(capture({}), state, [a, b], {})["mutations"])
        with self.assertRaises(ValueError):
            sync.reconcile(capture({}, calendarID="replacement"), state, [a, b], {})

    def test_deletion_in_either_direction_uses_known_ids(self):
        a, b = event(), event("b")
        state = ledger(a, b)
        native = capture({"mac-b": copy(b)})
        change, = sync.reconcile(native, state, [a, b], {})["mutations"]
        self.assertEqual((change["op"], change["id"], change["version"]), ("delete", "graph-e", "v1"))
        self.assertFalse(sync.reconcile(native, state, [{**a, "version": "v2"}, b], {})["mutations"])
        native = capture({"mac-e": copy(a), "mac-b": copy(b)})
        self.assertEqual(sync.reconcile(native, state, [b], {})["remove"], [{"uid": "e", "localId": "mac-e"}])

    def test_organizer_updates_are_explicit_and_protected_events_stay_private(self):
        for kind in ("private", "invitation", "series", "organizedMeeting"):
            row = event(kind=kind)
            native = capture({"mac-e": copy(row, title="Change")})
            result = sync.reconcile(native, ledger(row), [row], {})
            self.assertFalse(result["mutations"])
            choice = {**result["issues"][0], "choice": "sendMac"}
            self.assertEqual(bool(sync.reconcile(native, ledger(row), [row], {}, choice)["mutations"]),
                             kind == "organizedMeeting")
        for flag in ("recurring", "hasGuests"):
            result = sync.reconcile(capture({"draft": copy(event(), marker=None, **{flag: True})}), {}, [], {})
            self.assertFalse(result["mutations"])
            self.assertTrue(result["issues"])

    def test_helper_refetches_and_recovers_create_acknowledgements(self):
        from test_bridge import event as graph_event
        with TemporaryDirectory() as directory:
            root = Path(directory)
            paths = dict(STATE=root, CONFIG=root/"config.json", STATUS=root/"status.json", SNAPSHOT=root/"events.json")
            settings = {"tenant": "demo", "account": "work@example.com", "two_way": True}
            draft = capture({"draft": copy(event(), marker=None)}, accountKey=bridge.account_key(settings),
                            windowStart="2026-12-01T00:00:00Z", windowEnd="2027-12-01T00:00:00Z", ticket="test")
            server = []
            def mock_graph(settings, interactive, start, end, changes=None):
                if changes is None:
                    return list(server)
                change, = changes
                self.assertEqual(change["op"], "create")
                server.append(graph_event("canonical", transactionId=change["body"]["transactionId"],
                                          changeKey="v1", type="singleInstance", isOrganizer=True))
                return [{"ok": True, "id": "canonical", "key": "draft"}]
            with patch.multiple(bridge, **paths), patch.object(bridge, "graph_events", side_effect=mock_graph):
                bridge.write_json(bridge.CONFIG, settings)
                bridge.write_json(root/"capture.json", draft)
                bridge.sync_two_way()
                bridge.sync_two_way()
                self.assertEqual(len(server), 1)
                self.assertEqual(bridge.read_json(root/"two-way-result.json")["plan"]["apply"][0]["localId"], "draft")


    def test_helper_round_trip_preserves_a_concurrent_outlook_location_edit(self):
        from test_bridge import event as graph_event
        with TemporaryDirectory() as directory:
            root = Path(directory)
            paths = dict(STATE=root, CONFIG=root/"config.json", STATUS=root/"status.json", SNAPSHOT=root/"events.json")
            settings = {"tenant": "demo", "account": "work@example.com", "two_way": True}
            owner = bridge.account_key(settings)
            server = [graph_event("sample", type="singleInstance", sensitivity="normal", isOrganizer=True, changeKey="v1")]
            base_row, = bridge.normalize_events(server, writable=True)
            uid = base_row["uid"]
            local_id = "mac-copy"
            state = {"calendarID": "local", "accountKey": owner, "entries": {}}
            native = capture({}, accountKey=owner, windowStart="2026-12-01T00:00:00Z",
                             windowEnd="2027-12-01T00:00:00Z", ticket="test")
            operations = []
            def acknowledge(row):
                native["items"][local_id] = copy(row)
                state["entries"][uid] = {"localId": local_id, "local": sync.fields(row),
                                          "outlook": sync.fields(row), "version": row["version"]}
                bridge.write_json(root/"two-way-ledger.json", state)
            def run():
                bridge.write_json(root/"capture.json", native)
                bridge.sync_two_way()
                return bridge.read_json(root/"two-way-result.json")
            def graph(settings, interactive, start, end, changes=None):
                if changes is None:
                    return list(server)
                change, = changes
                operations.append(change["op"])
                if change["op"] == "patch":
                    self.assertEqual(change["body"], {"subject": "Mac edit"})
                    server[0].update(subject=change["body"]["subject"], changeKey="v3")
                elif change["op"] == "delete":
                    server.clear()
                else:
                    self.fail("Unexpected operation")
                return [{"ok": True, "key": uid}]
            with patch.multiple(bridge, **paths), patch.object(bridge, "graph_events", side_effect=graph):
                bridge.write_json(bridge.CONFIG, settings)
                acknowledge(base_row)
                native["items"][local_id]["title"] = "Mac edit"
                server[0].update(location={"displayName": "Outlook room"}, changeKey="v2")
                result = run()
                self.assertEqual((result["events"][0]["title"], result["events"][0]["location"]), ("Mac edit", "Outlook room"))
                acknowledge(result["events"][0])
                server[0].update(subject="Outlook edit", changeKey="v4")
                result = run()
                self.assertEqual(result["plan"]["apply"], [{"uid": uid, "localId": local_id}])
                self.assertEqual(result["events"][0]["title"], "Outlook edit")
                acknowledge(result["events"][0])
                native["items"].clear()
                result = run()
                self.assertEqual(result["plan"]["forget"], [uid])
                self.assertEqual(operations, ["patch", "delete"])
                self.assertFalse(server)


if __name__ == "__main__":
    unittest.main()
