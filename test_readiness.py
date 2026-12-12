from datetime import datetime, timezone
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from uuid import uuid4

import availability
import bridge
import delta_sync
import direct_graph
from macos.configure import configure
from test_bridge import event


OWNER = "person@example.com"
SETTINGS = {"account": OWNER, "tenant": "common"}
CURSOR = "https://graph.microsoft.com/v1.0/me/calendarView/delta?$deltatoken=example"
START, END = "2026-12-01T00:00:00+00:00", "2026-12-31T12:00:00+00:00"


def meeting(**kwargs):
    fields = dict(type="singleInstance", sensitivity="normal", isAllDay=False, isReminderOn=True,
                  reminderMinutesBeforeStart=15, isCancelled=False, showAs="busy",
                  iCalUId="calendar-id", isOrganizer=True, webLink="https://outlook.office.com/meeting")
    return event(**{**fields, **kwargs})


class IsolatedState(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        context = patch.multiple(bridge, STATE=self.root, CONFIG=self.root / "config.json",
                                 SNAPSHOT=self.root / "events.json", STATUS=self.root / "status.json")
        context.start()
        self.addCleanup(context.stop)
        self.owner = bridge.account_key(SETTINGS)
        bridge.write_json(bridge.CONFIG, SETTINGS)


class IncrementalView(IsolatedState):
    def setUp(self):
        super().setUp()
        self.path = self.root / "calendar-delta.json"
        self.changes = Mock(return_value=dict(cursor=CURSOR, rows=[]))
        self.full = Mock(return_value=[meeting()])

    def view(self, mode="view", owner=None, start=START, end=END):
        return delta_sync.view(self.path, owner or self.owner, mode, start, end, self.changes,
                               self.full, bridge.parse_date, bridge.write_json, 1000)

    def test_move_reminder_and_delete_do_not_redownload_baseline(self):
        self.view()
        self.changes.return_value = dict(cursor=CURSOR+"2", rows=[meeting(
            subject="Moved", start={"dateTime": "2026-12-02T15:40:00", "timeZone": "UTC"},
            reminderMinutesBeforeStart=5, onlineMeeting={"joinUrl": "https://example.com/call"})])
        updated, = bridge.normalize_events(self.view())
        self.assertEqual((updated["title"], updated["start"], updated["reminder"]["minutesBeforeStart"],
                          updated["joinLink"]), ("Moved", "20261202T154000Z", 5, "https://example.com/call"))
        self.changes.return_value = dict(cursor=CURSOR+"3", rows=[{"id": "event-1", "@removed": {"reason": "deleted"}}])
        self.assertEqual(self.view(), [])
        self.assertEqual(self.full.call_count, 1)
        self.assertEqual(self.changes.call_args.args[-1], CURSOR+"2")

    def test_sparse_series_and_ambiguous_tombstone_reconcile(self):
        self.view()
        for change in ({"type": "occurrence", "id": "sparse"}, {"id": "series", "@removed": True},
                       {"type": "singleInstance", "id": "event-1", "subject": "partial"}):
            self.changes.return_value = dict(cursor=CURSOR, rows=[change])
            self.assertEqual(len(self.view()), 1)
        self.assertEqual(self.full.call_count, 4)

    def test_retry_after_interrupted_read_and_expiry(self):
        self.view()
        original = self.path.read_bytes()
        self.changes.side_effect = bridge.BridgeError("network unavailable")
        with self.assertRaises(bridge.BridgeError):
            self.view()
        self.assertEqual(original, self.path.read_bytes())
        self.changes.side_effect = delta_sync.InvalidDelta()
        self.assertEqual(len(self.view()), 1)
        self.assertNotIn("cursor", bridge.read_json(self.path))
        self.view()
        self.assertEqual(self.changes.call_count, 3)

    def test_partial_move_rechecks_links_alerts_and_busy_ownership(self):
        baseline = meeting(location={"displayName": "Room"}, onlineMeeting={"joinUrl": "https://example.com/join"},
                           transactionId="receipt")
        self.full.return_value = [baseline]
        self.view()
        for field in ("onlineMeeting", "location", "reminderMinutesBeforeStart", "transactionId"):
            self.changes.return_value = dict(cursor=CURSOR, rows=[{k: v for k, v in baseline.items() if k != field}])
            self.assertEqual(self.view(), [delta_sync.project(baseline, self.owner)])
        self.assertEqual(self.full.call_count, 5)
        self.changes.return_value = dict(cursor=CURSOR, rows=[dict(baseline, onlineMeeting=None, location=None)])
        row, = self.view()
        self.assertIsNone(row["onlineMeeting"]["joinUrl"])
        self.assertIsNone(row["location"]["displayName"])
        self.assertEqual(self.full.call_count, 5)

    def test_range_scope_or_account_change_gets_own_checkpoint(self):
        for args in ({}, {"mode": "combined"}, {"owner": "second"},
                     {"owner": "second", "end": "2027-01-01T01:00:00+00:00"}):
            self.view(**args)
            self.assertIsNone(self.changes.call_args.args[-1])
        self.assertEqual(self.full.call_count, 4)

    def test_private_data_is_removed_before_caching(self):
        raw = meeting(subject="personal-title", sensitivity="private", attendees=["personal-guest"],
                      body={"content": "personal-note"}, location={"displayName": "personal-room"},
                      webLink="https://example.com/personal-link")
        self.full.return_value = [raw]
        projected, = self.view("combined")
        self.assertNotIn("personal-", (self.root / "calendar-rows.json").read_text())
        self.assertEqual(bridge.busy_row(raw, self.owner, "UTC"), bridge.busy_row(projected, self.owner, "UTC"))
        self.assertEqual(bridge.normalize_events([raw]), bridge.normalize_events([projected]))
        self.assertEqual(self.path.stat().st_mode & 0o777, 0o600)

    def test_padded_edges_are_not_displayed(self):
        self.full.return_value = [meeting(), meeting(identifier="late", start={"dateTime": "2026-12-31T18:00:00", "timeZone": "UTC"},
                                                    end={"dateTime": "2026-12-31T19:00:00", "timeZone": "UTC"})]
        self.assertEqual(len(self.view()), 1)
        self.assertEqual(len(self.view(end="2026-12-31T20:00:00+00:00")), 2)
        self.full.assert_called_once()

    def test_interrupted_cache_update_reseeds_instead_of_removing_events(self):
        self.view()
        (self.root / "calendar-rows.json").write_text("{}")
        self.assertEqual(len(self.view()), 1)
        self.assertIsNone(self.changes.call_args.args[-1])

    def test_no_delta_for_ordinary_edits_or_write_confirmation(self):
        with patch.object(bridge, "graph_request", return_value=[]) as transport:
            bridge.graph_events({**SETTINGS, "two_way": True}, False, START, END)
            bridge.graph_events(SETTINGS, False, START, END, availability_only=True)
            self.assertTrue(all("delta" not in request.kwargs for request in transport.call_args_list))


class AccountControls(IsolatedState):
    def act(self, action):
        bridge.account_action(action, self.owner)

    def test_other_account_cannot_reset_or_erase(self):
        for action in ("reset-sync", "stop-editing", "prepare-disconnect", "forget-local", "disconnect"):
            with self.assertRaises(bridge.BridgeError):
                bridge.account_action(action, "different")
        self.assertEqual(bridge.config(), SETTINGS)

    def test_disconnect_requires_confirmed_cleanup(self):
        with self.assertRaises(bridge.BridgeError):
            self.act("disconnect")
        self.act("prepare-disconnect")
        self.assertTrue(bridge.config()["disconnecting"])
        path = self.root / "busy-blocks.json"
        bridge.write_json(path, {"accountKey": self.owner, "holds": {"hold": {"end": 9999999999}}})
        with self.assertRaises(bridge.BridgeError):
            self.act("disconnect")
        self.assertTrue(path.exists())
        bridge.write_json(path, {"accountKey": self.owner, "holds": {}})
        phone = self.root / "iphone-calendar.json"
        bridge.write_json(phone, {"mode": "off", "previous": [{}]})
        with self.assertRaises(bridge.BridgeError):
            self.act("disconnect")
        bridge.write_json(phone, {"mode": "off", "needsUpdate": False, "items": {}})
        other = self.root / "unrelated.json"
        other.write_text("untouched")
        self.act("disconnect")
        self.assertFalse(bridge.CONFIG.exists())
        self.assertFalse(path.exists())
        self.assertFalse(phone.exists())
        self.assertEqual(other.read_text(), "untouched")
        self.assertEqual(bridge.connection_settings("second@example.com", None)["account"], "second@example.com")

    def test_local_forget_never_contacts_microsoft(self):
        bridge.write_json(self.root / "busy-blocks.json", {"accountKey": self.owner, "holds": {"hold": {"end": 9999999999}}})
        with patch.object(bridge, "graph_events") as graph:
            self.act("forget-local")
            graph.assert_not_called()
        self.assertFalse(bridge.CONFIG.exists())

    def test_reset_preserves_snapshot_and_receipts(self):
        bridge.write_json(bridge.CONFIG, {**SETTINGS, "two_way": True, "busySelection": {"mode": "all"}})
        for name in ("events.json", "calendar-delta.json", "busy-blocks.json", "two-way-ledger.json"):
            bridge.write_json(self.root / name, {"saved": True})
        self.act("reset-sync")
        self.assertFalse((self.root / "calendar-delta.json").exists())
        self.assertTrue((self.root / "two-way-ledger.json").exists())
        self.act("stop-editing")
        self.assertFalse(bridge.config()["two_way"])
        self.assertEqual(bridge.config()["busySelection"]["mode"], "all")
        self.assertTrue(bridge.SNAPSHOT.exists())
        self.assertTrue((self.root / "busy-blocks.json").exists())


class RegisteredClient(unittest.TestCase):
    def setUp(self):
        self.client = direct_graph.Client("unit-test")
        self.owner = {"owner": {"address": OWNER}}
        self.client.request = Mock()
        self.key = str(uuid4())
        self.change = dict(op="create", key=self.key, start="2026-12-13T10:00:00", end="2026-12-13T11:00:00")

    def test_account_mismatch_stops_all_writes(self):
        self.client.request.return_value = {"owner": {"address": "other@example.com"}}
        with self.assertRaises(ValueError):
            self.client.run(SETTINGS, START, END, [self.change], True, False, None)
        self.client.request.assert_called_once()

    def test_only_times_and_private_busy_metadata_leave(self):
        self.client.request.side_effect = [self.owner, {"id": "saved"}]
        reply, = self.client.run(SETTINGS, START, END, [self.change], True, False, None)
        self.assertEqual(reply["id"], "saved")
        body = self.client.request.call_args.args[2]
        self.assertEqual(set(body), {"start", "end", "subject", "sensitivity", "isReminderOn", "transactionId", "showAs"})
        self.assertEqual((body["subject"], body["sensitivity"], body["showAs"], body["isReminderOn"]), ("Busy", "private", "busy", False))
        with self.assertRaises(direct_graph.GraphError):
            self.client.busy_change({**self.change, "notes": "private"})

    def test_deletion_requires_ownership_no_guests_and_matching_version(self):
        row = meeting(subject="Busy", transactionId=self.key, isReminderOn=False, sensitivity="private",
                      attendees=[], changeKey="c", hasAttachments=False)
        for alteration in ({"subject": "Changed"}, {"attendees": ["guest"]}, {"hasAttachments": True},
                           {"hasAttachments": None}, {"transactionId": "other"}):
            self.client.request.return_value = {**row, **alteration}
            self.assertTrue(self.client.busy_change(dict(op="delete", id="a", key=self.key))["protected"])
        self.assertTrue(all(c.args[0] == "GET" for c in self.client.request.call_args_list))
        self.client.request.return_value = row
        self.client.busy_change(dict(op="delete", id="a", key=self.key))
        self.assertEqual(self.client.request.call_args.args[0::3], ("DELETE", 'W/"c"'))

    def test_edit_conflict_and_guest_protection(self):
        request = dict(op="patch", id="a", key="a", version='W/"a"', body={"subject": "edited"})
        self.client.request.return_value = meeting(changeKey="b", attendees=[])
        self.assertTrue(self.client.calendar_change(request)["stale"])
        self.client.request.return_value = meeting(changeKey="a", attendees=["guest"])
        self.assertTrue(self.client.calendar_change(request)["stale"])
        self.assertTrue(all(c.args[0] == "GET" for c in self.client.request.call_args_list))

    def test_pagination_requires_complete_round(self):
        self.client.request.side_effect = [self.owner, {"value": [], "@odata.nextLink": CURSOR+"next"},
                                           {"value": [meeting()], "@odata.deltaLink": CURSOR+"done"}]
        result = self.client.run(SETTINGS, START, END, None, False, False, {"cursor": CURSOR})
        self.assertEqual(result["cursor"], CURSOR+"done")
        self.assertEqual(len(result["rows"]), 1)


class Distribution(unittest.TestCase):
    def test_community_needs_no_application_id(self):
        info = {}
        configure(info, {})
        self.assertEqual(info, {})

    def test_no_unsigned_commercial_build(self):
        app = {"CFBundleIdentifier": "test.id"}
        with self.assertRaises(ValueError):
            configure(app, {"BRIDGE_EDITION": "commercial", "BRIDGE_CLIENT_ID": str(uuid4())})

    def test_signed_feed_and_native_return_url(self):
        app = {"CFBundleIdentifier": "test.id"}
        env = dict(BRIDGE_EDITION="commercial", BRIDGE_CLIENT_ID=str(uuid4()), DEVELOPER_ID="test",
                   NOTARY_PROFILE="test", BRIDGE_UPDATE_FEED="https://example.org/appcast.xml",
                   BRIDGE_UPDATE_PUBLIC_KEY="YWJjZGVmZ2hpamtsbW5vcHFyc3R1dnd4eXphYmNkZWY=")
        configure(app, env)
        self.assertEqual(app["CFBundleURLTypes"][0]["CFBundleURLSchemes"], ["msauth.test.id"])
        self.assertTrue(app["SURequireSignedFeed"])
        self.assertFalse(app["SUEnableAutomaticChecks"])
