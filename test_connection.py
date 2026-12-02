import copy
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from uuid import uuid4

import bridge


class ConnectionTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        folder = Path(temp.name)
        self.settings = {"account": "demo@example.com", "tenant": "organizations", "two_way": True}
        self.token = str(uuid4())
        self.event = None
        self.writes = []
        self.lose_reply = False
        self.deny = False
        for mock in (patch.object(bridge, "STATE", folder), patch.object(bridge, "config", return_value=self.settings),
                     patch.object(bridge, "graph_events", side_effect=self.graph), patch.object(bridge.time, "sleep")):
            mock.start()
            self.addCleanup(mock.stop)
        self.path = folder / "connection-test.json"

    def graph(self, settings, interactive, start, end, changes=None):
        self.assertTrue(settings["two_way"])
        if changes is None:
            return [copy.deepcopy(self.event)] if self.event else []
        change, = changes
        token, op = change["key"], change["op"]
        self.assertEqual(change["probe"], token)
        if self.deny:
            return [{"key": token, "status": 403}]
        if op == "create":
            self.assertTrue(self.path.exists())
            self.assertEqual(change["body"]["showAs"], "free")
            self.assertFalse(change["body"]["isReminderOn"])
            self.assertNotIn("attendees", change["body"])
            self.event = dict(change["body"], id="test-remote", type="singleInstance", sensitivity="normal",
                              isOrganizer=True, isAllDay=False, isCancelled=False, changeKey="1")
            self.writes.append(op)
            if self.lose_reply:
                raise bridge.BridgeError("outcome unknown")
            return [{"key": token, "ok": True, "id": self.event["id"]}]
        self.assertEqual(change["id"], "test-remote")
        if not self.event:
            return [{"key": token, "status": 404}]
        if self.event.get("attendees") or self.event["transactionId"] != token:
            return [{"key": token, "protected": True}]
        if op == "inspect":
            return [{"key": token, "ok": True, "event": copy.deepcopy(self.event)}]
        self.assertEqual(change["version"], 'W/"' + self.event["changeKey"] + '"')
        self.writes.append(op)
        if op == "patch":
            self.assertEqual(set(change["body"]), {"location"})
            self.event.update(change["body"], changeKey=str(int(self.event["changeKey"]) + 1))
        elif op == "delete":
            self.event = None
        else:
            self.fail(op)
        return [{"key": token, "ok": True}]

    def action(self, action, **kwargs):
        args = dict(action=action, token=self.token, calendar="local-calendar",
                    local_id="temporary-id", location="Checked in Apple Calendar")
        return bridge.run_connection_test(SimpleNamespace(**(args | kwargs)))

    def test_both_edits_microsoft_readback_and_cleanup(self):
        self.assertEqual(self.action("start")["probe"]["token"], self.token)
        self.assertEqual(bridge.visible_events(self.settings, False, "", ""), [])
        self.assertEqual(self.action("push")["event"]["location"], "Checked in Apple Calendar")
        self.assertEqual(self.action("return")["event"]["location"], "Checked in Outlook")
        self.assertEqual(json.loads(self.path.read_text())["localID"], "temporary-id")
        self.action("remove")
        self.action("remove")
        self.action("finish")
        self.assertFalse(self.path.exists())
        self.assertIsNone(self.event)
        self.assertEqual(self.writes, ["create", "patch", "patch", "delete"])

    def test_lost_create_reply_recovers_by_transaction_and_cleans_once(self):
        self.lose_reply = True
        with self.assertRaises(bridge.BridgeError):
            self.action("start")
        self.assertNotIn("remoteID", json.loads(self.path.read_text()))
        self.action("remove")
        self.action("finish")
        self.assertEqual(self.writes, ["create", "delete"])

    def test_write_consent_other_account_and_stale_token_cannot_touch_an_event(self):
        self.settings["two_way"] = False
        with self.assertRaises(bridge.BridgeError):
            self.action("start")
        self.assertFalse(self.path.exists())
        self.settings["two_way"] = True
        self.action("start")
        with self.assertRaises(bridge.BridgeError):
            self.action("remove", token=str(uuid4()))
        self.settings["account"] = "other@example.com"
        with self.assertRaises(bridge.BridgeError):
            self.action("remove")
        self.assertEqual(self.writes, ["create"])

    def test_network_error_and_changed_appointment_leave_cleanup_pending(self):
        self.action("start")
        self.deny = True
        with self.assertRaises(bridge.BridgeError):
            self.action("remove")
        self.deny = False
        self.event["attendees"] = ["synthetic guest"]
        with self.assertRaises(bridge.BridgeError):
            self.action("remove")
        with self.assertRaises(bridge.BridgeError):
            self.action("finish")
        self.assertTrue(self.path.exists())
        self.assertEqual(self.writes, ["create"])
        self.event = None
        self.action("remove")
        self.action("finish")

    def test_concurrent_outlook_edit_is_preserved(self):
        self.action("start")
        self.event["location"] = {"displayName": "An intervening edit"}
        self.event["changeKey"] = "2"
        with self.assertRaises(bridge.BridgeError):
            self.action("push")
        self.assertEqual(self.event["location"]["displayName"], "An intervening edit")
        self.assertEqual(self.writes, ["create"])

    def test_first_post_rejected_for_write_permission_needs_no_cleanup(self):
        self.deny = True
        with self.assertRaises(bridge.BridgeError):
            self.action("start")
        self.assertFalse(self.path.exists())
        self.assertFalse(self.writes)
