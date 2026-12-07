from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import bridge


def event(identifier="event-1", **overrides):
    return {
        "id": identifier,
        "subject": "Planning; Q1,\\Q2\nNext line",
        "start": {"dateTime": "2026-12-02T15:30:00.0000000", "timeZone": "UTC"},
        "end": {"dateTime": "2026-12-02T16:30:00.0000000", "timeZone": "UTC"},
        **overrides,
    }


class BridgeTest(unittest.TestCase):
    def test_first_connection_uses_the_entered_account(self):
        with TemporaryDirectory() as directory:
            config = Path(directory) / "config.json"
            with patch.object(bridge, "CONFIG", config):
                self.assertEqual(bridge.connection_settings("user@example.com", None),
                                 {"account": "user@example.com", "tenant": "common"})
                self.assertFalse(config.exists())

    def test_reconnect_preserves_existing_account(self):
        with TemporaryDirectory() as directory:
            config = Path(directory) / "config.json"
            saved = {"account": "user@example.com", "tenant": "organizations", "feed_key": "fixture-key"}
            bridge.write_json(config, saved)
            with patch.object(bridge, "CONFIG", config):
                self.assertEqual(bridge.connection_settings("USER@example.com", None), saved)
                with self.assertRaises(bridge.BridgeError):
                    bridge.connection_settings("someone-else@example.com", None)

    def test_cancelled_events_removed_and_updates_keep_their_id(self):
        events = bridge.normalize_events([event(), event("cancelled", isCancelled=True), event()])
        self.assertEqual(len(events), 1)
        self.assertEqual(events[0]["title"], "Planning; Q1,\\Q2\nNext line")
        self.assertEqual(events[0]["start"], "20261202T153000Z")
        updated, = bridge.normalize_events([event(subject="Changed title")])
        self.assertEqual(events[0]["uid"], updated["uid"])
        self.assertEqual(updated["title"], "Changed title")

    def test_private_event_redacts_title_and_location(self):
        private, = bridge.normalize_events([event(
            sensitivity="private", subject="Confidential title",
            location={"displayName": "Confidential room"}, showAs="free",
            webLink="https://outlook.office.com/private", onlineMeeting={"joinUrl": "https://example.org/private"},
        )])
        self.assertEqual(private["title"], "Private event")
        self.assertIsNone(private["location"])
        self.assertIsNone(private["link"])
        self.assertIsNone(private["joinLink"])
        self.assertTrue(private["free"])

    def test_rescheduled_occurrence_keeps_identity_and_refreshes_links_in_both_modes(self):
        item = event(webLink="https://outlook.office.com/calendar/item",
                     onlineMeeting={"joinUrl": "https://teams.microsoft.com/meet/example"})
        moved = {**item, "start": {"dateTime": "2026-12-02T16:00:00", "timeZone": "UTC"},
                 "onlineMeeting": {"joinUrl": "https://teams.microsoft.com/meet/updated"}}
        for writable in (False, True):
            old, = bridge.normalize_events([item], writable)
            new, = bridge.normalize_events([moved], writable)
            self.assertEqual(old["uid"], new["uid"])
            self.assertEqual(new["start"], "20261202T160000Z")
            self.assertEqual(new["link"], item["webLink"])
            self.assertEqual(new["joinLink"], moved["onlineMeeting"]["joinUrl"])
            hidden, = bridge.normalize_events([{**item, "sensitivity": "private"}], writable)
            self.assertIsNone(hidden["joinLink"])
            self.assertIsNone(hidden["link"])

    def test_all_day_keeps_dates_and_exclusive_end(self):
        data, = bridge.normalize_events([event(
            isAllDay=True,
            originalStartTimeZone="Tokyo Standard Time",
            originalEndTimeZone="Tokyo Standard Time",
            start={"dateTime": "2026-12-01T15:00:00", "timeZone": "UTC"},
            end={"dateTime": "2026-12-02T15:00:00", "timeZone": "UTC"},
        )])
        self.assertTrue(data["allDay"])
        self.assertEqual(data["start"], "20261202")
        self.assertEqual(data["end"], "20261203")

    def test_reminders_distinguish_enabled_off_and_unavailable_in_both_modes(self):
        cases = [
            ({"isReminderOn": True, "reminderMinutesBeforeStart": n}, {"minutesBeforeStart": n})
            for n in [0, 10, 15, 30, 1440]
        ] + [
            ({"isReminderOn": False, "reminderMinutesBeforeStart": 15}, {"minutesBeforeStart": None}),
            ({"isReminderOn": False}, {"minutesBeforeStart": None}),
            ({}, None),
            ({"reminderMinutesBeforeStart": 15}, None),
            ({"isReminderOn": True}, None),
            ({"isReminderOn": True, "reminderMinutesBeforeStart": -1}, None),
            ({"isReminderOn": True, "reminderMinutesBeforeStart": False}, None),
        ]
        for writable in (False, True):
            for source, expected in cases:
                with self.subTest(writable=writable, source=source):
                    row, = bridge.normalize_events([event(sensitivity="private", **source)], writable)
                    self.assertEqual(row["reminder"], expected)
                    self.assertEqual(row["title"], "Private event")

    def test_snapshot_retains_last_success_and_applies_removals(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            settings = {"account": "demo@example.com", "tenant": "test"}
            snapshot, status = root / "events.json", root / "status"
            with patch.multiple(bridge, STATE=root, SNAPSHOT=snapshot, STATUS=status, CONFIG=root / "config"):
                with patch.object(bridge, "graph_events", return_value=[event()]):
                    bridge.update_snapshot(settings)
                expected = snapshot.read_bytes()
                self.assertEqual(bridge.read_json(snapshot)["accountKey"], bridge.account_key(settings))
                expected_time = bridge.read_json(status)["last_success"]
                with patch.object(bridge, "graph_events", side_effect=bridge.BridgeError("Unavailable")):
                    with self.assertRaises(bridge.BridgeError):
                        bridge.update_snapshot(settings)
                self.assertEqual(snapshot.read_bytes(), expected)
                self.assertEqual(bridge.read_json(status)["last_success"], expected_time)
                with patch.object(bridge, "graph_events", return_value=[]):
                    bridge.update_snapshot(settings)
                self.assertEqual(bridge.read_json(snapshot)["events"], [])
                self.assertEqual(bridge.read_json(status)["events"], 0)

    def test_fetch_timeout_keeps_snapshot_until_the_next_successful_read(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            with patch.multiple(bridge, STATE=root, SNAPSHOT=root / "events", STATUS=root / "status", CONFIG=root / "config"):
                settings = {"account": "demo@example.com", "tenant": "test"}
                with patch.object(bridge, "graph_events", return_value=[event()]):
                    bridge.update_snapshot(settings)
                before = bridge.SNAPSHOT.read_bytes()
                with patch.object(bridge.subprocess, "run", side_effect=subprocess.TimeoutExpired("pwsh", 90)):
                    with self.assertRaisesRegex(bridge.BridgeError, "Outlook calendar request timed out"):
                        bridge.update_snapshot(settings)
                self.assertEqual(bridge.SNAPSHOT.read_bytes(), before)
                with patch.object(bridge, "graph_events", return_value=[event(subject="Rescheduled")]):
                    bridge.update_snapshot(settings)
                self.assertNotIn("error", bridge.read_json(bridge.STATUS))
                self.assertEqual(bridge.read_json(bridge.SNAPSHOT)["events"][0]["title"], "Rescheduled")

    def test_retire_subscription_keeps_microsoft_settings_and_removes_local_feed(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            config = root / "config.json"
            legacy_feed = root / "calendar.ics"
            settings = {"account": "demo@example.com", "tenant": "test"}
            bridge.write_json(config, {**settings, "feed_key": "legacy-test-key"})
            legacy_feed.write_text("old feed")
            with patch.multiple(bridge, STATE=root, CONFIG=config), patch.object(Path, "home", return_value=root):
                bridge.retire_subscription()
            self.assertEqual(bridge.read_json(config), settings)
            self.assertFalse(legacy_feed.exists())


if __name__ == "__main__":
    unittest.main()
