import json
from datetime import datetime, timezone
from pathlib import Path
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import patch
from uuid import uuid4

import availability as a
import bridge


def local(start, end, **fields):
    return dict({"start": start, "end": end, "calendar": "personal", "name": "personal-hash",
                 "neutral": False, "workSource": False}, **fields)


def outlook(start, end, **fields):
    return dict({"start": start, "end": end, "id": "outlook-item", "uid": "work-uid", "name": "work-hash",
                 "showAs": "busy", "private": False, "manageable": False}, **fields)


def capture(*events):
    return {"start": 0, "end": 900, "events": list(events)}


class AvailabilityTests(unittest.TestCase):
    def test_existing_availability_keeps_all_day_until_explicitly_disabled(self):
        self.assertFalse(bridge.busy_selection(a.OFF)["includeAllDay"])
        for mode, ids in [("all", []), ("selected", ["one"])]:
            legacy = {"mode": mode, "calendars": ids}
            rules = {"includeFree": True, "hours": None, "before": 0, "after": 0}
            self.assertEqual(bridge.busy_selection(legacy), dict(legacy, includeAllDay=True, **rules))
            self.assertNotIn("includeAllDay", legacy)
            timed = dict(legacy, includeAllDay=False)
            self.assertEqual(bridge.busy_selection(timed), dict(timed, **rules))
            with self.assertRaises(bridge.BridgeError):
                bridge.busy_selection(dict(legacy, includeAllDay="false"))

    def test_timed_only_replaces_owned_weekend_with_uncovered_hours(self):
        weekend, edited = str(uuid4()), str(uuid4())
        holds = {weekend: {"start": a.DAY, "end": 3*a.DAY, "id": "weekend"},
                 edited: {"start": 4*a.DAY, "end": 5*a.DAY, "id": "edited"}}
        rows = [outlook(a.DAY, 3*a.DAY, token=weekend, id="weekend", manageable=True),
                outlook(4*a.DAY, 5*a.DAY, token=edited, id="edited"),
                outlook(2*a.DAY, 2*a.DAY+600)]
        # Apple excluded the all-day event, leaving a timed overnight appointment.
        data = {"start": 0, "end": 6*a.DAY, "events": [local(2*a.DAY-3600, 2*a.DAY+600)]}
        changes, status = a.plan(data, rows, holds, 1)
        self.assertEqual([c["op"] for c in changes], ["create", "delete"])
        self.assertEqual((changes[0]["start"], changes[0]["end"]), ("1970-01-02T23:00:00", "1970-01-03T00:00:00"))
        self.assertEqual(changes[1], {"op": "delete", "key": weekend, "id": "weekend"})
        self.assertEqual(status["protected"], 1)

    def test_calendar_temporarily_missing_defers_removal_and_off_is_immediate(self):
        create = {"op": "create"}
        changes = [create, {"op": "delete"}]
        data = {"selection": {"mode": "all"}, "calendars": ["one"], "events": [local(10, 20)]}
        ledger = {"calendars": ["one", "two"]}
        self.assertEqual(a.check_sources(data, ledger, changes), [create])
        self.assertEqual(a.check_sources(dict(data, calendars=["one", "two"]), ledger, []), [])
        self.assertNotIn("recheck", ledger)
        self.assertEqual(a.check_sources(data, ledger, changes), [create])
        self.assertEqual(a.check_sources(data, ledger, changes), changes)
        self.assertEqual(a.check_sources(dict(data, events=[]), ledger, changes), [create])
        off = dict(data, events=[], calendars=[], selection=a.OFF)
        self.assertEqual(a.check_sources(off, ledger, changes), changes)

    def test_combined_read_keeps_mirror_fields_and_never_echoes_a_hold(self):
        from test_bridge import event
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = {"account": "work@example.com", "busySelection": {"mode": "all", "calendars": []}}
            owner = bridge.account_key(settings)
            ticket, token = str(uuid4()), str(uuid4())
            now = int(datetime(2026, 12, 1, tzinfo=timezone.utc).timestamp())
            meeting = event("meeting", webLink="https://outlook.office.com/calendar/item",
                            isReminderOn=True, reminderMinutesBeforeStart=15)
            hold = event("hold", transactionId=token, subject="Busy", sensitivity="private",
                         type="singleInstance", isOrganizer=True, isReminderOn=False, showAs="busy")
            row = bridge.busy_row(hold, owner, "UTC")
            slot = local(row["start"], row["end"])
            data = {"selection": settings["busySelection"], "accountKey": owner, "zone": "UTC",
                    "start": now, "end": now + 365 * a.DAY, "capturedAt": now, "events": [slot]}
            bridge.write_json(root / "config.json", settings)
            bridge.write_json(root / f"busy-capture-{ticket}.json", data)
            receipt = {"id": "hold", "start": row["start"], "end": row["end"]}
            bridge.write_json(root / "busy-blocks.json", {"accountKey": owner, "holds": {token: receipt}})
            with patch.multiple(bridge, STATE=root, CONFIG=root / "config.json", STATUS=root / "status.json",
                                SNAPSHOT=root / "events.json"), patch.object(bridge.time, "time", return_value=now), \
                    patch.object(bridge, "graph_events", return_value=[hold, meeting]) as graph:
                status = bridge.sync_busy(ticket, refresh=True)
                self.assertEqual((status["confirmed"], status["pending"], status["refreshed"]), (1, 0, True))
                graph.assert_called_once()
                self.assertEqual(graph.call_args.kwargs, {"availability_only": True, "include_mirror": True})
                recorded = bridge.read_json(bridge.SNAPSHOT)
                self.assertEqual(recorded["events"], bridge.normalize_events([meeting]))
                self.assertEqual(recorded["windowStart"], "2026-11-01T00:00:00+00:00")
                graph.side_effect = bridge.BridgeError("Unavailable")
                with self.assertRaises(bridge.BridgeError):
                    bridge.sync_busy(ticket, refresh=True)
                self.assertEqual(bridge.read_json(bridge.SNAPSHOT), recorded)

    def test_two_way_keeps_its_own_snapshot_and_skips_unchanged_receipts(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = {"account": "work@example.com", "two_way": True, "busySelection": {"mode": "all", "calendars": []}}
            owner, ticket = bridge.account_key(settings), str(uuid4())
            data = dict(capture(), accountKey=owner, selection=settings["busySelection"], zone="UTC", capturedAt=100)
            bridge.write_json(root / "config.json", settings)
            bridge.write_json(root / f"busy-capture-{ticket}.json", data)
            with patch.multiple(bridge, STATE=root, CONFIG=root / "config.json", SNAPSHOT=root / "events.json"), \
                    patch.object(bridge.time, "time", return_value=100), \
                    patch.object(bridge, "graph_events", return_value=[]) as graph:
                status = bridge.sync_busy(ticket, refresh=True)
                self.assertNotIn("refreshed", status)
                self.assertFalse(graph.call_args.kwargs["include_mirror"])
                self.assertFalse(bridge.SNAPSHOT.exists())
                with patch.object(bridge, "write_json") as write:
                    bridge.sync_busy(ticket, refresh=True)
                    write.assert_called_once()
                    self.assertEqual(write.call_args.args[0], root / "busy-status.json")

    def test_sleep_during_download_cannot_publish_stale_appointments(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            settings = {"account": "work@example.com", "busySelection": {"mode": "all", "calendars": []}}
            owner, ticket = bridge.account_key(settings), str(uuid4())
            data = dict(capture(local(600, 700)), accountKey=owner, selection=settings["busySelection"],
                        zone="UTC", capturedAt=100)
            bridge.write_json(root / "config.json", settings)
            bridge.write_json(root / f"busy-capture-{ticket}.json", data)
            with patch.multiple(bridge, STATE=root, CONFIG=root / "config.json", SNAPSHOT=root / "events.json"), \
                    patch.object(bridge.time, "time", side_effect=[100, 450]), \
                    patch.object(bridge, "graph_events", return_value=[]) as graph:
                with self.assertRaisesRegex(bridge.BridgeError, "fresh read"):
                    bridge.sync_busy(ticket, refresh=True)
                graph.assert_called_once()
                self.assertFalse(bridge.SNAPSHOT.exists())
                self.assertFalse((root / "busy-blocks.json").exists())

    def test_multiple_batches_checkpoint_before_retry_and_stop_after_error(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = {"holds": {}}
            data = capture(*(local(10 * i, 10 * i + 5) for i in range(1, 46)))
            changes, status = a.plan(data, [], ledger["holds"], 1)
            def save(settings, interactive, start, end, changes, **kwargs):
                saved = bridge.read_json(root / "busy-blocks.json")["holds"]
                self.assertTrue(all(saved[c["key"]].get("submitted") for c in changes))
                if changes[0]["key"] == second:
                    self.assertEqual(saved[first]["id"], first)
                    return [{"key": second, "ok": False, "status": 429}]
                return [{"key": c["key"], "ok": True, "id": c["key"]} for c in changes]
            first, second = changes[0]["key"], changes[a.BATCH]["key"]
            with patch.object(bridge, "STATE", root), patch.object(bridge, "graph_events", side_effect=save) as graph:
                bridge.publish_busy_changes({}, "", "", ledger, changes, status)
                self.assertEqual(graph.call_count, 2)
                self.assertEqual(status["pending"], 45 - a.BATCH)
                self.assertTrue(status["slowed"])
                self.assertNotIn("failed", status)
                self.assertNotIn("submitted", ledger["holds"][changes[-1]["key"]])
                self.assertEqual(bridge.read_json(root / "busy-blocks.json"), ledger)

    def test_work_free_stays_free_but_independent_apple_time_is_busy(self):
        base = outlook(15, 30, showAs="free")
        same = local(15, 30, uid="work-uid")
        changed = local(35, 50, uid="work-uid")
        imported = local(15, 30, name="work-hash", workSource=True)
        self.assertEqual(a.desired_spans(capture(same, changed, imported), [base], {}, 5), [])
        personal = local(15, 30, uid="different", name="work-hash")
        self.assertEqual(a.desired_spans(capture(personal), [base], {}, 5), [(15, 30)])
        self.assertEqual(a.desired_spans(capture(changed), [], {}, 5, ["work-uid"]), [])

    def test_overlaps_recurring_occurrences_and_outlook_conflicts(self):
        items = capture(local(5, 45), local(30, 65), local(70, 80), local(70, 80), local(85, 99))
        rows = [outlook(2, 10), outlook(20, 30), outlook(40, 50, showAs="oof"), outlook(60, 88)]
        self.assertEqual(a.desired_spans(items, rows, {}, 6), [(10, 20), (30, 40), (50, 60), (88, 99)])

    def test_opaque_transactions_are_durable_and_only_times_leave(self):
        ledger = {}
        personal = capture(local(20, 40, name="Secret meeting", uid="personal-id", calendar="My home"))
        changes, _ = a.plan(personal, [], ledger, 4)
        self.assertEqual(len(changes), 1)
        create = changes[0]
        self.assertEqual(set(create), {"op", "key", "start", "end"})
        self.assertTrue(all(s not in json.dumps(changes) for s in ("Secret", "personal-id", "My home")))
        retry, _ = a.plan(personal, [], ledger, 5)
        self.assertEqual(changes, retry)
        remote = outlook(20, 40, token=create["key"], manageable=True)
        done, status = a.plan(personal, [remote], ledger, 6)
        self.assertEqual(done, [])
        self.assertEqual(status["confirmed"], 1)
        # Renaming or changing personal notes never updates the Outlook event.
        self.assertEqual(a.plan(capture(local(20, 40, name="Changed title")), [remote], ledger, 7)[0], [])
        moved, _ = a.plan(capture(local(50, 60)), [remote], ledger, 8)
        self.assertEqual([c["op"] for c in moved], ["create", "delete"])
        self.assertEqual(moved[1]["key"], create["key"])

    def test_owned_blocks_never_become_sources_and_other_busy_appointments_survive(self):
        token = str(uuid4())
        holds = {token: {"start": 35, "end": 55, "id": "block"}}
        ours = outlook(35, 55, token=token, id="block", uid="outlook-shadow", manageable=True)
        other = outlook(68, 80, id="other", name="busy", private=True)
        echoes = capture(local(35, 55, uid="outlook-shadow"), local(35, 55, neutral=True, workSource=True))
        changes, status = a.plan(echoes, [ours, other], holds, 6)
        self.assertEqual(changes, [{"op": "delete", "key": token, "id": "block"}])
        a.acknowledge(changes, [{"key": token, "ok": True}], holds, status, 7)
        self.assertEqual(a.plan(echoes, [other], holds, 8)[0], [])
        self.assertEqual(a.plan(capture(local(35, 55, neutral=True)), [other], holds, 8)[0][0]["op"], "create")

    def test_protected_and_missing_items_are_never_deleted_by_title(self):
        token = str(uuid4())
        holds = {token: {"start": 10, "end": 20, "id": "known"}}
        row = outlook(10, 20, id="known", token=token, manageable=False)
        changes, status = a.plan(capture(), [row], holds, 5)
        self.assertEqual((changes, status["protected"]), ([], 1))
        with self.assertRaises(ValueError):
            a.plan(capture(), [dict(row, token=None)], holds, 6)
        changes, status = a.plan(capture(local(10, 20)), [], holds, 7)
        self.assertEqual(changes[0]["op"], "ensure")
        a.acknowledge(changes, [{"key": token, "status": 404}], holds, status, 300)
        self.assertNotEqual(a.plan(capture(local(10, 20)), [], holds, 8)[0][0]["key"], token)

    def test_personal_event_already_named_busy_remains_the_source(self):
        holds, original_ids = {}, {}
        original = local(35, 55, neutral=True, workSource=True, localKey="original")
        op = a.plan(capture(original), [], holds, 3, apple_neutral=original_ids)[0][0]
        row = outlook(35, 55, token=op["key"], id="block", uid="remote", manageable=True)
        shadow = local(35, 55, neutral=True, workSource=True, localKey="different")
        self.assertEqual(a.plan(capture(original, shadow), [row], holds, 4, apple_neutral=original_ids)[0], [])
        self.assertEqual(a.plan(capture(shadow), [row], holds, 5, apple_neutral=original_ids)[0][0]["op"], "delete")

    def test_all_day_uses_source_midnights_on_both_dst_transitions(self):
        for start, end, hours in [("2026-03-08", "2026-03-09", 23), ("2026-11-01", "2026-11-02", 25)]:
            def midnight(day):
                return {"dateTime": day + "T00:00:00", "timeZone": "UTC"}
            raw = {"id": "test", "isAllDay": True, "start": midnight(start), "end": midnight(end),
                   "originalStartTimeZone": "Eastern Standard Time", "originalEndTimeZone": "Eastern Standard Time"}
            row = bridge.busy_row(raw, "owner", "America/Los_Angeles")
            self.assertEqual(row["end"] - row["start"], hours * 3600)
            raw["end"] = raw["start"]
            row = bridge.busy_row(raw, "owner", "America/Los_Angeles")
            self.assertEqual(row["end"] - row["start"], hours * 3600)
            self.assertEqual(bridge.normalize_events([raw])[0]["end"], end.replace("-", ""))

    def test_consent_is_separate_and_stale_captures_cannot_publish(self):
        with tempfile.TemporaryDirectory() as folder:
            state = Path(folder)
            cfg = state / "config.json"
            settings = {"account": "work@example.com", "tenant": "common"}
            owner = bridge.account_key(settings)
            bridge.write_json(cfg, settings)
            now = int(datetime.now(timezone.utc).timestamp())
            ticket = str(uuid4())
            with patch.multiple(bridge, STATE=state, CONFIG=cfg), patch.object(bridge, "graph_events", return_value=[]) as graph:
                args = SimpleNamespace(mode="all", owner=owner, calendar=[], cached=True, include_all_day=False,
                                       include_free=False, hours=None, before=0, after=0)
                bridge.set_busy_sources(args)
                self.assertEqual(graph.call_args.kwargs, {"changes": [], "availability_only": True})
                self.assertFalse(bridge.config().get("two_way"))
                selected = bridge.config()["busySelection"]
                self.assertEqual(selected, {"mode": "all", "calendars": [], "includeAllDay": False, "includeFree": False,
                                            "hours": None, "before": 0, "after": 0})
                data = {"accountKey": owner, "selection": selected, "start": now-100, "end": now+500,
                        "capturedAt": now, "zone": "UTC", "events": [local(now+10, now+60)]}
                bridge.write_json(state / f"busy-capture-{ticket}.json", data)
                def graph_call(settings, interactive, start, end, changes=None, **kwargs):
                    self.assertTrue(kwargs["availability_only"])
                    if changes:
                        self.assertIn(changes[0]["key"], bridge.busy_ledger(settings)["holds"])
                        return [{"key": changes[0]["key"], "ok": True, "id": "saved"}]
                    return []
                graph.side_effect = graph_call
                self.assertEqual(bridge.sync_busy(ticket)["blocks"], 1)
                self.assertIn("saved", [h["id"] for h in bridge.busy_ledger(settings)["holds"].values()])
                args.include_all_day = True
                bridge.set_busy_sources(args)
                self.assertTrue(bridge.config()["busySelection"]["includeAllDay"])
                graph.reset_mock()
                with self.assertRaises(bridge.BridgeError): bridge.sync_busy(ticket)
                graph.assert_not_called()
                args.mode = "off"
                bridge.set_busy_sources(args)
                self.assertFalse(bridge.config()["busySelection"]["includeAllDay"])
                graph.reset_mock()
                with self.assertRaises(bridge.BridgeError): bridge.sync_busy(ticket)
                graph.assert_not_called()
                legacy = {"id": "saved", "sensitivity": "private", "subject": "Busy"}
                graph.side_effect = None
                graph.return_value = [legacy]
                self.assertEqual(bridge.visible_events(settings, False, "", ""), [])


if __name__ == "__main__":
    unittest.main()
