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
                bridge.set_busy_sources(SimpleNamespace(mode="all", owner=owner, calendar=[], cached=True))
                self.assertEqual(graph.call_args.kwargs, {"changes": [], "availability_only": True})
                self.assertFalse(bridge.config().get("two_way"))
                selected = bridge.config()["busySelection"]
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
                bridge.set_busy_sources(SimpleNamespace(mode="off", owner=owner, calendar=[], cached=True))
                graph.reset_mock()
                with self.assertRaises(bridge.BridgeError): bridge.sync_busy(ticket)
                graph.assert_not_called()
                legacy = {"id": "saved", "sensitivity": "private", "subject": "Busy"}
                graph.side_effect = None
                graph.return_value = [legacy]
                self.assertEqual(bridge.visible_events(settings, False, "", ""), [])


if __name__ == "__main__":
    unittest.main()
