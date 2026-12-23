from datetime import datetime
import argparse
import json
from pathlib import Path
import plistlib
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch
from uuid import UUID, uuid4
from zoneinfo import ZoneInfo

import availability as a
import bridge
import direct_graph
import two_way
from test_availability import capture, local, outlook


ZONE = ZoneInfo("America/New_York")
WORKDAY = {"days": [1, 2, 3, 4, 5], "start": 540, "end": 1080}


def at(*parts):
    return int(datetime(*parts, tzinfo=ZONE).timestamp())


def week(*events, start=(2026, 12, 21), end=(2027, 1, 4), **rules):
    return {"start": at(*start), "end": at(*end), "zone": ZONE.key, "events": list(events),
            "selection": {"mode": "all", "calendars": [], **rules}}


class Rules(unittest.TestCase):
    def spans(self, data, now=None, originals=()):
        return a.desired_spans(data, list(originals), {}, now or data["start"])

    def test_work_hours_clip_evenings_and_weekends(self):
        evening = local(at(2026, 12, 23, 17), at(2026, 12, 23, 21))
        saturday = local(at(2026, 12, 26, 10), at(2026, 12, 26, 12))
        trip = local(at(2026, 12, 24, 20), at(2026, 12, 28, 10))
        self.assertEqual(self.spans(week(evening, saturday, trip, hours=WORKDAY)), [
            (at(2026, 12, 23, 17), at(2026, 12, 23, 18)), (at(2026, 12, 25, 9), at(2026, 12, 25, 18)),
            (at(2026, 12, 28, 9), at(2026, 12, 28, 10))])

    def test_clock_time_survives_daylight_saving(self):
        # March 14, 2027 has 23 hours and November 7, 2027 has 25.
        for month, day, length in ((3, 14, 23), (11, 7, 25)):
            whole = local(at(2027, month, day - 2), at(2027, month, day + 3))
            data = week(whole, start=(2027, month, day - 3), end=(2027, month, day + 4))
            sunday, = self.spans({**data, "selection": {"mode": "all", "hours": {"days": [7], "start": 0, "end": 1440}}})
            self.assertEqual(sunday, (at(2027, month, day), at(2027, month, day + 1)))
            self.assertEqual(sunday[1] - sunday[0], length * 3600)
            morning, = self.spans({**data, "selection": {"mode": "all", "hours": {"days": [7], "start": 540, "end": 1080}}})
            self.assertEqual(morning, (at(2027, month, day, 9), at(2027, month, day, 18)))

    def test_night_shift_belongs_to_the_day_it_starts(self):
        whole = local(at(2026, 12, 22), at(2026, 12, 26))
        data = week(whole, hours={"days": [3], "start": 1320, "end": 360})
        self.assertEqual(self.spans(data), [(at(2026, 12, 23, 22), at(2026, 12, 24, 6))])

    def test_travel_time_surrounds_timed_events_only(self):
        visit = (at(2026, 12, 23, 13), at(2026, 12, 23, 14))
        data = week(local(*visit), local(at(2026, 12, 25), at(2026, 12, 26), allDay=True), before=30, after=15)
        self.assertEqual(self.spans(data), [(visit[0] - 1800, visit[1] + 900), (at(2026, 12, 25), at(2026, 12, 26))])
        # A meeting that starts during the trip home is already protected by Outlook.
        meeting = outlook(visit[1] + 300, visit[1] + 3600)
        self.assertEqual(self.spans(data, originals=[meeting])[0], (visit[0] - 1800, visit[1] + 300))

    def test_trip_home_stays_protected_after_the_event_ends(self):
        visit = (at(2026, 12, 23, 13), at(2026, 12, 23, 14))
        data = week(local(*visit), after=30)
        for minutes, expected in ((10, 1), (29, 1), (31, 0)):
            self.assertEqual(len(self.spans(data, now=visit[1] + minutes * 60)), expected)

    def test_overlaps_report_digests_for_real_double_bookings_only(self):
        noon = at(2026, 12, 23, 12)
        dentist = local(noon, noon + 3600, localKey="dentist")
        data = {**week(dentist, local(noon, noon + 3600, localKey="echo", neutral=True, name="busy"),
                       local(at(2026, 12, 23), at(2026, 12, 24), localKey="holiday", allDay=True),
                       local(noon, noon + 3600, localKey="copy", uid="work-uid")), "accountKey": "owner"}
        rows = [outlook(noon + 1800, noon + 5400, id="raw-id"),
                outlook(noon + 1800, noon + 5400, id="maybe", uid="b", showAs="tentative"),
                outlook(noon, noon + 3600, id="free", uid="c", showAs="free"),
                outlook(at(2026, 12, 23), at(2026, 12, 24), id="offsite", uid="d", showAs="oof", allDay=True),
                outlook(noon + 3600, noon + 7200, id="adjacent", uid="e")]
        for row in rows:
            row.setdefault("token", None)
        _, status = a.plan(data, rows, {}, data["start"])
        self.assertEqual({(o["local"], o["start"], o["end"]) for o in status["overlaps"]}, {("dentist", noon + 1800, noon + 3600)})
        uid = bridge.normalize_events([{"id": "raw-id", "start": {"dateTime": "2026-12-23T17:30:00", "timeZone": "UTC"},
                                        "end": {"dateTime": "2026-12-23T18:30:00", "timeZone": "UTC"}}])[0]["uid"]
        self.assertIn(uid, {o["work"] for o in status["overlaps"]})
        self.assertNotIn("raw-id", json.dumps(status))
        # An overlap that has passed, or that is more than a month away, is not news.
        self.assertEqual(a.plan(data, rows, {}, noon + 3601)[1]["overlaps"], [])
        self.assertEqual(a.plan(data, rows, {}, noon - 31 * a.DAY)[1]["overlaps"], [])

    def test_saved_rules_are_validated(self):
        good = {"mode": "all", "calendars": []}
        self.assertEqual(bridge.busy_selection({**good, "hours": {"days": [5, 1, 1], "start": 0, "end": 1440}})["hours"]["days"], [1, 5])
        for bad in ({"hours": {"days": [], "start": 0, "end": 60}}, {"hours": {"days": [8], "start": 0, "end": 60}},
                    {"hours": {"days": [1], "start": 60, "end": 60}}, {"hours": {"days": [1], "start": 0, "end": 1441}},
                    {"before": -5}, {"after": 121}, {"after": "15"}, {"includeFree": 1}):
            with self.assertRaises(bridge.BridgeError, msg=bad):
                bridge.busy_selection({**good, **bad})
        self.assertEqual(bridge.hours_argument("1,2,3,4,5@540-1080"), WORKDAY)
        for bad in ("0@1-2", "1@1", "1,@1-2", "1@-5-9", "all"):
            with self.assertRaises(argparse.ArgumentTypeError):
                bridge.hours_argument(bad)

    def test_receipts_are_unique_and_tied_to_one_mailbox(self):
        tokens = {a.mint("owner") for _ in range(500)}
        self.assertEqual(len(tokens), 500)
        for token in tokens:
            self.assertEqual(str(UUID(token)), token)
            # graph.ps1 accepts this shape.
            self.assertRegex(token, r"^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$")
            self.assertTrue(a.minted("owner", token))
            self.assertFalse(a.minted("someone else", token))
            self.assertFalse(a.minted("owner", token.upper()) and token != token.upper())
        for other in (None, "", "localevent:123", str(uuid4())):
            self.assertFalse(a.minted("owner", other))


class Throttling(unittest.TestCase):
    def client(self, *failures):
        client = direct_graph.Client("unit-test")
        client.send = Mock(side_effect=[*failures, {"ok": True}])
        return client

    def test_requested_pause_is_honored(self):
        with patch.object(direct_graph.time, "sleep") as sleep:
            client = self.client(direct_graph.GraphError(429, 7), direct_graph.GraphError(429))
            self.assertEqual(client.request("POST", "url", {}), {"ok": True})
            self.assertEqual([c.args[0] for c in sleep.call_args_list], [7, 2])

    def test_uncertain_writes_and_long_pauses_are_not_repeated(self):
        with patch.object(direct_graph.time, "sleep") as sleep:
            for method, error in (("POST", direct_graph.GraphError(503)), ("DELETE", direct_graph.GraphError(504, 1)),
                                  ("GET", direct_graph.GraphError(429, 600)), ("GET", direct_graph.GraphError(500))):
                client = self.client(error)
                with self.assertRaises(direct_graph.GraphError):
                    client.request(method, "url")
                client.send.assert_called_once()
            sleep.assert_not_called()
            client = self.client(*[direct_graph.GraphError(503)] * 4)
            with self.assertRaises(direct_graph.GraphError):
                client.request("GET", "url")
            self.assertEqual(client.send.call_count, 4)

    def test_pause_is_read_from_the_reply(self):
        reply = Mock(status=429, getheader=Mock(return_value="12"))
        connection = Mock(getresponse=Mock(return_value=reply))
        with patch.object(direct_graph.http.client, "HTTPSConnection", return_value=connection):
            for header, pause in (("12", 12), (None, None), ("Wed, 23 Dec 2026 10:00:00 GMT", None)):
                reply.getheader.return_value = header
                with self.assertRaises(direct_graph.GraphError) as caught:
                    direct_graph.Client("unit-test").send("GET", direct_graph.ROOT + "/calendar", None, None)
                self.assertEqual((caught.exception.status, caught.exception.pause), (429, pause))

    def test_throttled_changes_stay_pending_without_an_alarm(self):
        for code, flag in ((429, "slowed"), (503, "slowed"), (400, "failed")):
            holds = {"key": {"start": 1, "end": 2}}
            status = {"pending": 1, "protected": 0}
            a.acknowledge([{"op": "create", "key": "key"}], [{"key": "key", "ok": False, "status": code}], holds, status, 5)
            self.assertEqual(status, {"pending": 1, "protected": 0, flag: True})


class MacContract(unittest.TestCase):
    """The Mac app and the helper ship together but are compiled apart."""

    def run_helper(self, *arguments):
        with patch.object(sys, "argv", ["bridge-helper", *arguments]), patch("builtins.print") as output:
            bridge.main()
        return output.call_args and output.call_args.args[0]

    def test_arguments_sent_by_the_app_are_accepted(self):
        with tempfile.TemporaryDirectory() as folder:
            state = Path(folder)
            settings = {"account": "work@example.com", "tenant": "common"}
            owner = bridge.account_key(settings)
            bridge.write_json(state / "config.json", settings)
            with patch.multiple(bridge, STATE=state, CONFIG=state / "config.json", STATUS=state / "status.json"), \
                    patch.object(bridge, "graph_events", return_value=[]):
                # AvailabilityCheck.swift pins the same list.
                self.run_helper("set-busy-sources", "--owner", owner, "--mode", "all", "--include-free",
                                "--hours", "1,2,3,4,5@540-1080", "--before", "15", "--after", "30")
                saved = json.loads(self.run_helper("status"))["busySelection"]
                self.assertEqual(saved, {"mode": "all", "calendars": [], "includeAllDay": False, "includeFree": True,
                                         "hours": WORKDAY, "before": 15, "after": 30})
                self.run_helper("set-busy-sources", "--owner", owner, "--mode", "off")
                saved = json.loads(self.run_helper("status"))["busySelection"]
                self.assertEqual(saved, {"mode": "off", "calendars": [], "includeAllDay": False, "includeFree": False,
                                         "hours": None, "before": 0, "after": 0})
            ticket = str(uuid4())
            with patch.object(bridge, "STATE", state), patch.object(bridge, "sync_busy", return_value={}) as sync, \
                    patch.object(bridge, "preview_busy", return_value={}) as preview:
                self.run_helper("sync-busy", "--ticket", ticket, "--adopt")
                sync.assert_called_once_with(ticket, refresh=False, adopt=True)
                self.run_helper("preview-busy", "--ticket", ticket)
                preview.assert_called_once_with(ticket)

    def test_preview_uses_read_permission_until_availability_is_on(self):
        client = direct_graph.Client("unit-test")
        client.checked = "work@example.com"
        client.request = Mock(return_value={"value": []})
        client.run({"account": "work@example.com"}, "2026-12-01", "2026-12-02", None, False, False, None)
        self.assertIn("iCalUId", client.request.call_args.args[1])
        for selection, writing in ((a.OFF, False), ({"mode": "all", "calendars": []}, True)):
            with tempfile.TemporaryDirectory() as folder:
                state, ticket = Path(folder), str(uuid4())
                settings = {"account": "work@example.com", "busySelection": selection}
                bridge.write_json(state / "config.json", settings)
                bridge.write_json(state / f"busy-capture-{ticket}.json", {
                    **week(local(at(2026, 12, 23, 12), at(2026, 12, 23, 13)), after=15),
                    "accountKey": bridge.account_key(settings), "capturedAt": at(2026, 12, 22)})
                with patch.multiple(bridge, STATE=state, CONFIG=state / "config.json"), \
                        patch.object(bridge.time, "time", return_value=at(2026, 12, 22)), \
                        patch.object(bridge, "graph_request", return_value=[]) as request:
                    result = bridge.preview_busy(ticket)
                self.assertEqual(result, {"blocks": 1, "add": 1, "remove": 0, "next": [
                    {"start": at(2026, 12, 23, 12), "end": at(2026, 12, 23, 13, 15)}]})
                self.assertEqual(request.call_args.kwargs, {"availability_only": writing})
                self.assertFalse((state / "busy-blocks.json").exists())

    def test_release_build_compiles_every_source(self):
        root = Path(bridge.__file__).parent / "macos"
        script = (root / "build.sh").read_text()
        for source in root.glob("*.swift"):
            self.assertIn(f"/macos/{source.name}", script)

    def test_every_signature_declares_calendar_access(self):
        root = Path(bridge.__file__).parent / "macos"
        granted = plistlib.loads((root / "Syncalo.entitlements").read_bytes())
        self.assertEqual(granted, {"com.apple.security.personal-information.calendars": True})
        signed = [line for line in (root / "build.sh").read_text().splitlines()
                  if "codesign --force" in line and line.endswith('"$bundle"')]
        self.assertEqual(len(signed), 2)
        for line in signed:
            self.assertIn('--entitlements "$entitlements"', line)


class Renaming(unittest.TestCase):
    def test_an_upgraded_mac_keeps_its_records_folder(self):
        with tempfile.TemporaryDirectory() as root:
            library = Path(root)
            self.assertEqual(bridge.support_folder(library).name, "Syncalo")
            (library / "Outlook Calendar Bridge").mkdir()
            self.assertEqual(bridge.support_folder(library).name, "Outlook Calendar Bridge")
            (library / "Syncalo").mkdir()
            self.assertEqual(bridge.support_folder(library).name, "Syncalo")

    def test_identifiers_already_in_calendars_never_change(self):
        # Calendar Bridge 0.8.0 wrote these values. A new one would strand or duplicate its events.
        self.assertEqual(a.mark("owner", b"seed").hex(), "90344188699a")
        self.assertEqual(two_way.transaction("calendar", "event"), "0f6228a2-958e-5fcb-8745-0bc7fb4062d9")


class Damage(unittest.TestCase):
    def test_unreadable_records_never_print_their_contents(self):
        with tempfile.TemporaryDirectory() as home:
            state = Path(home) / "Library/Application Support/Outlook Calendar Bridge/state"
            state.mkdir(parents=True)
            (state / "config.json").write_text('{"account": "person@example.com", ')
            result = subprocess.run([sys.executable, "bridge.py", "status"], capture_output=True, text=True,
                                    env={"HOME": home}, cwd=Path(bridge.__file__).parent)
            self.assertEqual((result.returncode, result.stdout), (1, ""))
            self.assertEqual(result.stderr.strip(), "The saved sync records could not be read.")


if __name__ == "__main__":
    unittest.main()
