import json
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import patch

import app


class OrganizationSchedulingTests(unittest.TestCase):
    def test_load_state_removes_legacy_snowfall_setting(self):
        with tempfile.TemporaryDirectory() as directory:
            data_dir = Path(directory)
            data_file = data_dir / "organization.json"
            data_file.write_text(json.dumps({"settings": {"snowfall": True}}), encoding="utf-8")

            with patch.object(app, "DATA_DIR", data_dir), patch.object(app, "DATA_FILE", data_file):
                state = app.load_state()

        self.assertNotIn("snowfall", state["settings"])

    def test_conflict_detection_reports_overlapping_event(self):
        state = app.default_state()
        state["events"].append(app.normalize_event({
            "id": "existing",
            "title": "Focus time",
            "start": "2027-01-11T09:00:00+01:00",
            "end": "2027-01-11T10:00:00+01:00",
        }))

        conflicts = app.event_conflicts(state, {
            "title": "Catch-up",
            "start": "2027-01-11T09:45:00+01:00",
            "end": "2027-01-11T10:15:00+01:00",
        })

        self.assertEqual(conflicts, ["Focus time"])

    def test_natural_language_handles_day_after_tomorrow(self):
        expected_day = app.now().date() + timedelta(days=2)

        result = app.parse_natural_input("Remind me day after tomorrow at 5 PM to study")

        self.assertEqual(result["title"], "study")
        self.assertEqual(datetime.fromisoformat(result["start"]).date(), expected_day)
        self.assertEqual(datetime.fromisoformat(result["start"]).hour, 17)

    def test_natural_language_handles_relative_minutes_and_typos(self):
        before = app.now()

        result = app.parse_natural_input("Remimd me in 20 minuts to wrtie notes")
        start = datetime.fromisoformat(result["start"])

        self.assertEqual(result["title"], "wrtie notes")
        self.assertGreaterEqual(start, before + timedelta(minutes=19))
        self.assertLessEqual(start, before + timedelta(minutes=21))

    def test_natural_language_accepts_relative_time_without_a_unit(self):
        before = app.now()

        result = app.parse_natural_input("Remind me in 20 to call Sam")
        start = datetime.fromisoformat(result["start"])

        self.assertEqual(result["title"], "call Sam")
        self.assertGreaterEqual(start, before + timedelta(minutes=19))
        self.assertLessEqual(start, before + timedelta(minutes=21))

    def test_natural_language_accepts_shorthand_relative_units(self):
        before = app.now()

        minutes = app.parse_natural_input("Remind me in 20m to call Sam")
        hours = app.parse_natural_input("Remind me in 2h to call Alex")
        minute_start = datetime.fromisoformat(minutes["start"])
        hour_start = datetime.fromisoformat(hours["start"])

        self.assertEqual(minutes["title"], "call Sam")
        self.assertEqual(hours["title"], "call Alex")
        self.assertGreaterEqual(minute_start, before + timedelta(minutes=19))
        self.assertLessEqual(minute_start, before + timedelta(minutes=21))
        self.assertGreaterEqual(hour_start, before + timedelta(hours=1, minutes=59))
        self.assertLessEqual(hour_start, before + timedelta(hours=2, minutes=1))

    def test_natural_language_places_request_in_first_free_work_slot(self):
        state = app.default_state()
        today = app.now().date()
        state["events"].append(app.normalize_event({
            "id": "busy",
            "title": "Morning block",
            "start": datetime.combine(today, datetime.min.time(), app.BERLIN).replace(hour=9).isoformat(),
            "end": datetime.combine(today, datetime.min.time(), app.BERLIN).replace(hour=10).isoformat(),
        }))

        result = app.parse_natural_input("Schedule wrtie notes at any free work hour", state)
        start = datetime.fromisoformat(result["start"])

        self.assertEqual(result["title"], "wrtie notes")
        self.assertGreaterEqual(start.hour, 10)
        self.assertLess(start.hour, 17)

    def test_berlin_timezone_keeps_standard_and_daylight_offsets(self):
        winter = app.parse_iso("2027-01-15T09:00:00+01:00", "start")
        summer = app.parse_iso("2027-07-15T09:00:00+02:00", "start")

        self.assertEqual(winter.utcoffset(), timedelta(hours=1))
        self.assertEqual(summer.utcoffset(), timedelta(hours=2))

    def test_scheduler_avoids_all_day_events_and_uses_work_hours(self):
        state = app.default_state()
        today = app.now().date()
        state["events"].append(app.normalize_event({
            "id": "busy-day",
            "title": "Day off",
            "start": today.isoformat(),
            "end": today.isoformat(),
            "allDay": True,
        }))
        state["tasks"].append(app.normalize_task({
            "id": "task",
            "title": "Write outline",
            "duration": 30,
            "due": datetime.combine(today + timedelta(days=2), datetime.min.time(), app.BERLIN).isoformat(),
        }))

        result = app.schedule_tasks(state)

        suggestion = result["suggestions"][0]
        start = datetime.fromisoformat(suggestion["start"])
        self.assertGreater(start.date(), today)
        self.assertEqual((start.hour, start.minute), (9, 0))

    def test_recurring_events_block_future_task_slots(self):
        state = app.default_state()
        today = app.now().date()
        recurring_start = datetime.combine(today, datetime.min.time(), app.BERLIN).replace(hour=9)
        state["events"].append(app.normalize_event({
            "id": "daily",
            "title": "Daily stand-up",
            "start": recurring_start.isoformat(),
            "end": (recurring_start + timedelta(hours=1)).isoformat(),
            "recurrence": "daily",
        }))

        occurrence = app.event_occurrence(state["events"][0], today + timedelta(days=1))

        self.assertIsNotNone(occurrence)
        self.assertEqual(occurrence[0].date(), today + timedelta(days=1))
        self.assertEqual(occurrence[0].hour, 9)

    def test_public_state_never_exposes_google_tokens(self):
        state = app.default_state()
        state["google"].update({"accessToken": "access-secret", "refreshToken": "refresh-secret"})

        result = app.public_state(state)

        self.assertEqual(result["google"], {"connected": True})


if __name__ == "__main__":
    unittest.main()
