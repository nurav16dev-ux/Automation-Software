"""MROBO Purchase: the portal's Export > All gives only the newest 2,500 purchases of an ID."""
import importlib.util
import sys
import unittest
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport"


def _load():
    from unittest import mock
    import os
    # Placeholder test ID so the script's start-up check passes (no portal is opened).
    env = {"MROBOTICS_01_USERNAME": "test-id", "MROBOTICS_01_PASSWORD": "test-only"}
    with mock.patch.dict(os.environ, {k: v for k, v in env.items() if not os.environ.get(k)}):
        return _exec()


def _exec():
    sys.path.insert(0, str(ROOT))
    sys.path.insert(0, str(ROOT / "MROBO"))
    spec = importlib.util.spec_from_file_location("dp_mrobo_test", ROOT / "MROBO" / "Download_Purchase_MROBO.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class RangeProblemTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        try:
            cls.m = _load()
        except Exception as error:  # the bot's own imports (Playwright etc.) are missing
            raise unittest.SkipTest(f"MROBO script could not be imported: {error}")

    def _dates(self, start, end, count):
        days = (end - start).days + 1
        return [start + timedelta(days=i % days) for i in range(count)]

    def _set(self, day):
        self.m.DATE_FROM = self.m.DATE_TO = day

    def test_no_purchases_after_the_newest_one(self):
        self._set(date(2026, 12, 24))
        seen = self._dates(date(2026, 2, 10), date(2026, 12, 23), 2500)
        self.assertEqual(self.m.range_problem(seen, 0),
                         "No purchases for this ID on 24-12-2026. Its newest purchase on the portal is 23-12-2026.")

    def test_a_date_at_the_edge_of_the_newest_2500_may_be_incomplete(self):
        self._set(date(2026, 12, 18))
        seen = self._dates(date(2026, 12, 18), date(2026, 12, 25), 2500)
        self.assertIn("may be incomplete (318 rows found)", self.m.range_problem(seen, 318))

    def test_a_date_older_than_the_newest_2500_is_too_old(self):
        self._set(date(2026, 12, 10))
        seen = self._dates(date(2026, 12, 18), date(2026, 12, 25), 2500)
        self.assertIn("too old to download this way", self.m.range_problem(seen, 0))

    def test_a_date_inside_the_export_is_fine(self):
        self._set(date(2026, 12, 23))
        seen = self._dates(date(2026, 12, 18), date(2026, 12, 25), 2500)
        self.assertEqual(self.m.range_problem(seen, 360), "")
        self.assertEqual(self.m.range_problem(self._dates(date(2026, 12, 1), date(2026, 12, 25), 900), 40), "")


if __name__ == "__main__":
    unittest.main()
