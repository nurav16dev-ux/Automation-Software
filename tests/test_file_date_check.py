import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport" / "APIs"))
import api_transactions as api  # noqa: E402


class FileDateCheckTests(unittest.TestCase):
    """A page that no longer shows its dates is not a failure: the file's rows decide."""

    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.file = Path(self.dir.name) / "export.csv"

    def tearDown(self):
        self.dir.cleanup()
        api._PAGE_DATES_UNCONFIRMED.clear()

    def write(self, days):
        lines = ["Order No,Date & Time,Amount"] + [f"{i},{d} 10:15:00,100" for i, d in enumerate(days)]
        self.file.write_text("\n".join(lines), encoding="utf-8")

    def test_page_confirmed_skips_the_file_check(self):
        self.write(["2026-12-01"])
        self.assertEqual(api.check_file_dates("Account_01", self.file, date(2026, 12, 30), date(2026, 12, 30)), "")

    def test_right_dates_in_file_pass(self):
        self.write(["2026-12-30"] * 20)
        api._PAGE_DATES_UNCONFIRMED.add("Account_01")
        self.assertEqual(api.check_file_dates("Account_01", self.file, date(2026, 12, 30), date(2026, 12, 30)), "")

    def test_wrong_dates_in_file_fail(self):
        self.write(["2026-12-29"] * 20)
        api._PAGE_DATES_UNCONFIRMED.add("Account_01")
        with self.assertRaises(RuntimeError):
            api.check_file_dates("Account_01", self.file, date(2026, 12, 30), date(2026, 12, 30))


if __name__ == "__main__":
    unittest.main()
