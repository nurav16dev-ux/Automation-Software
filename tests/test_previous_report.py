"""Which saved report is used when nobody uploads a previous report."""
from datetime import date, datetime, time, timedelta
from pathlib import Path
import os
import tempfile
import unittest
from unittest.mock import patch

import previous_report as pr
import report_database as db

DAY = date(2027, 1, 1)


class ReportTime(unittest.TestCase):
    def test_names(self):
        for name, expected in {
            "Daily stock report New 01-01-2027_12 PM.xlsm": time(12),
            "Daily stock report 01-01-2027 4 PM.xlsm": time(16),
            "Daily stock report 01-01-2027 2-30 PM (replaced 01-01-2027 04-05 PM).xlsm": time(14, 30),
            "Main report 01-01-2027 4 PM.xlsx": None,
            "Daily stock report New 01-01-2027_10am.xlsm": time(10),
            "Daily stock report New 01-01-2027_4_Pm.xlsm": time(16),
            "Daily stock report New 01-01-2027_12pm (1).xlsm": time(12),
            "Daily stock report New 01-01-2027_2-30 PM.xlsm": time(14, 30),
            "Daily stock report New 01-01-2027_12 PM Main Report.xlsx": None,
            "~$Daily stock report New 01-01-2027_12 PM.xlsm": None,
            "Daily stock report New 02-01-2027_12 PM.xlsm": None,
            pr.AUTO_PREFIX + "Daily stock report New 01-01-2027_12 PM.xlsm": None,
        }.items():
            self.assertEqual(pr.report_time(name, DAY), expected, name)


class FindPrevious(unittest.TestCase):
    def find(self, cutoff, saved=(), uploaded=()):
        with tempfile.TemporaryDirectory() as folder:
            for label, age in saved:
                path = Path(folder) / f"Daily stock report New 01-01-2027_{label}.xlsm"
                path.write_bytes(b"x")
                stamp = (datetime.now() - timedelta(minutes=age)).timestamp()
                os.utime(path, (stamp, stamp))
            items = [{"at": at, "when": datetime.now().astimezone() - timedelta(minutes=age), "name": name}
                     for at, age, name in uploaded]
            with patch.object(pr, "report_folder", return_value=Path(folder)), \
                 patch.object(pr, "daily_stock_folder", return_value=Path(folder) / "none"), \
                 patch.object(pr, "default_stock_folder", return_value=Path(folder) / "none"), \
                 patch.object(pr, "_uploaded_files", return_value=items):
                found = pr.find_previous(DAY, cutoff)
        return found and found["name"].removeprefix("Daily stock report New 01-01-2027_")

    def test_only_reports_before_the_cutoff(self):
        saved = [("12 PM", 9), ("4 PM", 5), ("6 PM", 1)]
        self.assertEqual(self.find(time(16), saved), "12 PM.xlsm")
        self.assertEqual(self.find(time(18), saved), "4 PM.xlsm")
        self.assertIsNone(self.find(time(12), saved))

    def test_latest_saved_copy_wins(self):
        self.assertEqual(self.find(time(16), [("12 PM", 9), ("12 PM (2)", 2)]), "12 PM (2).xlsm")
        self.assertEqual(self.find(time(16), [("12 PM", 9)], [(time(12), 1, "team copy")]), "team copy")
        self.assertEqual(self.find(time(16), [("12 PM", 1)], [(time(12), 9, "team copy")]), "12 PM.xlsm")

    def test_morning_file_uploaded_earlier(self):
        self.assertEqual(self.find(time(12), (), [(time(10), 5, "10am")]), "10am")



class Folders(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        for name, value in (("REPORTS_ROOT", self.root), ("FOLDER_SETTING", self.root / "setting.json"), ("_record_output", lambda *a: None)):
            patcher = patch.object(db, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)
        patcher = patch.object(pr, "_uploaded_files", return_value=[])
        patcher.start()
        self.addCleanup(patcher.stop)

    def files(self):
        return sorted(p.relative_to(self.root).as_posix() for p in self.root.rglob("*") if p.is_file())

    def test_daily_stock_holds_one_file_and_keeps_the_old_ones(self):
        db.save_daily_stock(1, "12 PM", b"first", DAY).write_bytes(b"edited by the team")
        self.assertEqual(pr.find_previous(DAY, time(16))["path"].read_bytes(), b"edited by the team")
        db.save_daily_stock(2, "4 PM", b"four", DAY)
        self.assertEqual(self.files(), [
            "DAILY STOCK REPORT/Daily stock report 01-01-2027 4 PM.xlsm",
            "DAILY STOCK REPORT/Old versions/2027/01 January/Daily stock report 01-01-2027 12 PM.xlsm"])
        # 4 PM made again: it starts from the kept 12 PM, and both 4 PM files stay
        self.assertEqual(pr.find_previous(DAY, time(16))["path"].read_bytes(), b"edited by the team")
        db.save_daily_stock(3, "4 PM", b"four again", DAY)
        db.save_daily_stock(4, "4 PM", b"four once more", DAY)
        kept = sorted(p.read_bytes() for p in self.root.rglob("*.xlsm"))
        self.assertEqual(kept, [b"edited by the team", b"four", b"four again", b"four once more"])
        self.assertEqual([p.read_bytes() for p in db.working_files()], [b"four once more"])

    def test_morning_file_saved_by_the_team_is_used_for_the_first_report(self):
        db.save_daily_stock(1, "6 PM", b"yesterday", date(2026, 12, 31))
        self.assertIsNone(pr.find_previous(DAY, time(12)))
        for name in ("Daily stock report 01-01-2027 10 AM.xlsm", "Daily stock report New 01-01-2027_10am.xlsm",
                     "Daily stock report New 01-01-2027_10AM (1).xlsm"):
            path = db.daily_stock_folder() / name
            path.write_bytes(b"morning")
            self.assertEqual(pr.find_previous(DAY, time(12))["name"], name)
            path.unlink()
        (db.daily_stock_folder() / "Daily stock report New 01-01-2027_10am.xlsm").write_bytes(b"morning")
        db.save_daily_stock(2, "12 PM", b"twelve", DAY)
        self.assertEqual([p.read_bytes() for p in db.working_files()], [b"twelve"])

    def test_main_report_is_kept_when_made_again(self):
        db.save_main_only(1, "4 PM", b"one", DAY)
        db.save_main_only(2, "4 PM", b"two", DAY)
        self.assertEqual((self.root / "MAIN REPORTS/Main report 01-01-2027 4 PM.xlsx").read_bytes(), b"two")
        self.assertEqual([p.read_bytes() for p in (self.root / "MAIN REPORTS/Old versions").rglob("*.xlsx")], [b"one"])

    def test_another_folder_can_be_chosen(self):
        db.save_daily_stock(1, "12 PM", b"first", DAY)
        other = self.root / "Team folder"
        other.mkdir()
        (other / "Salary.xlsm").write_bytes(b"not a report")
        db.set_daily_stock_folder(f'"{other}"')
        self.assertEqual(pr.find_previous(DAY, time(16))["path"].read_bytes(), b"first")  # still found
        db.save_daily_stock(2, "4 PM", b"four", DAY)
        db.save_daily_stock(3, "6 PM", b"six", DAY)
        self.assertEqual(sorted(p.relative_to(other).as_posix() for p in other.rglob("*.xlsm")), [
            "Daily stock report 01-01-2027 6 PM.xlsm",
            "Old versions/2027/01 January/Daily stock report 01-01-2027 4 PM.xlsm", "Salary.xlsm"])

    def test_unsuitable_folders_are_refused(self):
        many = self.root / "many"
        many.mkdir()
        for label in ("12 PM", "4 PM"):
            (many / f"Daily stock report New 01-01-2027_{label}.xlsm").write_bytes(b"x")
        for text in ("", "Daily Stock", "https://drive.google.com/drive/folders/x", str(self.root / "missing"), str(many)):
            with self.assertRaises(ValueError, msg=text):
                db.set_daily_stock_folder(text)
        self.assertEqual(db.daily_stock_folder(), self.root / "DAILY STOCK REPORT")


if __name__ == "__main__":
    unittest.main()
