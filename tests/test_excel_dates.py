import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Playwright" / "DailyReport"))
from excel_dates import fix_date_columns, parse_date_text  # noqa: E402


class ExcelDatesTest(unittest.TestCase):
    def test_parse_formats(self):
        day = datetime(2026, 12, 13)
        for text in ["13 Dec 2026", "13-12-2026", "13/12/2026", "2026-12-13", "13-Dec-2026",
                     "Dec 13, 2026", "13 December 2026"]:
            self.assertEqual(parse_date_text(text), (day, False), text)
        self.assertEqual(parse_date_text("13-12-2026 05:30:10 PM"), (datetime(2026, 12, 13, 17, 30, 10), True))
        self.assertEqual(parse_date_text("2026-12-13 09:05:00"), (datetime(2026, 12, 13, 9, 5), True))
        for text in ["", "None", "Airtel", "31-02-2026", "12345", "13 Foo 2026", 46000]:
            self.assertIsNone(parse_date_text(text), text)

    def test_fix_only_date_columns(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "stats.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.append(["ID Name", "date", "desc", "Txn Time"])
            sheet.append(["THIS", "13 Dec 2026", "13-12-2026", "13-12-2026 10:00:00"])
            sheet.append(["THIS", "", "x", "not a date"])
            book.save(path)
            self.assertEqual(fix_date_columns(path), 2)
            sheet = load_workbook(path).active
            self.assertEqual(sheet["B2"].value, datetime(2026, 12, 13))
            self.assertEqual(sheet["B2"].number_format, "dd-mm-yyyy")
            self.assertEqual(sheet["C2"].value, "13-12-2026")  # not a date column: left alone
            self.assertEqual(sheet["D2"].value, datetime(2026, 12, 13, 10))
            self.assertEqual(sheet["D3"].value, "not a date")
            self.assertEqual(fix_date_columns(path), 0)  # second run changes nothing


if __name__ == "__main__":
    unittest.main()
