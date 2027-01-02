import os
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook

import download_log
from report_database import connect_db


@unittest.skipUnless(os.environ.get("PGDATABASE"), "needs a test database")

# Keep test runs out of this PC's real run list (.runtime/hub-runs.jsonl).
def setUpModule():
    import tempfile as _tempfile
    from pathlib import Path as _Path
    import hub_runs as _hub_runs
    _folder = _Path(_tempfile.mkdtemp())
    _hub_runs.RUNS_FILE = _folder / "hub-runs.jsonl"
    _hub_runs.PROGRESS_DIR = _folder / "provider-progress"

class DownloadLogTests(unittest.TestCase):
    def setUp(self):
        download_log.ensure_schema()
        with connect_db() as conn:
            conn.execute("DELETE FROM app.hub_downloads")

    def _rows(self):
        with connect_db() as conn:
            return conn.execute("SELECT provider, operation, account, date_from, date_to, started_by, status, "
                                "detail, file_path, file_name, file_size_bytes, sheet_count, row_count "
                                "FROM app.hub_downloads ORDER BY id").fetchall()

    def test_completed_download_saves_path_and_summary(self):
        folder = Path(tempfile.mkdtemp())
        path = folder / "Balance 14-12-2026.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(["API Name", "ID Name", "Date"])
        sheet.append(["Kohinoor", 1, "x"])
        sheet.append(["Kohinoor", 2, "y"])
        other = book.create_sheet("All figures")
        other.append(["API Name"])
        other.append(["Kohinoor"])
        book.save(path)
        job = {"label": "Kohinoor", "status": "completed", "report": path, "detail": "",
               "started_at": "2026-12-16T09:15:00", "started_by": "Ritesh"}
        self.assertTrue(download_log.record("j1", job, provider="kohinoor", operation="ocpm", account="02",
                                            date_from=date(2026, 12, 14), date_to=date(2026, 12, 14)))
        (row,) = self._rows()
        self.assertEqual(row[:8], ("kohinoor", "ocpm", "02", date(2026, 12, 14), date(2026, 12, 14), "Ritesh",
                                   "completed", None))
        self.assertEqual(row[8], str(path))
        self.assertEqual(row[9], "Balance 14-12-2026.xlsx")
        self.assertEqual(row[10], path.stat().st_size)
        self.assertEqual(row[11:], (2, 3))

    def test_failed_and_skipped_have_no_file(self):
        for status, detail in (("failed", "Login failed"), ("skipped", "Skipped by Ritesh.")):
            download_log.record("j", {"label": "MROBO", "status": status, "report": None, "detail": detail,
                                      "started_at": "2026-12-16T09:15:00", "started_by": "Scheduler"},
                                provider="mrobo", operation="stat", business_date=date(2026, 12, 15))
        rows = self._rows()
        self.assertEqual([(r[6], r[7], r[8], r[3], r[4]) for r in rows],
                         [("failed", "Login failed", None, date(2026, 12, 15), date(2026, 12, 15)),
                          ("skipped", "Skipped by Ritesh.", None, date(2026, 12, 15), date(2026, 12, 15))])

    def test_database_problem_never_raises(self):
        saved = os.environ.pop("PGHOST")
        old_ready = download_log._schema_ready
        download_log._schema_ready = False
        try:
            self.assertFalse(download_log.record("j", {"status": "completed"}, provider="x", operation="ocpm"))
        finally:
            os.environ["PGHOST"] = saved
            download_log._schema_ready = old_ready


if __name__ == "__main__":
    unittest.main()
