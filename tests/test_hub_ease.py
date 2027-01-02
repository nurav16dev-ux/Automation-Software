"""Open file / Open folder, the OTP warning check, the Today page and the BOT RUNNING tab mark."""
import os
import tempfile
import time
import unittest
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from fastapi import HTTPException

import hub_api


def _request(host):
    return SimpleNamespace(client=SimpleNamespace(host=host))



# Keep test runs out of this PC's real run list (.runtime/hub-runs.jsonl).
def setUpModule():
    import tempfile as _tempfile
    from pathlib import Path as _Path
    import hub_runs as _hub_runs
    _folder = _Path(_tempfile.mkdtemp())
    _hub_runs.RUNS_FILE = _folder / "hub-runs.jsonl"
    _hub_runs.PROGRESS_DIR = _folder / "provider-progress"

class OpenReportTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.root = Path(self.folder.name)
        self.report = self.root / "API" / "API 23-12-2026.xlsx"
        self.report.parent.mkdir()
        self.report.write_bytes(b"x")
        patcher = mock.patch.object(hub_api, "_allowed_report_roots", lambda: [self.root.resolve()])
        patcher.start()
        self.addCleanup(patcher.stop)
        self.addCleanup(self.folder.cleanup)

    def test_opens_a_report_file_and_its_folder_on_this_pc(self):
        with mock.patch.object(hub_api.sys, "platform", "win32"), \
                mock.patch.object(hub_api.os, "startfile", create=True) as start, \
                mock.patch.object(hub_api.subprocess, "Popen") as popen:
            self.assertEqual(hub_api.open_report_file(_request("127.0.0.1"), str(self.report), "file"), {"opened": True})
            start.assert_called_once_with(str(self.report))
            hub_api.open_report_file(_request("::1"), str(self.report), "folder")
            popen.assert_called_once_with(["explorer", "/select,", str(self.report)])

    def test_refuses_other_computers_and_files_outside_the_report_folders(self):
        with self.assertRaises(HTTPException) as other_pc:
            hub_api.open_report_file(_request("192.168.1.20"), str(self.report), "file")
        self.assertEqual(other_pc.exception.status_code, 403)
        outside = Path(tempfile.gettempdir()) / "not-a-report.txt"
        with self.assertRaises(HTTPException) as outside_root:
            hub_api.open_report_file(_request("127.0.0.1"), str(outside), "file")
        self.assertEqual(outside_root.exception.status_code, 403)
        with self.assertRaises(HTTPException) as sneaky:
            hub_api.open_report_file(_request("127.0.0.1"), str(self.root / "API" / ".." / ".." / "x.txt"), "file")
        self.assertEqual(sneaky.exception.status_code, 403)

    def test_missing_file_says_so(self):
        with self.assertRaises(HTTPException) as missing:
            hub_api.open_report_file(_request("127.0.0.1"), str(self.root / "API" / "gone.xlsx"), "file")
        self.assertEqual(missing.exception.status_code, 404)


class OtpCheckTests(unittest.TestCase):
    def test_warns_only_for_otp_portals_without_a_recent_saved_sign_in(self):
        with tempfile.TemporaryDirectory() as folder:
            store = Path(folder)
            (store / "rpee_Zaman Telecom.json").write_text("{}")
            old = store / "yepe_Main.json"
            old.write_text("{}")
            stale = time.time() - 40 * 86400
            os.utime(old, (stale, stale))
            with mock.patch.object(hub_api, "PORTAL_SESSION_STORE", store):
                result = hub_api.otp_check("rpee,yepe,goyalpay,kohinoor")["portals"]
        self.assertEqual(set(result), {"rpee", "yepe", "goyalpay"})
        self.assertTrue(result["rpee"]["remembered"])
        self.assertFalse(result["yepe"]["remembered"])   # older than 25 days
        self.assertFalse(result["goyalpay"]["remembered"])


class TodayTests(unittest.TestCase):
    def test_lists_todays_runs_with_files_and_running_jobs(self):
        import download_log
        from report_database import connect_db
        with tempfile.TemporaryDirectory() as folder:
            report = Path(folder) / "API 23-12-2026.xlsx"
            report.write_bytes(b"not really excel")
            job = f"today-{time.time_ns()}"
            self.assertTrue(download_log.record(job, {"status": "completed", "report": report, "label": "Kohinoor"},
                                                provider="kohinoor", operation="transactions",
                                                date_from=date(2026, 12, 23), date_to=date(2026, 12, 23)))
            download_log.record(job + "f", {"status": "failed", "label": "A2Z", "detail": "Portal busy"},
                                provider="a2z", operation="transactions", date_from=date(2026, 12, 23))
            hub_api._provider_download_jobs["run-now"] = {"status": "running", "label": "YePe",
                                                          "operation": "transactions", "started_at": "now"}
            try:
                data = hub_api.today_overview()
            finally:
                hub_api._provider_download_jobs.pop("run-now")
                with connect_db() as conn:
                    conn.execute("DELETE FROM app.hub_downloads WHERE job_id IN (%s, %s)", (job, job + "f"))
        mine = {run["provider"]: run for run in data["runs"] if run["provider"] in ("kohinoor", "a2z")}
        self.assertEqual(mine["kohinoor"]["file_name"], "API 23-12-2026.xlsx")
        self.assertTrue(mine["kohinoor"]["file_exists"])
        self.assertEqual(mine["a2z"]["status"], "failed")
        self.assertEqual(mine["a2z"]["detail"], "Portal busy")
        self.assertEqual(data["running"][0]["label"], "YePe")


class ProcessingHistoryTests(unittest.TestCase):
    def test_history_lists_saved_downloads_after_a_restart(self):
        import json
        import download_log
        from report_database import connect_db
        job = f"history-{time.time_ns()}"
        download_log.record(job, {"status": "completed", "label": "RDP Recharge"},
                            provider="rdp", operation="transactions", date_from=date(2026, 12, 30))
        try:
            data = json.loads(hub_api.processing_history(days=30).body)
        finally:
            with connect_db() as conn:
                conn.execute("DELETE FROM app.hub_downloads WHERE job_id = %s", (job,))
        self.assertIn("RDP Recharge", [run["label"] for run in data["runs"]])


class RunningMarkTests(unittest.TestCase):
    def test_bot_tab_title_reads_bot_running_and_survives_navigation_until_unmarked(self):
        import sys
        sys.path.insert(0, str(Path(hub_api.__file__).parent / "Playwright" / "DailyReport"))
        import chrome_window
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("Playwright is not installed")
        if not Path("/usr/bin/google-chrome").exists():
            self.skipTest("No Chrome for the browser test")
        with sync_playwright() as p:
            browser = p.chromium.launch(executable_path="/usr/bin/google-chrome", headless=True)
            page = browser.new_context().new_page()
            page.set_content("<title>Portal</title><p>hi</p>")
            chrome_window.mark_running(page)
            self.assertEqual(page.title(), chrome_window.RUNNING_MARK + "Portal")
            page.evaluate("document.title = 'Dashboard'")  # the site changes its own title
            page.wait_for_timeout(100)
            self.assertEqual(page.title(), chrome_window.RUNNING_MARK + "Dashboard")
            page.goto("data:text/html,<title>Report</title>")
            self.assertEqual(page.title(), chrome_window.RUNNING_MARK + "Report")
            chrome_window.unmark_running(page)
            self.assertEqual(page.title(), "Report")
            browser.close()


if __name__ == "__main__":
    unittest.main()
