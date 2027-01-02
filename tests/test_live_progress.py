import csv
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

import hub_api



# Keep test runs out of this PC's real run list (.runtime/hub-runs.jsonl).
def setUpModule():
    import tempfile as _tempfile
    from pathlib import Path as _Path
    import hub_runs as _hub_runs
    _folder = _Path(_tempfile.mkdtemp())
    _hub_runs.RUNS_FILE = _folder / "hub-runs.jsonl"
    _hub_runs.PROGRESS_DIR = _folder / "provider-progress"

class LiveProgressTests(unittest.TestCase):
    def test_output_reaches_the_log_while_it_runs_and_step_is_the_last_plain_line(self):
        with tempfile.TemporaryDirectory() as folder:
            log = Path(folder) / "job.log"
            code = ("print('====='); print('Browser location set for X.'); "
                    "print('Date Range set to 23-12-2026; clicking Search.'); print('Call log:'); print('  - waiting')")
            result = hub_api._run_script("t1", [sys.executable, "-c", code], 60, live_log=log,
                                         text=True, encoding="utf-8", errors="replace")
            self.assertEqual(result.returncode, 0)
            self.assertIn("clicking Search", result.stdout)
            self.assertEqual(hub_api._current_step(log), "Date Range set to 23-12-2026; clicking Search.")

    def test_bulk_job_with_deferred_save_completes_without_its_own_file(self):
        with tempfile.TemporaryDirectory() as folder:
            progress = Path(folder) / "p.csv"

            def fake_run(job_id, args, timeout, **kwargs):
                self.assertEqual(kwargs["env"]["RUPEEBIZ_DEFER_MASTER"], "1")
                with progress.open("w", newline="", encoding="utf-8-sig") as file:
                    writer = csv.writer(file)
                    writer.writerow(["account", "status", "rows"])
                    writer.writerow(["8655681213", "SUCCESS", "3716"])
                return subprocess.CompletedProcess(args, 0, "done", "")

            job = dict(hub_api.PROVIDER_TRANSACTION_JOBS["kohinoor"])
            hub_api._provider_stat_lock.acquire()
            hub_api._provider_download_jobs["d"] = {}
            with mock.patch.object(hub_api, "_run_script", fake_run):
                hub_api._run_provider_download_job("d", job, "transactions", None, date(2026, 12, 23),
                                                   date(2026, 12, 23), progress, "", "", True)
            finished = hub_api._provider_download_jobs.pop("d")
            self.assertEqual(finished["status"], "completed")
            self.assertTrue(finished["deferred"])

    def test_robo_logs_name_the_id_being_worked_on(self):
        with tempfile.TemporaryDirectory() as folder:
            log = Path(folder) / "job.log"
            log.write_text("ACCOUNT PROGRESS: 2/12\nPROCESSING: Mr Sahil\nOpening Reports > Statistics...\n"
                           "ACCOUNT PROGRESS: 3/12\nPROCESSING: Kalyani 2\nUsername and password entered.\n",
                           encoding="utf-8")
            self.assertEqual(hub_api._current_account(log), "ID 3 of 12 · Kalyani 2")
            self.assertEqual(hub_api._current_step(log), "Username and password entered.")
            log.write_text("ACCOUNT 4/9: Mr Sahil\nSelected date range: 2026-12-19 through 2026-12-19\n", encoding="utf-8")
            self.assertEqual(hub_api._current_account(log), "ID 4 of 9 · Mr Sahil")
            log.write_text("PROCESSING: Mr Sahil\n", encoding="utf-8")
            self.assertEqual(hub_api._current_account(log), "Mr Sahil")
            self.assertEqual(hub_api._current_account(Path(folder) / "none.log"), "")


if __name__ == "__main__":
    unittest.main()
