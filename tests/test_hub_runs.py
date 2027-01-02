import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest import mock

import hub_runs


LOG = """Environment file loaded
=================================================================
REALROBO PURCHASE UPDATE
=================================================================
Total accounts: 2
"""


class HubRunsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.patches = [mock.patch.object(hub_runs, "RUNS_FILE", self.tmp / "hub-runs.jsonl"),
                        mock.patch.object(hub_runs, "PROGRESS_DIR", self.tmp / "progress")]
        for p in self.patches:
            p.start()
        (self.tmp / "progress").mkdir()
        self.since = datetime.now().astimezone() - timedelta(hours=1)

    def tearDown(self):
        for p in self.patches:
            p.stop()

    def test_saved_run_is_listed_once(self):
        now = datetime.now().astimezone().isoformat()
        hub_runs.save({"job_id": "a1", "label": "Kohinoor", "operation": "transactions", "status": "completed",
                       "finished_at": now})
        rows = hub_runs.merge([], self.since)
        self.assertEqual([r["job_id"] for r in rows], ["a1"])
        rows = hub_runs.merge([{"job_id": "a1", "finished_at": now, "status": "completed"}], self.since)
        self.assertEqual(len(rows), 1)  # the database already has it

    def test_progress_only_run_is_rebuilt_from_log(self):
        (self.tmp / "progress" / "job9.log").write_text(LOG, encoding="utf-8")
        (self.tmp / "progress" / "job9.csv").write_text(
            "account,status,rows,filename,error,details,started_at,finished_at\n"
            "THISPL,CLICKED,,,,,2027-01-01T15:35:52,2027-01-01T15:36:22\n"
            "Ozone,FAILED,,,Timeout 30000ms exceeded,,2027-01-01T15:36:22,2027-01-01T15:36:49\n", encoding="utf-8-sig")
        rows = hub_runs.merge([], self.since)
        self.assertEqual(len(rows), 1)
        row = rows[0]
        self.assertEqual((row["provider"], row["label"], row["operation"]), ("realrobo", "RealROBO", "update"))
        self.assertEqual(row["status"], "failed")
        self.assertIn("1 of 2 IDs done", row["detail"])

    def test_transaction_heading(self):
        text = "=====\nNEXORA DIGITEL TRANSACTION DOWNLOAD\n=====\nRequested: 30 Dec 2026 to 30 Dec 2026\n"
        (self.tmp / "progress" / "n1.log").write_text(text, encoding="utf-8")
        row = hub_runs.merge([], self.since)[0]
        self.assertEqual((row["label"], row["operation"], row["date_from"]), ("Nexora Digitel", "transactions", "2026-12-30"))


class EndpointsWithoutDatabaseTest(unittest.TestCase):
    def test_today_and_history_still_answer(self):
        import hub_api
        now = datetime.now().astimezone().isoformat()
        with mock.patch.object(hub_api.download_log, "ensure_schema", side_effect=RuntimeError("connection refused")), \
                mock.patch.object(hub_api.hub_runs, "_saved", return_value=[
                    {"job_id": "x", "label": "RealROBO", "operation": "purchase", "status": "completed", "finished_at": now}]), \
                mock.patch.object(hub_api.hub_runs, "_rebuilt", return_value=[]):
            import json
            today = hub_api.today_overview()
            history = json.loads(hub_api.processing_history(30).body)
        self.assertEqual(len(today["runs"]), 1)
        self.assertIn("database could not be reached", today["warning"])
        self.assertEqual(len(history["runs"]), 1)


if __name__ == "__main__":
    unittest.main()


class StopAndEstimateTest(unittest.TestCase):
    def setUp(self):
        p = mock.patch.object(hub_runs, "RUNS_FILE", Path(tempfile.mkdtemp()) / "runs.jsonl"); p.start(); self.addCleanup(p.stop)

    def test_stop_ends_running_script(self):
        import hub_api
        hub_api._provider_download_jobs["stop-me"] = {"status": "running"}
        try:
            with mock.patch.object(hub_api, "stop_script", return_value=True) as stop:
                result = hub_api.provider_download_stop("stop-me", mock.Mock(state=mock.Mock(hub_session={"display_name": "Ritesh"})))
            stop.assert_called_once_with("stop-me", "stop:Ritesh")
            self.assertTrue(result["stopped"])
        finally:
            hub_api._provider_download_jobs.pop("stop-me")

    def test_expected_time_from_past_runs(self):
        import hub_api
        start = datetime.now().astimezone() - timedelta(hours=2)
        runs = [{"job_id": f"j{i}", "provider": "mrobo", "operation": "stat", "status": "completed", "account": None,
                 "started_at": start.isoformat(), "finished_at": (start + timedelta(seconds=secs)).isoformat()}
                for i, secs in enumerate((100, 120, 300))]
        with mock.patch.object(hub_api.hub_runs, "merge", return_value=runs):
            seconds, ids = hub_api._expected_run("mrobo", "stat")
        self.assertEqual(seconds, 120)  # the middle one, so one slow day does not skew it


class PurchaseUpdateStopTest(unittest.TestCase):
    def test_stop_purchase_update(self):
        import hub_api
        hub_api._purchase_update_jobs["pu"] = {"status": "running"}
        try:
            with mock.patch.object(hub_api, "stop_script", return_value=True) as stop:
                result = hub_api.purchase_update_stop("pu", mock.Mock(state=mock.Mock(hub_session={"username": "ritesh"})))
            stop.assert_called_once_with("pu", "stop:ritesh")
            self.assertTrue(result["stopped"])
        finally:
            hub_api._purchase_update_jobs.pop("pu")
