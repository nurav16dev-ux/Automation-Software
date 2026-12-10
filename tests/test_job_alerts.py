import os
import sys
import tempfile
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "Playwright" / "DailyReport"))
import provider_progress  # noqa: E402
import hub_api  # noqa: E402


class JobAlertTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.progress = Path(self.folder.name) / "job.json"
        os.environ["RUPEEBIZ_ALERT_FILE"] = str(hub_api._alert_file(self.progress))

    def tearDown(self):
        os.environ.pop("RUPEEBIZ_ALERT_FILE", None)
        self.folder.cleanup()

    def test_each_error_is_its_own_alert(self):
        provider_progress.report_alert("Rech II · not downloaded", "invalid ip\nand location")
        provider_progress.report_alert("Rech III · not downloaded", "invalid ip and location")
        provider_progress.report_alert("Rech I · OTP", "No OTP found in Gmail", level="warning")
        alerts = hub_api._read_alerts(self.progress)
        self.assertEqual([a["title"] for a in alerts],
                         ["Rech II · not downloaded", "Rech III · not downloaded", "Rech I · OTP"])
        self.assertEqual(alerts[0]["message"], "invalid ip and location")
        self.assertEqual(alerts[2]["level"], "warning")

    def test_short_failure_uses_first_error_not_console_dump(self):
        provider_progress.report_alert("Rech II · not downloaded", "invalid ip and location")
        provider_progress.report_alert("Rech III · not downloaded", "invalid ip and location")
        result = types.SimpleNamespace(stdout="Traceback ...\n" * 50, stderr="")
        line = hub_api._short_failure("Recharge Exchange", "transactions", result, self.progress)
        self.assertEqual(line, "Rech II · not downloaded: invalid ip and location (+1 more)")

    def test_short_failure_without_alerts(self):
        result = types.SimpleNamespace(stdout="x\nReason: Login failed\n", stderr="")
        self.assertEqual(hub_api._short_failure("A2Z", "transactions", result, self.progress),
                         "A2Z: Login failed")
        self.assertEqual(hub_api._read_alerts(self.progress), [])

    def test_no_alert_file_means_no_alert(self):
        os.environ.pop("RUPEEBIZ_ALERT_FILE")
        provider_progress.report_alert("X", "Y")
        self.assertFalse(hub_api._alert_file(self.progress).exists())


if __name__ == "__main__":
    unittest.main()


class KeyErrorTests(unittest.TestCase):
    def test_portal_login_message_with_zero_width_space(self):
        self.assertEqual(provider_progress.key_error("Login failed: Invalid user-name or​ password"),
                         "Login refused: wrong username or password. Check this ID in Provider Credentials.")

    def test_known_problems(self):
        k = provider_progress.key_error
        self.assertIn("invalid IP / location", k("Portal says: invalid ip and location"))
        self.assertIn("took too long", k("Timeout 30000ms exceeded.\nCall log:\n  - waiting for locator"))
        self.assertIn("could not be reached", k("page.goto: net::ERR_NAME_NOT_RESOLVED at https://x"))
        self.assertIn("could not print", k("UnicodeEncodeError: 'charmap' codec can't encode character '\\u200b'"))

    def test_unknown_error_keeps_first_line_only(self):
        self.assertEqual(provider_progress.key_error("RuntimeError: Report menu missing\nTraceback (most recent call last): ..."),
                         "Report menu missing")

    def test_progress_rows_keep_only_the_key_error(self):
        import csv
        path = Path(tempfile.mkdtemp()) / "p.csv"
        os.environ["RUPEEBIZ_PROGRESS_FILE"] = str(path)
        try:
            provider_progress.save_provider_progress([{"account": "A", "status": "FAILED",
                                                       "error": "Invalid user-name or password\nCall log: ..."}])
            with path.open(encoding="utf-8-sig") as f:
                row = next(csv.DictReader(f))
        finally:
            os.environ.pop("RUPEEBIZ_PROGRESS_FILE")
        self.assertTrue(row["error"].startswith("Login refused"))
