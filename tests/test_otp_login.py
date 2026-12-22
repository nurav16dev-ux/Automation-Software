import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport" / "APIs"))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport"))
import api_transactions as at  # noqa: E402
import retry_failed  # noqa: E402


class FakePage:
    url = "https://example.in/login"


class OtpLoginTests(unittest.TestCase):
    def setUp(self):
        self.alerts = []
        self._saved = (at.report_alert, at.save_debug, at._open_gmail_watcher, at._otp_box)
        at.report_alert = lambda title, message, level="error": self.alerts.append((title, message, level))
        at.save_debug = lambda *a, **k: None
        at._otp_box = lambda page: object()  # the portal shows an OTP box

    def tearDown(self):
        at.report_alert, at.save_debug, at._open_gmail_watcher, at._otp_box = self._saved

    def test_no_gmail_code_gives_login_error_due_to_otp_alert(self):
        class NoCode:
            problem = "no new email with a code within 90 seconds"
            def wait_for_code(self, seconds):
                return ""
            def close(self):
                pass
        at._open_gmail_watcher = lambda page, account, query, recent_minutes=None: (NoCode(), "")
        with self.assertRaises(at.OtpLoginError) as caught:
            at._otp_via_gmail_once(FakePage(), {"name": "Account_01", "api_name": "Roam Test"})
        self.assertIn("Login error due to OTP", str(caught.exception))
        self.assertEqual(self.alerts[0][0], "Roam Test · Login error due to OTP")
        self.assertEqual(self.alerts[0][2], "error")

    def test_gmail_unreadable_also_gives_the_alert(self):
        at._open_gmail_watcher = lambda page, account, query, recent_minutes=None: (None, "Gmail is not signed in")
        with self.assertRaises(at.OtpLoginError):
            at._otp_via_gmail_once(FakePage(), {"name": "Account_01"})
        self.assertIn("Gmail is not signed in", self.alerts[0][1])

    def test_otp_error_is_not_retried(self):
        result = {"status": "FAILED", "error": "Login error due to OTP: no OTP email was found in Gmail"}
        self.assertFalse(retry_failed.should_retry(result))


class FirstPassAlertTests(unittest.TestCase):
    def test_timeout_on_first_pass_gives_no_alert_but_retry_failure_does(self):
        failed = {"status": "FAILED", "error": "Locator.click: Timeout 30000ms exceeded."}
        self.assertTrue(retry_failed.should_retry(failed))  # first pass: retried, so no alert yet
        self.assertFalse(retry_failed.should_retry({"status": "FAILED", "error": "Login error due to OTP: x"}))


if __name__ == "__main__":
    unittest.main()
