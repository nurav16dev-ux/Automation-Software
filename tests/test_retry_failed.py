import sys
import unittest
import unittest.mock
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Playwright" / "DailyReport"))

from retry_failed import retry_failed_once, should_retry  # noqa: E402


class ShouldRetryTests(unittest.TestCase):
    def test_timeouts_and_playwright_errors_are_retried(self):
        for error in ("Timeout 20000ms exceeded.", "Target page, context or browser has been closed",
                      "Locator.click: element is not visible", "Download did not finish"):
            self.assertTrue(should_retry({"status": "FAILED", "error": error}), error)

    def test_login_and_config_problems_are_not_retried(self):
        for error in ("Invalid user-name or password​", "Incorrect PIN",
                      "MROBOTICS_03 password is missing in .env", "Account is blocked"):
            self.assertFalse(should_retry({"status": "FAILED", "error": error}), error)
        self.assertFalse(should_retry({"status": "CONFIG ERROR", "error": "x"}))
        self.assertFalse(should_retry({"status": "NOT SAVED - EXCEL OPEN", "error": "open"}))
        self.assertFalse(should_retry({"status": "SUCCESS", "error": ""}))

    def test_partial_update_is_retried(self):
        self.assertTrue(should_retry({"status": "PARTIAL", "error": "Vodafone click timed out"}))


class RetryOnceTests(unittest.TestCase):
    def test_each_failed_id_runs_exactly_once_more(self):
        calls = []

        def run(account):
            calls.append(account["name"])
            if account["name"] == "B":
                return {"account": "B", "status": "SUCCESS", "error": ""}
            raise RuntimeError("Timeout again")

        accounts = [{"name": n} for n in "ABCD"]
        results = [{"account": "A", "status": "SUCCESS", "error": ""},
                   {"account": "B", "status": "FAILED", "error": "Timeout 30000ms exceeded"},
                   {"account": "C", "status": "FAILED", "error": "Invalid password"},
                   {"account": "D", "status": "FAILED", "error": "Target closed"}]
        saved = []
        import retry_failed as _retry
        with unittest.mock.patch.object(_retry.time, "sleep") as pause:
            retry_failed_once(accounts, results, run, ["SUCCESS"], lambda r: saved.append([x["status"] for x in r]))
        # D timed out again (portal busy): after a 60 s pause it gets one last try. C (wrong password) never.
        self.assertEqual(calls, ["B", "D", "D"])
        pause.assert_called_once_with(60)
        self.assertEqual([r["status"] for r in results], ["SUCCESS", "SUCCESS", "FAILED", "FAILED"])
        self.assertEqual(results[3]["error"], "Timeout again")
        self.assertIn(["SUCCESS", "RETRYING", "FAILED", "FAILED"], saved)

    def test_login_failure_never_gets_the_busy_retry(self):
        calls = []

        def run(account):
            calls.append(account["name"])
            raise RuntimeError("Login failed: timeout waiting for dashboard")

        results = [{"account": "A", "status": "FAILED", "error": "Timeout 30000ms exceeded"}]
        import retry_failed as _retry
        with unittest.mock.patch.object(_retry.time, "sleep") as pause:
            retry_failed_once([{"name": "A"}], results, run, ["SUCCESS"], lambda r: None, no_login_retry=True)
        self.assertEqual(calls, ["A"])  # signed in at most twice in one run
        pause.assert_not_called()

    def test_nothing_to_retry_runs_nothing(self):
        results = [{"status": "SUCCESS"}]
        retry_failed_once([{"name": "A"}], results, lambda a: self.fail("ran"), ["SUCCESS"], lambda r: None)
        self.assertEqual(results, [{"status": "SUCCESS"}])


if __name__ == "__main__":
    unittest.main()


class LoginRetriedOnlyOnceTests(unittest.TestCase):
    def test_login_and_later_failures_get_exactly_one_retry(self):
        errors = ["Website displayed a login error.", "Login page remained open.",
                  "Timeout 30000ms exceeded waiting for Reports menu"]
        accounts = [{"name": f"Account_{i}"} for i in range(len(errors))]
        results = [{"status": "FAILED", "error": e} for e in errors]
        ran = []
        retry_failed_once(accounts, results,
                          lambda a: ran.append(a["name"]) or {"status": "FAILED", "error": "Website displayed a login error."},
                          ["SUCCESS"], lambda r: None, no_login_retry=True)
        self.assertEqual(ran, ["Account_0", "Account_1", "Account_2"])  # one retry each, no second round

    def test_wrong_password_is_still_not_retried(self):
        self.assertFalse(should_retry({"status": "FAILED", "error": "Invalid user-name or password"}))


class RetryPassFlagTests(unittest.TestCase):
    def test_in_retry_is_true_only_during_the_retry_pass(self):
        import retry_failed
        seen = []
        accounts = [{"name": "Account_01"}]
        results = [{"status": "FAILED", "error": "Timeout waiting for Purchase Report"}]
        retry_failed.retry_failed_once(accounts, results,
                                       lambda a: seen.append(retry_failed.IN_RETRY) or {"status": "CLICKED"},
                                       ["CLICKED"], lambda r: None, no_login_retry=True)
        self.assertEqual(seen, [True])
        self.assertFalse(retry_failed.IN_RETRY)
        self.assertEqual(results[0]["status"], "CLICKED")
