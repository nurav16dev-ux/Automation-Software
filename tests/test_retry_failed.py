import sys
import unittest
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
        retry_failed_once(accounts, results, run, ["SUCCESS"], lambda r: saved.append([x["status"] for x in r]))
        self.assertEqual(calls, ["B", "D"])
        self.assertEqual([r["status"] for r in results], ["SUCCESS", "SUCCESS", "FAILED", "FAILED"])
        self.assertEqual(results[3]["error"], "Timeout again")
        self.assertIn(["SUCCESS", "RETRYING", "FAILED", "FAILED"], saved)

    def test_nothing_to_retry_runs_nothing(self):
        results = [{"status": "SUCCESS"}]
        retry_failed_once([{"name": "A"}], results, lambda a: self.fail("ran"), ["SUCCESS"], lambda r: None)
        self.assertEqual(results, [{"status": "SUCCESS"}])


if __name__ == "__main__":
    unittest.main()
