import unittest

import hub_scheduler


class ScheduleRules(unittest.TestCase):
    def test_validate_orders_days(self):
        self.assertEqual(hub_scheduler.validate("mrobo:stat", "09:30", ["sun", "mon"], "yesterday"), "mon,sun")

    def test_validate_rejects_bad_input(self):
        for args in (("nope", "09:30", ["mon"], "today"), ("mrobo:stat", "9:30", ["mon"], "today"),
                     ("mrobo:stat", "24:00", ["mon"], "today"), ("mrobo:stat", "09:30", [], "today"),
                     ("mrobo:stat", "09:30", ["mon"], "tomorrow")):
            with self.assertRaises(ValueError):
                hub_scheduler.validate(*args)

    def test_steps(self):
        from datetime import date, timedelta
        y, t = date.today() - timedelta(days=1), date.today()
        s = hub_scheduler.Scheduler(None, None, lambda: ["kohinoor", "a2z"], None)
        self.assertEqual(s._steps("mrobo:export"), [("mrobo", "export", "", y)])
        self.assertEqual(s._steps("apis:a2z", "today"), [("a2z", "transactions", "", t)])
        self.assertEqual(s._steps("apis:rex:02"), [("rex", "transactions", "02", y)])
        self.assertEqual(s._steps("apis:all"), [("kohinoor", "transactions", "", y), ("a2z", "transactions", "", y)])
        flow = [{"operation": "export", "date_rule": "today"}, {"operation": "update"}, {"operation": "stat"}]
        self.assertEqual(s._steps("flow:mrobo", "yesterday", flow),
                         [("mrobo", "update", "", y), ("mrobo", "stat", "", y), ("mrobo", "export", "", t)])

    def test_flow_needs_a_step(self):
        with self.assertRaises(ValueError):
            hub_scheduler.clean_flow_steps([{"operation": "nope"}])

    def test_validate_one_api_id(self):
        hub_scheduler.validate("apis:rex:02", "08:00", ["mon"], "today")
        with self.assertRaises(ValueError):
            hub_scheduler.validate("apis:rex:2", "08:00", ["mon"], "today")

    def test_busy_then_runs(self):
        calls = []

        def run_step(provider, operation, day, account=""):
            calls.append(provider)
            if len(calls) == 1:
                raise hub_scheduler.Scheduler.BusyError()
            return "job1"

        old = hub_scheduler.BUSY_WAIT_SECONDS
        hub_scheduler.BUSY_WAIT_SECONDS = 0
        try:
            s = hub_scheduler.Scheduler(run_step, lambda job: ("completed", ""), list, None)
            name, ok, _ = s._run_one("mrobo", "stat", None)
        finally:
            hub_scheduler.BUSY_WAIT_SECONDS = old
        self.assertTrue(ok)
        self.assertEqual(len(calls), 2)


class StopScript(unittest.TestCase):
    def test_stop_kills_the_script(self):
        import sys, threading, time
        import hub_api
        result = {}
        worker = threading.Thread(target=lambda: result.update(r=hub_api._run_script(
            "job-x", [sys.executable, "-c", "import time; time.sleep(30)"], 60, text=True)))
        worker.start()
        for _ in range(50):
            if "job-x" in hub_api._running_scripts:
                break
            time.sleep(0.1)
        started = time.time()
        self.assertTrue(hub_api.stop_script("job-x", "tester"))
        worker.join(10)
        self.assertLess(time.time() - started, 5)
        self.assertNotEqual(result["r"].returncode, 0)
        self.assertEqual(hub_api._stopped_jobs.pop("job-x"), "tester")


if __name__ == "__main__":
    unittest.main()
