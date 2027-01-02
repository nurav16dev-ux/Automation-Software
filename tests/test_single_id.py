import importlib
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "Playwright" / "DailyReport"))
import single_id  # noqa: E402


def make_book(path, data_rows, summary_rows, headers=("ID Name", "Recharge", "Amount")):
    book = Workbook()
    sheet = book.active
    sheet.title = "Statistics"
    sheet.append(list(headers))
    for row in data_rows:
        sheet.append(list(row))
    sheet.auto_filter.ref = sheet.dimensions
    summary = book.create_sheet("Summary")
    summary.append(["Account", "ID Name", "Status"])
    for row in summary_rows:
        summary.append(list(row))
    book.save(path)


def load_single(env):
    with mock.patch.dict(os.environ, env, clear=False):
        return importlib.reload(single_id)



# Keep test runs out of this PC's real run list (.runtime/hub-runs.jsonl).
def setUpModule():
    import tempfile as _tempfile
    from pathlib import Path as _Path
    import hub_runs as _hub_runs
    _folder = _Path(_tempfile.mkdtemp())
    _hub_runs.RUNS_FILE = _folder / "hub-runs.jsonl"
    _hub_runs.PROGRESS_DIR = _folder / "provider-progress"

class MergeTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.dir = Path(self.folder.name)
        self.central = self.dir / "MROBO Statistics 10-12-2026.xlsx"
        make_book(self.central,
                  [("alpha", "Airtel", 10), ("beta", "Airtel", 20), ("beta", "Jio", 21), ("gamma", "Vi", 30)],
                  [("Account_01", "alpha", "SUCCESS"), ("Account_02", "beta", "FAILED"), ("Account_03", "gamma", "SUCCESS")])

    def tearDown(self):
        self.folder.cleanup()
        for name in ("RUPEEBIZ_ONLY_ACCOUNT", "RUPEEBIZ_SINGLE_MODE"):
            os.environ.pop(name, None)
        importlib.reload(single_id)

    def test_only_that_ids_rows_are_replaced(self):
        single = self.dir / "single.xlsx"
        make_book(single, [("beta", "Airtel", 99, "x"), ("beta", "Vi", 98, "y"), ("beta", "Jio", 97, "z")],
                  [("Account_02", "beta", "SUCCESS")], headers=("ID Name", "Recharge", "Amount", "New Col"))
        single_id.merge_workbooks(self.central, single, "beta", self.central)
        book = load_workbook(self.central)
        rows = [list(r) for r in book["Statistics"].iter_rows(values_only=True)]
        self.assertEqual(rows[0], ["ID Name", "Recharge", "Amount", "New Col"])
        self.assertEqual(rows[1], ["alpha", "Airtel", 10, None])
        self.assertEqual([r[0] for r in rows[1:]], ["alpha", "beta", "beta", "beta", "gamma"])
        self.assertEqual(rows[2], ["beta", "Airtel", 99, "x"])
        self.assertEqual(rows[5], ["gamma", "Vi", 30, None])
        self.assertEqual(book["Statistics"].auto_filter.ref, "A1:D6")
        summary = [list(r) for r in book["Summary"].iter_rows(values_only=True)]
        self.assertEqual(summary[2], ["Account_02", "beta", "SUCCESS"])
        self.assertEqual(len(summary), 4)

    def test_new_id_is_added_at_the_end(self):
        single = self.dir / "single.xlsx"
        make_book(single, [("delta", "Airtel", 5)], [("Account_04", "delta", "SUCCESS")])
        single_id.merge_workbooks(self.central, single, "delta", self.central)
        rows = [r[0] for r in load_workbook(self.central)["Statistics"].iter_rows(values_only=True)]
        self.assertEqual(rows, ["ID Name", "alpha", "beta", "beta", "gamma", "delta"])

    def test_finish_merges_and_removes_the_temporary_file(self):
        module = load_single({"RUPEEBIZ_ONLY_ACCOUNT": "02", "RUPEEBIZ_SINGLE_MODE": "merge"})
        module.pick([{"name": "Account_01", "username": "alpha"}, {"name": "Account_02", "username": "beta"}])
        built = module.output_path(self.central)
        self.assertEqual(built.name, ".single MROBO Statistics 10-12-2026.xlsx")
        make_book(built, [("beta", "Vi", 1)], [("Account_02", "beta", "SUCCESS")])
        result = module.finish(built, self.central, [{"status": "SUCCESS"}])
        self.assertEqual(result, self.central)
        self.assertFalse(built.exists())
        names = [r[0] for r in load_workbook(self.central)["Statistics"].iter_rows(values_only=True)]
        self.assertEqual(names, ["ID Name", "alpha", "beta", "gamma"])

    def test_a_failed_id_never_wipes_its_old_rows(self):
        module = load_single({"RUPEEBIZ_ONLY_ACCOUNT": "02", "RUPEEBIZ_SINGLE_MODE": "merge"})
        module.pick([{"name": "Account_02", "username": "beta"}])
        built = module.output_path(self.central)
        make_book(built, [], [("Account_02", "beta", "FAILED")])
        self.assertIsNone(module.finish(built, self.central, [{"status": "FAILED", "error": "Timeout"}]))
        names = [r[0] for r in load_workbook(self.central)["Statistics"].iter_rows(values_only=True)]
        self.assertEqual(names.count("beta"), 2)
        self.assertFalse(built.exists())

    def test_separate_mode_names_the_file_after_the_id(self):
        module = load_single({"RUPEEBIZ_ONLY_ACCOUNT": "02", "RUPEEBIZ_SINGLE_MODE": "separate"})
        module.pick([{"name": "Account_02", "username": "beta/1"}])
        self.assertEqual(module.output_path(self.central).name, "beta_1 MROBO Statistics 10-12-2026.xlsx")
        self.assertEqual(module.finish(self.central, self.central, []), self.central)

    def test_unknown_id_is_a_clear_error(self):
        module = load_single({"RUPEEBIZ_ONLY_ACCOUNT": "09"})
        with self.assertRaisesRegex(RuntimeError, "Account_09 is not configured"):
            module.pick([{"name": "Account_01", "username": "alpha"}])

    def test_without_the_hub_setting_everything_runs_as_before(self):
        module = load_single({})
        accounts = [{"name": "Account_01"}, {"name": "Account_02"}]
        self.assertIs(module.pick(accounts), accounts)
        self.assertEqual(module.output_path(self.central), self.central)


class HubSingleIdTests(unittest.TestCase):
    def test_id_list_has_names_and_slots_only(self):
        import hub_api
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".env"
            env.write_text("MROBOTICS_01_USERNAME=alpha\nMROBOTICS_01_PASSWORD=pw1\n"
                           "MROBOTICS_02_USERNAME=half\nMROBOTICS_03_USERNAME=gamma\nMROBOTICS_03_PASSWORD=pw3\n"
                           "ACCOUNT_01_USERNAME=rr\nACCOUNT_01_PASSWORD=pw\n", encoding="utf-8")
            with mock.patch.object(hub_api, "PROVIDER_ENV_FILE", env):
                body = json.loads(hub_api.list_provider_ids("mrobo").body)
        self.assertEqual(body, {"ids": [{"account": "01", "name": "alpha"}, {"account": "03", "name": "gamma"}]})
        self.assertNotIn("pw", json.dumps(body))

    def test_script_gets_the_id_and_mode(self):
        import hub_api
        seen = {}

        def fake_run(job_id, args, timeout, **kwargs):
            seen.update(kwargs["env"])
            raise RuntimeError("stop here")

        job = {"label": "MROBO", "script": Path("x.py")}
        lock = hub_api._provider_stat_lock
        lock.acquire()
        hub_api._provider_download_jobs["t"] = {}
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(hub_api, "_run_script", fake_run):
            hub_api._run_provider_download_job("t", job, "stat", __import__("datetime").date(2026, 12, 10),
                                               None, None, Path(folder) / "p.csv", "02", "separate")
        self.assertEqual(seen["RUPEEBIZ_ONLY_ACCOUNT"], "02")
        self.assertEqual(seen["RUPEEBIZ_SINGLE_MODE"], "separate")
        self.assertNotIn("RUPEEBIZ_API_ACCOUNT", seen)
        self.assertEqual(hub_api._provider_download_jobs.pop("t")["status"], "failed")


if __name__ == "__main__":
    unittest.main()
