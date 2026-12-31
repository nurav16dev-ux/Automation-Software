import importlib.util
import os
import sys
import tempfile
import time
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import hub_api
from dotenv import dotenv_values

from provider_credentials import read_provider_credentials, save_provider_credentials

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "Playwright" / "DailyReport" / "APIs" / "api_transactions.py"
sys.path.insert(0, str(SCRIPT.parent))
sys.path.insert(0, str(SCRIPT.parent.parent))
spec = importlib.util.spec_from_file_location("api_transactions", SCRIPT)
kohinoor = importlib.util.module_from_spec(spec)
spec.loader.exec_module(kohinoor)
kohinoor.use_portal("kohinoor")

HEADERS = ["S#", "timestamp", "reqid", "ProviderName", "mn", "amt", "yourcost",
           "balance", "status", "Op. Txn", "apirefid"]


def portal_file(folder, rows, title_rows=0):
    book = Workbook()
    sheet = book.active
    for _ in range(title_rows):
        sheet.append(["Transaction History Details"])
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    path = Path(folder) / "Transaction_History_Details.xlsx"
    book.save(path)
    return path


class KohinoorWorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_ids_stay_exact_text_and_amounts_become_numbers(self):
        raw = portal_file(self.folder, [
            [1, "07-12-2026 10:57:04", None, None, None, None, "₹ 21.40", "₹ 265.20", "ADDREFUND", None, "2644983595644934314"],
            [2, "07-12-2026 10:56:58", "9975962477377526247", "Airtel Mumbai", "0870523928", "₹ 22.00", "₹ -21.40", "₹ 243.81", "REFUND", None, "5346835367181975421"],
            [3, "07-12-2026 10:53:00", "7489787174481481283", "Airtel Mumbai", 7738821656, "₹ 22.00", "₹-21.40", "₹ 265.20", "SUCCESS", "1622996545", "6983817662982479337"],
        ], title_rows=1)
        output, rows, data_from, data_to = kohinoor.build_workbook(
            raw, "ACCOUNT-ID", date(2026, 12, 7), date(2026, 12, 7), self.folder)
        self.assertEqual(rows, 3)
        self.assertEqual(output.name, "Kohinoor 07-12-2026.xlsx")
        sheet = load_workbook(output).active
        header = [c.value for c in sheet[1]]
        self.assertEqual(header[0], "ID Name")
        self.assertEqual(header[1:], HEADERS)
        r2 = {h: c.value for h, c in zip(header, sheet[3])}
        self.assertEqual(r2["ID Name"], "ACCOUNT-ID")
        self.assertAlmostEqual(r2["reqid"], 9975962477377526247, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)
        self.assertAlmostEqual(r2["apirefid"], 5346835367181975421, delta=1e4)
        self.assertEqual(r2["mn"], "0870523928")
        self.assertEqual(r2["amt"], 22)
        self.assertAlmostEqual(r2["yourcost"], -21.4)
        self.assertEqual(r2["timestamp"], datetime(2026, 12, 7, 10, 56, 58))
        r3 = {h: c.value for h, c in zip(header, sheet[4])}
        self.assertEqual(r3["mn"], 7738821656)
        self.assertEqual(r3["Op. Txn"], 1622996545)
        self.assertEqual(r3["S#"], 3)
        self.assertAlmostEqual(r3["reqid"], 7489787174481481283, delta=1e4)
        self.assertAlmostEqual(r3["yourcost"], -21.4)

    def test_filename_uses_requested_dates_and_run_info_keeps_data_dates(self):
        raw = portal_file(self.folder, [
            [1, "05-12-2026 09:00:00", "1", "X", "1", "₹ 1.00", "₹ 1.00", "₹ 1.00", "SUCCESS", "", "1"],
            [2, "06-12-2026 09:00:00", "2", "X", "1", "₹ 1.00", "₹ 1.00", "₹ 1.00", "SUCCESS", "", "2"],
        ])
        output, _, data_from, data_to = kohinoor.build_workbook(
            raw, "ID", date(2026, 12, 1), date(2026, 12, 7), self.folder)
        self.assertEqual((data_from, data_to), (date(2026, 12, 5), date(2026, 12, 6)))
        self.assertEqual(output.name, "Kohinoor 01-12-2026 to 07-12-2026.xlsx")
        info = {r[0]: r[1] for r in load_workbook(output)["Run Info"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(info["Data from"], "05 Dec 2026")
        self.assertEqual(info["Requested from"], "01 Dec 2026")

    def test_empty_export_is_marked_no_data(self):
        raw = portal_file(self.folder, [])
        output, rows, data_from, _ = kohinoor.build_workbook(
            raw, "ID", date(2026, 12, 7), date(2026, 12, 7), self.folder)
        self.assertEqual(rows, 0)
        self.assertIsNone(data_from)
        self.assertEqual(output.name, "Kohinoor 07-12-2026.xlsx")

    def test_numeric_id_name_and_mixed_op_txn(self):
        raw = portal_file(self.folder, [
            [1, "07-12-2026 10:10:08", "4889447674177917638", "Airtel DTH", "3023138119", "₹ 556.00", "₹ -530.98", "₹ 683.38", "SUCCESS", "189588632_ANILMAHARANA", "3439577486556758667"],
        ])
        output, *_ = kohinoor.build_workbook(raw, "8655000000", date(2026, 12, 7), date(2026, 12, 7), self.folder)
        sheet = load_workbook(output).active
        header = [c.value for c in sheet[1]]
        row = {h: c.value for h, c in zip(header, sheet[2])}
        self.assertEqual(row["ID Name"], 8655000000)
        self.assertEqual(row["mn"], 3023138119)
        self.assertEqual(row["Op. Txn"], "189588632_ANILMAHARANA")
        self.assertAlmostEqual(row["apirefid"], 3439577486556758667, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)

    def test_numeric_ids_from_excel_are_not_rounded_when_exact(self):
        self.assertEqual(kohinoor.as_identifier_text(1622996545), "1622996545")
        self.assertEqual(kohinoor.as_identifier_text(" 0012 "), "0012")

    def test_accounts_skip_empty_slots_and_require_pairs(self):
        self.assertEqual(kohinoor.load_accounts({}), [])
        accounts = kohinoor.load_accounts({"KOHINOOR_01_USERNAME": "u", "KOHINOOR_01_PASSWORD": "p"})
        self.assertEqual(accounts[0]["name"], "Account_01")
        with self.assertRaises(RuntimeError):
            kohinoor.load_accounts({"KOHINOOR_01_USERNAME": "u"})


class AddedApiIdTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_id_added_in_settings_is_downloaded_under_its_name(self):
        kohinoor.use_portal("allbills")
        env = {"ALLBILLS_01_USERNAME": "a", "ALLBILLS_01_PASSWORD": "p",
               "ALLBILLS_05_USERNAME": "new", "ALLBILLS_05_PASSWORD": "p",
               "APIS_36_SLOT": "ALLBILLS_05", "APIS_36_NAME": "Roam All Allbill New_77"}
        accounts = kohinoor.load_accounts(env)
        self.assertEqual([a["name"] for a in accounts], ["Account_01", "Account_05"])
        self.assertEqual(accounts[1]["api_name"], "Roam All Allbill New_77")
        only = kohinoor.load_accounts({**env, "RUPEEBIZ_API_ACCOUNT": "05"})
        self.assertEqual([a["username"] for a in only], ["new"])

    def test_archived_ids_are_not_downloaded(self):
        kohinoor.use_portal("allbills")
        env = {"ALLBILLS_01_USERNAME": "a", "ALLBILLS_01_PASSWORD": "p",
               "ALLBILLS_02_USERNAME": "b", "ALLBILLS_02_PASSWORD": "p", "APIS_09_STATE": "archived"}
        self.assertEqual([a["username"] for a in kohinoor.load_accounts(env)], ["a"])
        with self.assertRaisesRegex(RuntimeError, "Archive"):
            kohinoor.load_accounts({**env, "RUPEEBIZ_API_ACCOUNT": "02"})

    def test_unregistered_extra_logins_are_not_downloaded(self):
        kohinoor.use_portal("newbansal")
        accounts = kohinoor.load_accounts({"NEWBANSAL_01_USERNAME": "a", "NEWBANSAL_01_PASSWORD": "p",
                                           "NEWBANSAL_02_USERNAME": "old", "NEWBANSAL_02_PASSWORD": "p"})
        self.assertEqual([a["username"] for a in accounts], ["a"])


class A2ZPortalTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_a2z_uses_its_own_keys_urls_and_filename(self):
        kohinoor.use_portal("a2z")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.a2zpayments.in/Common/ActivePurchasesLedger_old")
        accounts = kohinoor.load_accounts({"A2Z_01_USERNAME": "u", "A2Z_01_PASSWORD": "p",
                                           "KOHINOOR_01_USERNAME": "x", "KOHINOOR_01_PASSWORD": "y"})
        self.assertEqual([a["username"] for a in accounts], ["u"])
        with tempfile.TemporaryDirectory() as folder:
            raw = portal_file(folder, [[1, "07-12-2026 00:00:00", None, None, None, None, "₹ 88,720.23", "₹ 88,720.23", "OPENING BAL", None, None]])
            output, rows, *_ = kohinoor.build_workbook(raw, "ID", date(2026, 12, 7), date(2026, 12, 7), folder)
            self.assertEqual(output.name, "A2Z Payments 07-12-2026.xlsx")
            row = [c.value for c in load_workbook(output).active[2]]
            self.assertAlmostEqual(row[HEADERS.index("yourcost") + 1], 88720.23)

    def test_hub_knows_a2z(self):
        self.assertIs(hub_api._provider_download_config("a2z", "transactions"),
                      hub_api.PROVIDER_TRANSACTION_JOBS["a2z"])


INSTANT_HEADERS = ["Service Name", "MobileNo", "openingBal", "Amount", "ClosingBal", "Commission",
                   "Direct Surcharge", "Surcharge", "Incentive", "RechargeType", "Request Date",
                   "RequestId", "TransId", "ClientTxid", "Source", "Circle", "Status"]


def instant_html(folder, name, rows):
    cells = lambda r, tag: "".join(f"<{tag}>{v}</{tag}>" for v in r)
    html = "<table border='1'><tr>" + cells(INSTANT_HEADERS, "th") + "</tr>" + "".join(
        "<tr>" + cells(r, "td") + "</tr>" for r in rows) + "</table>"
    path = Path(folder) / name
    path.write_text(html, encoding="utf-8")
    return path


class InstantRecharge24Tests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("instant")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_settings(self):
        self.assertEqual(kohinoor.LOGIN_URL, "https://instantrecharge24.com/ReCharge/LoginForm.aspx")
        self.assertEqual(kohinoor.REPORT_URL, "https://instantrecharge24.com/ReCharge/Dealer/RechargeSearch.aspx")
        self.assertEqual(kohinoor.portal_date(date(2026, 12, 6)), "12/6/2026")
        self.assertEqual(kohinoor.read_portal_date("12/6/2026"), date(2026, 12, 6))
        accounts = kohinoor.load_accounts({"INSTANT_01_USERNAME": "a", "INSTANT_01_PASSWORD": "p",
                                           "INSTANT_02_USERNAME": "b", "INSTANT_02_PASSWORD": "q"})
        self.assertEqual([a["name"] for a in accounts], ["Account_01"])

    def test_two_accounts_html_xls_combined_into_one_workbook(self):
        with tempfile.TemporaryDirectory() as folder:
            one = instant_html(folder, "a.xls", [
                ["Airtel", "9465467076", "47133.87", "199.00", "46938.75", "3.88(1.95%)", "0.00", "0.00(0%)", "0.00",
                 "Recharge", "06-Dec-2026 10:11:26 PM", "179263", "1468266716", "2997686798913551226", "API", "", "Success"],
            ])
            two = instant_html(folder, "b.xls", [
                ["Airtel", "9217670149", "47328.99", "349.00", "47328.99", "0.00(0%)", "0.00", "0.00(0%)", "0.00",
                 "Recharge", "05-Dec-2026 10:05:46 PM", "179261", "", "5648945223313432676", "API", "", "Failed"],
            ])
            output, rows, data_from, data_to = kohinoor.build_combined_workbook(
                [(one, "Truehost"), (two, "Second")], date(2026, 12, 5), date(2026, 12, 6), folder)
            self.assertEqual(rows, 2)
            self.assertEqual(output.name, "InstantRecharge24 05-12-2026 to 06-12-2026.xlsx")
            sheet = load_workbook(output).active
            header = [c.value for c in sheet[1]]
            self.assertEqual(header, ["ID Name"] + INSTANT_HEADERS)
            r1 = {h: c.value for h, c in zip(header, sheet[2])}
            r2 = {h: c.value for h, c in zip(header, sheet[3])}
            self.assertEqual((r1["ID Name"], r2["ID Name"]), ("Truehost", "Second"))
            self.assertEqual(r1["MobileNo"], 9465467076)
            self.assertAlmostEqual(r1["Commission"], 3.88)
            self.assertAlmostEqual(r1["openingBal"], 47133.87)
            self.assertEqual(r1["Request Date"], datetime(2026, 12, 6, 22, 11, 26))
            self.assertEqual(r1["RequestId"], 179263)
            self.assertEqual(r1["TransId"], 1468266716)
            self.assertAlmostEqual(r1["ClientTxid"], 2997686798913551226, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)
            self.assertEqual(r2["Status"], "Failed")

    def test_settings_row_for_instant_account(self):
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".env"
            env.write_text("KOHINOOR_01_USERNAME=k\nKOHINOOR_01_PASSWORD=x\n", encoding="utf-8")
            save_provider_credentials(env, "apis", [
                {"account_id": "03", "username": "first", "password": "p1"}])
            saved = dotenv_values(env)
            result = read_provider_credentials(env)
        self.assertEqual(saved["INSTANT_01_USERNAME"], "first")
        rows = {a["account_id"]: a["name"] for a in next(p for p in result["providers"] if p["id"] == "apis")["accounts"]}
        self.assertEqual(rows["03"], "PB Airtel Instant Ridhi")
        self.assertEqual(rows["04"], "PB Airtel RRR")
        self.assertIn("instant", hub_api.PROVIDER_TRANSACTION_JOBS)


class RRRechargeTests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("rr")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_settings_and_workbook(self):
        self.assertEqual(kohinoor.LOGIN_URL, "https://rrrecharge.org/Login")
        self.assertEqual(kohinoor.REPORT_URL, "https://rrrecharge.org/RechargeReport")
        self.assertEqual(kohinoor.portal_date(date(2026, 12, 6)), "06 Dec 2026")
        self.assertEqual(kohinoor.read_portal_date("6 Dec 2026"), date(2026, 12, 6))
        headers = ["#", "TransactionID", "AccountNo", "Operator", "DateTime", "Opening", "Amount", "Debit",
                   "Comm", "Closing", "Status", "RefundStatus", "Live ID", "APIRequestID", "RequestMode"]
        with tempfile.TemporaryDirectory() as folder:
            book = Workbook()
            book.active.append(headers)
            book.active.append(["1", "TX123456", "9876543210", "Airtel", "06 Dec 2026 10:11:26 PM", "100.50",
                                "199", "195.12", "3.88", "-94.62", "Success", "", "LIVE1", "2997686798913551226", "API"])
            raw = Path(folder) / "export.xlsx"
            book.save(raw)
            output, rows, data_from, _ = kohinoor.build_workbook(raw, "8655681213", date(2026, 12, 6), date(2026, 12, 6), folder)
            self.assertEqual(output.name, "RR Recharge 06-12-2026.xlsx")
            sheet = load_workbook(output).active
            header = [c.value for c in sheet[1]]
            row = {h: c.value for h, c in zip(header, sheet[2])}
            self.assertEqual(row["ID Name"], 8655681213)
            self.assertEqual(row["AccountNo"], 9876543210)
            self.assertAlmostEqual(row["APIRequestID"], 2997686798913551226, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)
            self.assertAlmostEqual(row["Debit"], 195.12)
            self.assertAlmostEqual(row["Comm"], 3.88)
            self.assertEqual(row["DateTime"], datetime(2026, 12, 6, 22, 11, 26))
        self.assertIn("rr", hub_api.PROVIDER_TRANSACTION_JOBS)


class NexoraTests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("nexora")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_settings_and_workbook(self):
        self.assertEqual(kohinoor.LOGIN_URL, "https://nexoradigitel.com/login")
        self.assertEqual(kohinoor.REPORT_URL, "https://nexoradigitel.com/dashboard/user/recharge/history")
        with tempfile.TemporaryDirectory() as folder:
            book = Workbook()
            book.active.append(["Txn ID", "Number", "Operator", "Amount", "Status", "Date"])
            book.active.append(["0012345", "9876543210", "Jio", "₹199.00", "Success", "06/12/2026 10:11:26 PM"])
            raw = Path(folder) / "export.xlsx"
            book.save(raw)
            output, rows, data_from, _ = kohinoor.build_workbook(raw, "9000000000", date(2026, 12, 6), date(2026, 12, 6), folder)
            self.assertEqual(output.name, "Nexora Digitel 06-12-2026.xlsx")
            sheet = load_workbook(output).active
            header = [c.value for c in sheet[1]]
            row = {h: c.value for h, c in zip(header, sheet[2])}
            self.assertEqual(header[0], "ID Name")
            self.assertEqual(row["Txn ID"], "0012345")
            self.assertEqual(row["Number"], 9876543210)
            self.assertAlmostEqual(row["Amount"], 199.0)
            self.assertEqual(row["Date"], datetime(2026, 12, 6, 22, 11, 26))
        self.assertIn("nexora", hub_api.PROVIDER_TRANSACTION_JOBS)

    def test_settings_row(self):
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".env"
            env.write_text("", encoding="utf-8")
            result = read_provider_credentials(env)
            save_provider_credentials(env, "apis", [{"account_id": "05", "username": "only", "password": "pw"}])
            self.assertEqual(dotenv_values(env)["NEXORA_01_USERNAME"], "only")
        rows = {a["account_id"]: a["name"] for a in next(p for p in result["providers"] if p["id"] == "apis")["accounts"]}
        self.assertEqual(rows["05"], "Roam Airtel Nexora Livelong Digital New")
        self.assertEqual(rows["06"], "Roam All Rechargepee Zaman Telecom")
        self.assertEqual(rows["07"], "Roam Airtel Rechargepee AXOM_922")
        self.assertEqual(rows["08"], "Roam Airtels Allbill Vendolite New_55")
        self.assertEqual(rows["09"], "Roam All Allbill Ligiotec_9513")
        self.assertEqual(rows["10"], "Roam All Bansal")
        self.assertNotIn("11", rows)
        self.assertEqual(rows["12"], "Roam All Digitalbiz Teknova Services")
        self.assertEqual(rows["13"], "Roam All KAI")
        self.assertEqual(rows["14"], "Roam All Marval Nixo New")
        accounts = kohinoor.load_accounts({"NEXORA_01_USERNAME": "a", "NEXORA_01_PASSWORD": "x",
                                           "NEXORA_02_USERNAME": "b", "NEXORA_02_PASSWORD": "y"})
        self.assertEqual([a["username"] for a in accounts], ["a"])


class RechargePeeTests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("rpee")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_settings_and_workbook(self):
        self.assertEqual(kohinoor.LOGIN_URL, "https://www.rechargepee.co.in/login")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.rechargepee.co.in/reports/recharge_report")
        with tempfile.TemporaryDirectory() as folder:
            book = Workbook()
            book.active.append(["Recharge ID", "Date & Time", "Operator", "Number", "Amount", "Status", "Client ID"])
            book.active.append(["380841", "07-12-2026 13:36:11\n07-12-2026 13:36:14\n3 sec", "Airtel",
                                "9101366795", "349", "Success", "8939276592377644476"])
            raw = Path(folder) / "export.xlsx"
            book.save(raw)
            output, rows, data_from, _ = kohinoor.build_workbook(raw, "9000000000", date(2026, 12, 7), date(2026, 12, 7), folder)
            self.assertEqual(output.name, "RechargePee 07-12-2026.xlsx")
            sheet = load_workbook(output).active
            header = [c.value for c in sheet[1]]
            row = {h: c.value for h, c in zip(header, sheet[2])}
            self.assertEqual(row["Recharge ID"], 380841)
            self.assertAlmostEqual(row["Client ID"], 8939276592377644476, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)
            self.assertEqual(row["Date & Time"], datetime(2026, 12, 7, 13, 36, 11))
        self.assertIn("rpee", hub_api.PROVIDER_TRANSACTION_JOBS)
        accounts = kohinoor.load_accounts({"RPEE_01_USERNAME": "a", "RPEE_01_PASSWORD": "x",
                                           "RPEE_02_USERNAME": "b", "RPEE_02_PASSWORD": "y"})
        self.assertEqual([a["username"] for a in accounts], ["a", "b"])


class AllBillsTests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("allbills")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_settings_and_workbook(self):
        self.assertEqual(kohinoor.REPORT_URL, "https://allbills.in/reports/my-recent-orders")
        self.assertEqual(kohinoor.MAX_ACCOUNT_SLOTS, 4)
        self.assertEqual(kohinoor.allbills_range_label(date(2026, 12, 6), date(2026, 12, 6)), "6 Dec 2026")
        self.assertEqual(kohinoor.allbills_range_label(date(2026, 12, 1), date(2026, 12, 6)), "1 Dec \u2013 6 Dec 2026")
        with tempfile.TemporaryDirectory() as folder:
            book = Workbook()
            book.active.append(["AllBillsOrder No", "User Order No", "Time", "Operator", "number", "Amount",
                                "Reference", "Status", "Discount", "Paid", "Before Bal", "After Bal"])
            book.active.append([1796626562497, "3185545445428757485", "07-Dec-2026 12:25:27 PM", "Vi", "9921718705",
                                "398", "", "Failed", "0", "0", "401351.75", "401732.84"])
            raw = Path(folder) / "export.xlsx"
            book.save(raw)
            output, rows, data_from, _ = kohinoor.build_workbook(raw, "9522951213", date(2026, 12, 7), date(2026, 12, 7), folder)
            self.assertEqual(output.name, "AllBills 07-12-2026.xlsx")
            sheet = load_workbook(output).active
            header = [c.value for c in sheet[1]]
            row = {h: c.value for h, c in zip(header, sheet[2])}
            self.assertEqual(row["AllBillsOrder No"], 1796626562497)
            self.assertAlmostEqual(row["User Order No"], 3185545445428757485, delta=1e4)  # long IDs are numbers now (Excel keeps 15 digits)
            self.assertEqual(row["Time"], datetime(2026, 12, 7, 12, 25, 27))
            self.assertAlmostEqual(row["After Bal"], 401732.84)
        self.assertIn("allbills", hub_api.PROVIDER_TRANSACTION_JOBS)


class NewBansalTests(unittest.TestCase):
    def setUp(self):
        kohinoor.use_portal("newbansal")

    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_one_workbook_per_id(self):
        self.assertEqual(kohinoor.LOGIN_URL, "https://newbansalrecharge.com/Login")
        self.assertEqual(kohinoor.REPORT_URL, "https://newbansalrecharge.com/RechargeReport")
        headers = ["#", "TransactionID", "AccountNo", "DateTime", "Amount", "Status"]
        with tempfile.TemporaryDirectory() as folder:
            results = []
            for number, (user, tx) in enumerate([("1111111111", "S26A"), ("2222222222", "S26B")], start=1):
                book = Workbook()
                book.active.append(headers)
                book.active.append(["1", tx, "9627715890", "07 Dec 2026\n02:24:33:537\nPM", "399", "SUCCESS"])
                raw = Path(folder) / f"raw{number}.xlsx"
                book.save(raw)
                results.append({"account": f"Account_0{number}", "status": "SUCCESS", "file_path": str(raw),
                                "id_name": user, "filename": "", "details": ""})
            old = (kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT)
            kohinoor.BASE_FOLDER = kohinoor.API_MASTER_FOLDER = kohinoor.RAW_ROOT = Path(folder)
            try:
                kohinoor.finish(results, date(2026, 12, 7), date(2026, 12, 7))
            finally:
                kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT = old
            names = sorted(r["filename"] for r in results)
            self.assertEqual(names, ["API 07-12-2026.xlsx", "API 07-12-2026.xlsx"])
            book = load_workbook(Path(folder) / names[0])
            self.assertEqual(book["1111111111"].max_row, 2)
            self.assertEqual(book["2222222222"].max_row, 2)
            self.assertEqual(book["1111111111"]["A2"].value, 1111111111)
            self.assertEqual(book["1111111111"]["E2"].value, datetime(2026, 12, 7, 14, 24, 33))
        self.assertIn("newbansal", hub_api.PROVIDER_TRANSACTION_JOBS)


class DigitalBizTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_kohinoor(self):
        kohinoor.use_portal("digitalbiz")
        self.assertEqual(kohinoor.KIND, "ledger")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.digitalbiz.co.in/Common/ActivePurchasesLedger_old")
        self.assertEqual(kohinoor.OUTPUT_PREFIX, "DigitalBiz_Transaction_History_")
        self.assertIn("digitalbiz", hub_api.PROVIDER_TRANSACTION_JOBS)


class KaiRechargeTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_and_dates(self):
        kohinoor.use_portal("kai")
        self.assertEqual(kohinoor.LOGIN_URL, "https://kairecharge.in/login")
        self.assertEqual(kohinoor.REPORT_URL, "https://kairecharge.in/Recharge")
        self.assertEqual(kohinoor.parse_timestamp("07-Dec-2026 02:49:10 PM"), datetime(2026, 12, 7, 14, 49, 10))
        self.assertIn("kai", hub_api.PROVIDER_TRANSACTION_JOBS)


class MarvalpayTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rr_in_shared_session(self):
        kohinoor.use_portal("marvalpay")
        self.assertEqual(kohinoor.KIND, "rr_report")
        self.assertTrue(kohinoor.SHARED_SESSION)
        self.assertEqual(kohinoor.REPORT_URL, "https://marvalpay.in/RechargeReport")
        kohinoor.use_portal("rr")
        self.assertFalse(kohinoor.SHARED_SESSION)
        self.assertIn("marvalpay", hub_api.PROVIDER_TRANSACTION_JOBS)


class MRechargeTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rr_in_shared_session(self):
        kohinoor.use_portal("mrecharge")
        self.assertEqual(kohinoor.KIND, "rr_report")
        self.assertTrue(kohinoor.SHARED_SESSION)
        self.assertEqual(kohinoor.REPORT_URL, "https://mrecharge.live/RechargeReport")
        self.assertIn("mrecharge", hub_api.PROVIDER_TRANSACTION_JOBS)


class O2PayTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_pages_and_date_reading(self):
        kohinoor.use_portal("o2pay")
        self.assertEqual(kohinoor.KIND, "o2pay")
        self.assertEqual(kohinoor.LOGIN_URL, "https://o2pay.in/home/login")
        self.assertEqual(kohinoor.REPORT_URL, "https://o2pay.in/Report/GetProjects")
        self.assertEqual(kohinoor._shown_date("07/12/2026"), date(2026, 12, 7))
        self.assertEqual(kohinoor._shown_date("2026-12-07"), date(2026, 12, 7))
        self.assertIsNone(kohinoor._shown_date(""))
        self.assertIn("o2pay", hub_api.PROVIDER_TRANSACTION_JOBS)

    def test_us_style_timestamps_read_month_first(self):
        kohinoor.use_portal("o2pay")
        self.assertEqual(kohinoor.parse_timestamp("12/06/2026 10:15:00 AM"), datetime(2026, 12, 6, 10, 15))
        self.assertEqual(kohinoor.parse_timestamp("12/06/2026 14:15:00"), datetime(2026, 12, 6, 14, 15))
        kohinoor.use_portal("kohinoor")
        self.assertEqual(kohinoor.parse_timestamp("06/12/2026 14:15:00"), datetime(2026, 12, 6, 14, 15))


class RDPTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_pages_and_columns(self):
        kohinoor.use_portal("rdp")
        self.assertEqual(kohinoor.LOGIN_URL, "https://rdprecharge.com/Account/Index")
        self.assertEqual(kohinoor.MAX_ACCOUNT_SLOTS, 2)
        self.assertFalse(kohinoor.SEPARATE_WORKBOOKS)
        self.assertEqual(kohinoor.REPORT_URL, "https://rdprecharge.com/RechargeReport/Recharge2")
        self.assertEqual(kohinoor.column_kind("RecDate"), "timestamp")
        self.assertEqual(kohinoor.column_kind("UserReqId"), "text")
        self.assertEqual(kohinoor.column_kind("OP_Bal"), "amount")
        self.assertIn("rdp", hub_api.PROVIDER_TRANSACTION_JOBS)


class RechargeExchangeTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_pages_and_shared_session(self):
        kohinoor.use_portal("rex")
        self.assertTrue(kohinoor.SHARED_SESSION)  # your Chrome, real location
        self.assertTrue(kohinoor.REAL_LOCATION)
        self.assertEqual(kohinoor.MAX_ACCOUNT_SLOTS, 3)
        self.assertEqual(kohinoor.REPORT_URL, "https://rechargeexchange.com/User/Report/PurchaseReport")
        self.assertIn("rex", hub_api.PROVIDER_TRANSACTION_JOBS)


class RechargePayAPITests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_portal_and_columns(self):
        kohinoor.use_portal("rpay")
        self.assertEqual(kohinoor.LOGIN_URL, "http://rechargepayapi.in/")
        self.assertEqual(kohinoor.column_kind("REQUESTON"), "timestamp")
        self.assertEqual(kohinoor.column_kind("APIREF.ID"), "text")
        self.assertEqual(kohinoor.parse_timestamp("07 Dec 2026 07:25:14 PM"), datetime(2026, 12, 7, 19, 25, 14))
        self.assertIn("rpay", hub_api.PROVIDER_TRANSACTION_JOBS)


class YePeTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rechargepee(self):
        kohinoor.use_portal("yepe")
        self.assertEqual(kohinoor.KIND, "rpee")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.ye-pe.in/reports/recharge_report")
        self.assertIn("yepe", hub_api.PROVIDER_TRANSACTION_JOBS)


class AllInOneTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rechargepee(self):
        kohinoor.use_portal("allinone")
        self.assertEqual(kohinoor.KIND, "rpee")
        self.assertEqual(kohinoor.LOGIN_URL, "https://www.allinonepaymentsolution.com/login")
        self.assertIn("allinone", hub_api.PROVIDER_TRANSACTION_JOBS)


class AmbikaTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rr(self):
        kohinoor.use_portal("ambika")
        self.assertEqual(kohinoor.KIND, "rr_report")
        self.assertTrue(kohinoor.SHARED_SESSION)
        self.assertEqual(kohinoor.REPORT_URL, "https://ambikamultiservices.com/RechargeReport")
        self.assertIn("ambika", hub_api.PROVIDER_TRANSACTION_JOBS)


class FriendsRechargeTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_kohinoor(self):
        kohinoor.use_portal("friends")
        self.assertEqual(kohinoor.KIND, "ledger")
        self.assertEqual(kohinoor.LOGIN_URL, "https://www.friendsrechrage.in/Login")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.friendsrechrage.in/Common/ActivePurchasesLedger_old")
        self.assertIn("friends", hub_api.PROVIDER_TRANSACTION_JOBS)


class BrotherGroupTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rr(self):
        kohinoor.use_portal("brother")
        self.assertEqual(kohinoor.KIND, "rr_report")
        self.assertTrue(kohinoor.SHARED_SESSION)
        self.assertEqual(kohinoor.REPORT_URL, "https://brothersgroup.live/RechargeReport")
        self.assertIn("brother", hub_api.PROVIDER_TRANSACTION_JOBS)


class GoyalPayTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_rechargepee(self):
        kohinoor.use_portal("goyalpay")
        self.assertEqual(kohinoor.KIND, "rpee")
        self.assertEqual(kohinoor.LOGIN_URL, "https://www.goyalpay.com/login")
        self.assertIn("goyalpay", hub_api.PROVIDER_TRANSACTION_JOBS)


class SanjogPayTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_flow_as_goyalpay(self):
        kohinoor.use_portal("sanjogpay")
        self.assertEqual(kohinoor.KIND, "rpee")
        self.assertEqual(kohinoor.LOGIN_URL, "https://www.sanjogpay.co.in/login")
        self.assertIn("sanjogpay", hub_api.PROVIDER_TRANSACTION_JOBS)
        self.assertIn("sanjogpay", hub_api.OTP_PORTALS)
        self.assertTrue(hub_api.PROVIDER_TRANSACTION_JOBS["sanjogpay"]["script"].is_file())


class YTCPayTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_same_pages_as_kohinoor(self):
        kohinoor.use_portal("ytcpay")
        self.assertEqual(kohinoor.KIND, "ledger")
        self.assertEqual(kohinoor.REPORT_URL, "https://www.ytcpay.co.in/Common/ActivePurchasesLedger_old")
        self.assertIn("ytcpay", hub_api.PROVIDER_TRANSACTION_JOBS)


class JRITests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_config_and_two_centralized_files(self):
        kohinoor.use_portal("jri")
        self.assertEqual(kohinoor.KIND, "jri")
        self.assertEqual(kohinoor.LOGIN_URL, "https://corpuser.justrechargeit.com/Corporate/Login")
        self.assertIn("jri", hub_api.PROVIDER_TRANSACTION_JOBS)
        self.assertTrue(kohinoor.JRI_DATE_RE.match("08/12/2026 12:00 AM"))
        with tempfile.TemporaryDirectory() as folder:
            old = (kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT)
            kohinoor.BASE_FOLDER = kohinoor.API_MASTER_FOLDER = kohinoor.RAW_ROOT = Path(folder)
            try:
                txn = Path(folder) / "t.csv"
                txn.write_text("Order No.,Order Date,Mobile/ DTH No.,Amount,Recharge Status\nLAWXI1,07/12/2026 11:59:50 PM,7879111581,69,Recharge Successful\n", encoding="utf-8")
                card = Path(folder) / "c.csv"
                card.write_text("Txn Id,Date,Type,Amount\n9,08/12/2026 10:00 AM,Withdrawal,500\n", encoding="utf-8")
                results = [{"account": "Account_01", "status": "SUCCESS", "file_path": str(txn),
                            "id_name": "ops@example.com", "api_name": "Roam All JRI", "extra_file": str(card)}]
                kohinoor.finish(results, date(2026, 12, 8), date(2026, 12, 8))
                names = sorted(p.name for p in Path(folder).glob("*.xlsx"))
                book = load_workbook(Path(folder) / "API 08-12-2026.xlsx")
                import zipfile
                with zipfile.ZipFile(Path(folder) / "API 08-12-2026.xlsx") as packed:
                    sheet_xml = packed.read("xl/worksheets/sheet1.xml").decode("utf-8")
            finally:
                kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT = old
        self.assertEqual(names, ["API 08-12-2026.xlsx"])
        sheets = book.sheetnames
        self.assertEqual(sheets[0], "Roam Airtels Allbill Vendolite")  # 31-character limit, no trailing space
        self.assertEqual(sheets[sheets.index("Roam All JRI") + 1], "Roam All JRI Corporate Card")
        self.assertEqual(book["Roam All JRI"]["B2"].value, "LAWXI1")
        self.assertEqual(book["Roam All JRI"]["E2"].number_format, "0.00##")
        self.assertEqual(book["Roam All JRI Corporate Card"].max_row, 2)
        self.assertIn('numberStoredAsText="1"', sheet_xml)
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".env"
            env.write_text("", encoding="utf-8")
            rows = {a["account_id"]: a["name"] for a in next(
                p for p in read_provider_credentials(env)["providers"] if p["id"] == "apis")["accounts"]}
        self.assertEqual(rows["30"], "Roam All JRI")
        self.assertEqual(rows["31"], "Roam All JRI New")
        self.assertEqual(rows["32"], "Roam VI Allbill Hado_1213")
        self.assertEqual(rows["33"], "Roam Jio Allbill Vendolite New_22")
        self.assertEqual(rows["34"], "Utility Marval Nixo New")
        accounts = kohinoor.load_accounts({"JRI_01_USERNAME": "a", "JRI_01_PASSWORD": "p",
                                           "JRI_02_USERNAME": "b", "JRI_02_PASSWORD": "q"})
        self.assertEqual([a["api_name"] for a in accounts], ["Roam All JRI", "Roam All JRI New"])
        self.assertEqual(kohinoor.account_folder("Account_02").name, "Roam All JRI New")


class TwoIdsSeparateFilesTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_two_ids_get_own_files_and_no_centralized(self):
        kohinoor.use_portal("jri")
        with tempfile.TemporaryDirectory() as folder:
            old = (kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT)
            kohinoor.BASE_FOLDER = kohinoor.API_MASTER_FOLDER = kohinoor.RAW_ROOT = Path(folder)
            results = []
            for number, user, api in ((1, "one@example.com", "Roam All JRI"), (2, "two@example.com", "Roam All JRI New")):
                txn = Path(folder) / f"t{number}.csv"
                txn.write_text("Order No.,Order Date,Mobile/ DTH No.,Amount\nL1,07/12/2026 11:59:50 PM,7879111581,69\n", encoding="utf-8")
                card = Path(folder) / f"c{number}.csv"
                card.write_text("Txn Id,Date,Type,Amount\n9,08/12/2026 10:00 AM,Withdrawal,500\n", encoding="utf-8")
                results.append({"account": f"Account_0{number}", "status": "SUCCESS", "file_path": str(txn),
                                "id_name": user, "api_name": api, "extra_file": str(card)})
            try:
                kohinoor.finish(results, date(2026, 12, 8), date(2026, 12, 8))
                names = sorted(p.name for p in Path(folder).glob("*.xlsx"))
                sheets = load_workbook(Path(folder) / "API 08-12-2026.xlsx").sheetnames
            finally:
                kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT = old
        self.assertEqual(names, ["API 08-12-2026.xlsx"])
        start = sheets.index("Roam All JRI")
        self.assertEqual(sheets[start:start + 4], ["Roam All JRI", "Roam All JRI Corporate Card",
                                                   "Roam All JRI New", "Roam All JRI New Corporate Card"])
        self.assertEqual(len(sheets), len(kohinoor.API_SHEET_ORDER) + 2)


class SafeNumberTests(unittest.TestCase):
    def test_other_columns_become_numbers_only_when_safe(self):
        f = kohinoor.as_number_if_safe
        self.assertEqual(f("349"), 349)
        self.assertEqual(f("2.2685"), 2.2685)
        self.assertEqual(f("-21.40"), -21.4)
        self.assertEqual(f("₹ 1,23,456.50"), 123456.5)
        self.assertEqual(f("341919453"), 341919453)
        self.assertEqual(f("6113725875712582528"), "6113725875712582528")  # 19 digits stays text
        self.assertEqual(f("0870523928"), "0870523928")  # leading zero stays text
        self.assertEqual(f("23:23:25"), "23:23:25")
        self.assertEqual(f("LJ1342388744"), "LJ1342388744")
        self.assertIsNone(f("  "))
        self.assertEqual(kohinoor.column_kind("TxnAmount"), "amount")
        self.assertEqual(kohinoor.column_kind("Margin"), "amount")
        self.assertEqual(kohinoor.column_kind("TotalAmount"), "amount")


class ApisPasswordTests(unittest.TestCase):
    def test_apis_page_opens_without_password_by_default(self):
        saved = hub_api.APIS_PAGE_LOCKED, hub_api.APIS_PAGE_PASSWORD
        try:
            hub_api.APIS_PAGE_LOCKED, hub_api.APIS_PAGE_PASSWORD = False, ""
            for anything in (None, "", "nope"):
                hub_api.require_apis_access(anything)  # no error
        finally:
            hub_api.APIS_PAGE_LOCKED, hub_api.APIS_PAGE_PASSWORD = saved

    def test_apis_password_is_checked(self):
        saved = hub_api.APIS_PAGE_PASSWORD
        saved_lock = hub_api.APIS_PAGE_LOCKED
        hub_api.APIS_PAGE_LOCKED = True  # RUPEEBIZ_APIS_LOCK=on
        try:
            hub_api.APIS_PAGE_PASSWORD = "test-pass"
            hub_api.require_apis_access("test-pass")
            for wrong in (None, "", "nope"):
                with self.assertRaises(hub_api.HTTPException) as caught:
                    hub_api.require_apis_access(wrong)
                self.assertEqual(caught.exception.status_code, 401)
            hub_api.APIS_PAGE_PASSWORD = ""
            with self.assertRaises(hub_api.HTTPException) as caught:
                hub_api.require_apis_access("test-pass")
            self.assertEqual(caught.exception.status_code, 503)
        finally:
            hub_api.APIS_PAGE_PASSWORD = saved
            hub_api.APIS_PAGE_LOCKED = saved_lock


class FileNameTests(unittest.TestCase):
    def test_centralized_and_id_names(self):
        import report_paths
        self.assertEqual(report_paths.centralized_name("Purchase", date(2026, 12, 6)), "Purchase 06-12-2026.xlsx")
        self.assertEqual(report_paths.centralized_name("Purchase", date(2026, 12, 6), date(2026, 12, 7)),
                         "Purchase 06-12-2026 to 07-12-2026.xlsx")
        accounts = [{"name": "Account_01", "username": "98765 43210"}]
        self.assertEqual(report_paths.id_folder_name(accounts, "Account_01"), "98765 43210")
        self.assertEqual(report_paths.id_folder_name(accounts, "Account_02"), "Account_02")
        self.assertEqual(report_paths.safe_file_name('a/b:c*'), "a_b_c")


class ProgressUsernameTests(unittest.TestCase):
    def test_progress_shows_username_not_slot(self):
        import provider_progress
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "progress.csv"
            env = {"RUPEEBIZ_PROGRESS_FILE": str(path), "RUPEEBIZ_ACCOUNT_ENV_PREFIX": "MROBOTICS",
                   "MROBOTICS_02_USERNAME": "user-two"}
            old = {key: os.environ.get(key) for key in env}
            os.environ.update(env)
            try:
                provider_progress.save_provider_progress([
                    {"account": "Account_01", "id_name": "api-user", "status": "SUCCESS"},
                    {"account": "Account_02", "status": "FAILED"},
                    {"account": "Account_03", "status": "FAILED"},
                ])
            finally:
                for key, value in old.items():
                    if value is None:
                        os.environ.pop(key, None)
                    else:
                        os.environ[key] = value
            text = path.read_text(encoding="utf-8-sig")
        self.assertIn("api-user,SUCCESS", text)
        self.assertIn("user-two,FAILED", text)
        self.assertIn("Account_03,FAILED", text)  # no username configured: keep the slot name


class KohinoorHubTests(unittest.TestCase):
    def test_settings_page_has_one_apis_block_with_both_portals(self):
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".env"
            env.write_text("KOHINOOR_01_USERNAME=someone\nKOHINOOR_01_PASSWORD=secret\n", encoding="utf-8")
            result = read_provider_credentials(env)
            save_provider_credentials(env, "apis", [{"account_id": "02", "username": "other", "password": "pw2"}])
            saved = dotenv_values(env)
        apis = [p for p in result["providers"] if p["id"] == "apis"]
        self.assertEqual(len(apis), 1)
        self.assertEqual(apis[0]["label"], "APIS")
        rows = {a["account_id"]: a for a in apis[0]["accounts"]}
        self.assertEqual(rows["01"]["name"], "MU Airtel Kohinoor Kalyani")
        self.assertEqual(rows["01"]["username"], "someone")
        self.assertTrue(rows["01"]["password_configured"])
        self.assertEqual(rows["02"]["name"], "NE Airtel A2Z SB Multi")
        self.assertFalse(rows["02"]["password_configured"])
        self.assertNotIn("secret", repr(result))
        self.assertEqual(saved["A2Z_01_USERNAME"], "other")
        self.assertEqual(saved["A2Z_01_PASSWORD"], "pw2")
        self.assertEqual(saved["KOHINOOR_01_USERNAME"], "someone")
        self.assertFalse({"kohinoor", "a2z"} & {p["id"] for p in result["providers"]})

    def test_report_finder_accepts_centralized_filename(self):
        with tempfile.TemporaryDirectory() as folder:
            job = dict(hub_api.PROVIDER_TRANSACTION_JOBS["kohinoor"], folder=Path(folder))
            old_root = os.environ.get("RUPEEBIZ_Z_REPORTS_ROOT")
            os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = folder
            try:
                started = time.time_ns()
                time.sleep(0.01)
                api = Path(folder) / "2026" / "12.December" / "API"
                api.mkdir(parents=True)
                made = api / "API 01-12-2026 to 07-12-2026.xlsx"
                made.write_bytes(b"x")
                found = hub_api._find_provider_download_report(
                    job, "transactions", started, date_from=date(2026, 12, 1), date_to=date(2026, 12, 7))
            finally:
                if old_root is None:
                    os.environ.pop("RUPEEBIZ_Z_REPORTS_ROOT", None)
                else:
                    os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = old_root
            self.assertEqual(found, made)
        self.assertIs(hub_api._provider_download_config("kohinoor", "transactions"),
                      hub_api.PROVIDER_TRANSACTION_JOBS["kohinoor"])

    def test_report_finder_accepts_a_changed_file_with_an_older_clock(self):
        """Z: network drive whose clock is behind this PC: the file the run rewrote
        looks older than the start, but it changed, so it still counts as saved."""
        with tempfile.TemporaryDirectory() as folder:
            job = dict(hub_api.PROVIDER_TRANSACTION_JOBS["kohinoor"], folder=Path(folder))
            old_root = os.environ.get("RUPEEBIZ_Z_REPORTS_ROOT")
            os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = folder
            try:
                api = Path(folder) / "2026" / "12.December" / "API"
                api.mkdir(parents=True)
                made = api / "API 23-12-2026.xlsx"
                made.write_bytes(b"old")
                past = time.time() - 3600
                os.utime(made, (past, past))
                day = date(2026, 12, 23)
                before = hub_api._provider_report_snapshot(job, "transactions", date_from=day, date_to=day)
                started = time.time_ns()
                untouched = hub_api._find_provider_download_report(
                    job, "transactions", started, date_from=day, date_to=day, before=before)
                made.write_bytes(b"new sheet added")
                os.utime(made, (past + 60, past + 60))  # written, but stamped by a slow clock
                found = hub_api._find_provider_download_report(
                    job, "transactions", started, date_from=day, date_to=day, before=before)
            finally:
                if old_root is None:
                    os.environ.pop("RUPEEBIZ_Z_REPORTS_ROOT", None)
                else:
                    os.environ["RUPEEBIZ_Z_REPORTS_ROOT"] = old_root
            self.assertIsNone(untouched)
            self.assertEqual(found, made)


if __name__ == "__main__":
    unittest.main()


class ExcelOpenTests(unittest.TestCase):
    def tearDown(self):
        kohinoor.use_portal("kohinoor")

    def test_sheet_waits_then_goes_in_with_next_download(self):
        from unittest import mock
        kohinoor.use_portal("jri")
        with tempfile.TemporaryDirectory() as folder:
            old = (kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT, kohinoor.EXCEL_WAIT_SECONDS)
            kohinoor.BASE_FOLDER = kohinoor.API_MASTER_FOLDER = Path(folder)
            kohinoor.RAW_ROOT = Path(folder) / "raw"
            kohinoor.EXCEL_WAIT_SECONDS = 0
            try:
                def make(number, api):
                    txn = Path(folder) / f"t{number}.csv"
                    txn.write_text("Order No.,Order Date,Mobile/ DTH No.,Amount\nL1,07/12/2026 11:59:50 PM,7879111581,69\n", encoding="utf-8")
                    return [{"account": f"Account_0{number}", "status": "SUCCESS", "file_path": str(txn),
                             "id_name": f"u{number}", "api_name": api}]
                # Excel has the day's workbook open: the sheet is kept, not lost.
                blocked = make(1, "Roam VI Friends MJ")
                real_move = kohinoor.shutil.move
                with mock.patch.object(kohinoor.shutil, "move", side_effect=lambda s, d: (_ for _ in ()).throw(PermissionError("in use")) if d.endswith("API 08-12-2026.xlsx") else real_move(s, d)):
                    kohinoor.finish(blocked, date(2026, 12, 8), date(2026, 12, 8))
                self.assertEqual(blocked[0]["status"], "NOT SAVED - EXCEL OPEN")
                self.assertIn("open in Excel", blocked[0]["error"])
                self.assertFalse((Path(folder) / "API 08-12-2026.xlsx").exists())
                # Excel closed: the next API download saves both sheets.
                done = make(2, "Roam All JRI")
                kohinoor.finish(done, date(2026, 12, 8), date(2026, 12, 8))
                book = load_workbook(Path(folder) / "API 08-12-2026.xlsx")
                pending_left = list((kohinoor.RAW_ROOT / "pending").rglob("*.*"))
                no_lock_in_reports = [p.name for p in Path(folder).glob("*.lock")]
            finally:
                kohinoor.BASE_FOLDER, kohinoor.API_MASTER_FOLDER, kohinoor.RAW_ROOT, kohinoor.EXCEL_WAIT_SECONDS = old
        self.assertEqual(done[0]["status"], "SUCCESS")
        self.assertEqual(book["Roam VI Friends MJ"].max_row, 2)
        self.assertEqual(book["Roam All JRI"].max_row, 2)
        self.assertEqual(pending_left, [])
        self.assertEqual(no_lock_in_reports, [])

    def test_old_sheet_with_trailing_space_is_replaced_not_duplicated(self):
        book = Workbook()
        book.active.title = "Roam Airtels Allbill Vendolite "
        self.assertEqual(kohinoor._find_sheet(book, kohinoor.sheet_title("Roam Airtels Allbill Vendolite Kumbeshwar")),
                         "Roam Airtels Allbill Vendolite ")
