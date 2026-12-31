"""Shared download for API portals built on the same software
(Kohinoor API, A2Z Payments): Transaction History Details.

Flow: Login (Mobile Number + Password) -> Reports -> Transaction History
Details -> set Date Range -> Search -> Export.

The raw portal file is kept unchanged under <Portal>_Reports/Account_NN/.
A separate workbook (not merged with MROBO/RealRobo) is written to
<Portal>_Reports/ and named after the dates actually present in the data.

Credentials come only from Playwright/DailyReport/.env, e.g.
    KOHINOOR_01_USERNAME / KOHINOOR_01_PASSWORD
    A2Z_01_USERNAME / A2Z_01_PASSWORD
Empty slots are skipped. Values are never printed.

Run through a portal entry script (Download_Kohinoor_Transactions.py,
Download_A2Z_Transactions.py) or: python api_transactions.py --portal a2z
"""
import argparse
import csv
import os
import re
import shutil
import sys
import tempfile
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urljoin, urlparse

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))  # shared .env and provider_progress.py live in DailyReport/
from report_paths import REPORTS_ROOT  # dynamic save folder (this PC's Desktop)
from report_paths import centralized_name, date_label, id_folder_name, safe_file_name  # ID-name and Centralized file names
from provider_folders import api_folder  # Z:\1. Reports\<year>\<MM.Month>\API
LOADED_ACCOUNTS = []  # filled by load_accounts(); maps Account_NN to the ID name for folders
try:
    from provider_progress import key_error, report_alert
except ImportError:  # pragma: no cover - allows importing from tests
    def report_alert(title, message, level="error"):
        return None

    def key_error(error):
        return str(error or "").strip().splitlines()[0][:160] if str(error or "").strip() else "Unknown error."

# Portal text can hold characters (e.g. zero-width spaces) that the Windows
# console cannot print; never let print() crash a download.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except (AttributeError, ValueError):
        pass
from retry_failed import retry_failed_once  # noqa: E402  failed IDs run once more after the loop
import retry_failed  # noqa: E402  retry_failed.IN_RETRY: alert only when no retry follows
try:
    from provider_progress import save_provider_progress
except ImportError:  # pragma: no cover - allows importing from tests
    def save_provider_progress(results):
        return None
import gmail_otp  # Recharge Exchange: read the login OTP from Gmail (read-only)
try:
    from chrome_window import mark_running, minimize_window, show_window, unmark_running
except ImportError:  # pragma: no cover - allows importing from tests
    def minimize_window(page):
        return None

    def show_window(page):
        return None

    def mark_running(page):
        return None

    def unmark_running(page):
        return None


# =========================================================
# Configuration
# =========================================================
PORTALS = {
    "kohinoor": {
        "label": "Kohinoor",
        "base_url": "https://www.kohinoorapi.com",
        "env_prefix": "KOHINOOR",
        "folder": "Kohinoor_Reports",
        "output_prefix": "Kohinoor_Transaction_History_",
    },
    "a2z": {
        "label": "A2Z Payments",
        "base_url": "https://www.a2zpayments.in",
        "env_prefix": "A2Z",
        "folder": "A2Z_Reports",
        "output_prefix": "A2Z_Transaction_History_",
    },
    "friends": {
        # friendsrechrage.in (spelt that way): same portal software as Kohinoor
        # (Mobile Number + Password, Transaction History Details, date, Search, Export).
        "label": "Friends Recharge",
        "base_url": "https://www.friendsrechrage.in",
        "env_prefix": "FRIENDS",
        "folder": "FriendsRecharge_Reports",
        "output_prefix": "FriendsRecharge_Transaction_History_",
        # Its Search and Export are very slow: wait up to 10 minutes for each, not 1-2.
        "search_wait_seconds": 10 * 60,
        "export_wait_seconds": 10 * 60,
    },
    "ytcpay": {
        # ytcpay.co.in: same portal software as Kohinoor (Mobile Number + Password,
        # Transaction History Details at /Common/ActivePurchasesLedger_old, Search, Export).
        "label": "YTCPay",
        "base_url": "https://www.ytcpay.co.in",
        "env_prefix": "YTCPAY",
        "folder": "YTCPay_Reports",
        "output_prefix": "YTCPay_Transaction_History_",
    },
    "digitalbiz": {
        # Same portal software as Kohinoor: Transaction History Details, date, Search, Export.
        "label": "DigitalBiz",
        "base_url": "https://www.digitalbiz.co.in",
        "env_prefix": "DIGITALBIZ",
        "folder": "DigitalBiz_Reports",
        "output_prefix": "DigitalBiz_Transaction_History_",
    },
    "instant": {
        "label": "InstantRecharge24",
        "base_url": "https://instantrecharge24.com",
        "env_prefix": "INSTANT",
        "folder": "InstantRecharge24_Reports",
        "output_prefix": "InstantRecharge24_Recharge_Report_",
        "kind": "recharge_search",
        "max_slots": 1,
    },
    "rr": {
        "label": "RR Recharge",
        "base_url": "https://rrrecharge.org",
        "env_prefix": "RRRECHARGE",
        "folder": "RRRecharge_Reports",
        "output_prefix": "RRRecharge_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
    },
    "nexora": {
        "label": "Nexora Digitel",
        "base_url": "https://nexoradigitel.com",
        "env_prefix": "NEXORA",
        "folder": "Nexora_Reports",
        "output_prefix": "Nexora_Transaction_History_",
        "kind": "nexora",
        "max_slots": 1,
    },
    "rpee": {
        "label": "RechargePee",
        "base_url": "https://www.rechargepee.co.in",
        "env_prefix": "RPEE",
        "folder": "RechargePee_Reports",
        "output_prefix": "RechargePee_Recharge_Report_",
        "kind": "rpee",
        "max_slots": 2,
    },
    "yepe": {
        # Same portal software as rechargepee.co.in (Live Recharge Report).
        "label": "YePe",
        "base_url": "https://www.ye-pe.in",
        "env_prefix": "YEPE",
        "folder": "YePe_Reports",
        "output_prefix": "YePe_Recharge_Report_",
        "kind": "rpee",
        "max_slots": 1,
    },
    "goyalpay": {
        # Same portal software as rechargepee.co.in (Live Recharge Report).
        "label": "GoyalPay",
        "base_url": "https://www.goyalpay.com",
        "env_prefix": "GOYALPAY",
        "folder": "GoyalPay_Reports",
        "output_prefix": "GoyalPay_Recharge_Report_",
        "kind": "rpee",
        "max_slots": 1,
    },
    "sanjogpay": {
        # Same portal software and login (with OTP) as GoyalPay / rechargepee.co.in.
        "label": "SanjogPay",
        "base_url": "https://www.sanjogpay.co.in",
        "env_prefix": "SANJOGPAY",
        "folder": "SanjogPay_Reports",
        "output_prefix": "SanjogPay_Recharge_Report_",
        "kind": "rpee",
        "max_slots": 3,
    },
    "allinone": {
        # Same portal software as rechargepee.co.in (Live Recharge Report).
        "label": "All In One Payment",
        "base_url": "https://www.allinonepaymentsolution.com",
        "env_prefix": "ALLINONE",
        "folder": "AllInOne_Reports",
        "output_prefix": "AllInOne_Recharge_Report_",
        "kind": "rpee",
        "max_slots": 1,
    },
    "allbills": {
        "label": "AllBills",
        "base_url": "https://allbills.in",
        "env_prefix": "ALLBILLS",
        "folder": "AllBills_Reports",
        "output_prefix": "AllBills_Orders_",
        "kind": "allbills",
        "max_slots": 4,
    },
    "newbansal": {
        # Same portal software as rrrecharge.org (ApplicationUser login, Top = ALL).
        "label": "New Bansal Recharge",
        "base_url": "https://newbansalrecharge.com",
        "env_prefix": "NEWBANSAL",
        "folder": "NewBansal_Reports",
        "output_prefix": "NewBansal_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
        "separate_workbooks": True,  # one workbook per ID, not combined
    },
    "marvalpay": {
        # Same portal software as rrrecharge.org / New Bansal. Runs in your normal
        # Chrome session (not a fresh one) so the site sees a familiar browser.
        "label": "Marvalpay",
        "base_url": "https://marvalpay.in",
        "env_prefix": "MARVALPAY",
        "folder": "Marvalpay_Reports",
        "output_prefix": "Marvalpay_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 2,
        "shared_session": True,
    },
    "mrecharge": {
        # Same portal software as rrrecharge.org / Marvalpay (ApplicationUser login,
        # Security warning closed with X only, User Report > Recharge Report).
        "label": "MRecharge",
        "base_url": "https://mrecharge.live",
        "env_prefix": "MRECHARGE",
        "folder": "MRecharge_Reports",
        "output_prefix": "MRecharge_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
        "shared_session": True,
    },
    "prorecharge": {
        # Same portal software as rrrecharge.org / Marvalpay / MRecharge (ApplicationUser
        # login, User Report > Recharge Report; Balance from User Report > User Ledger).
        "label": "ProRecharge",
        "base_url": "https://www.prorecharge.in",
        "env_prefix": "PRORECHARGE",
        "folder": "ProRecharge_Reports",
        "output_prefix": "ProRecharge_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
        "shared_session": True,
    },
    "ambika": {
        # Same portal software as rrrecharge.org / Marvalpay; advert pop-up on the
        # login page and Security warning after login are closed with X only.
        "label": "Ambika",
        "base_url": "https://ambikamultiservices.com",
        "env_prefix": "AMBIKA",
        "folder": "Ambika_Reports",
        "output_prefix": "Ambika_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
        "shared_session": True,
        # Login asks for an emailed OTP (same box as Recharge Exchange): read from Gmail.
        # AMBIKA_OTP_SEARCH in .env can change the Gmail search words.
        "otp_gmail_search": "ambika",
    },
    "brother": {
        # brothersgroup.live: same portal software as rrrecharge.org / Marvalpay
        # (ApplicationUser login, User Report > Recharge Report, Top, dates, Search, Excel).
        "label": "Brother Group",
        "base_url": "https://brothersgroup.live",
        "env_prefix": "BROTHER",
        "folder": "BrotherGroup_Reports",
        "output_prefix": "BrotherGroup_Recharge_Report_",
        "kind": "rr_report",
        "max_slots": 1,
        "shared_session": True,
    },
    "kai": {
        "label": "KaiRecharge",
        "base_url": "https://kairecharge.in",
        "env_prefix": "KAI",
        "folder": "KaiRecharge_Reports",
        "output_prefix": "KaiRecharge_Recharge_Report_",
        "kind": "kai",
        "max_slots": 1,
        # A fresh bot session is signed out by the site seconds after login,
        # so use the bot Chrome's own profile (keeps KAI's stored sign-in data).
        "shared_session": True,
    },
    "rdp": {
        "label": "RDP Recharge",
        "base_url": "https://rdprecharge.com",
        "env_prefix": "RDP",
        "folder": "RDP_Reports",
        "output_prefix": "RDP_Recharge_Report_",
        "kind": "rdp",
        "max_slots": 2,  # two IDs, combined into one workbook
    },
    "rex": {
        # Login sends an OTP by email and checks IP + location. Runs in your normal
        # Chrome with its real location (the office location override is refused);
        # before each ID the site's own cookies are cleared so IDs never mix.
        "label": "Recharge Exchange",
        "base_url": "https://rechargeexchange.com",
        "env_prefix": "REX",
        "folder": "RechargeExchange_Reports",
        "output_prefix": "RechargeExchange_Purchase_Report_",
        "kind": "rex",
        "max_slots": 3,  # combined into one workbook
        "shared_session": True,
        "real_location": True,
    },
    "rpay": {
        "label": "RechargePayAPI",
        "base_url": "http://rechargepayapi.in",
        "env_prefix": "RPAY",
        "folder": "RechargePayAPI_Reports",
        "output_prefix": "RechargePayAPI_Recharge_Report_",
        "kind": "rpay",
        "max_slots": 1,
        # http-only site: a fresh bot session is blocked (ERR_BLOCKED_BY_CLIENT)
        # and location can't be shared on http, so use your normal Chrome.
        "shared_session": True,
        "real_location": True,
    },
    "jri": {
        # corpuser.justrechargeit.com: Transactions (status Success) > Export, then
        # Corporate Card (Withdrawals) > Export. Two centralized files.
        "label": "JRI",
        "base_url": "https://corpuser.justrechargeit.com",
        "env_prefix": "JRI",
        "folder": "JRI_Reports",
        "output_prefix": "JRI_Transactions_",
        "kind": "jri",
        "max_slots": 2,
    },
    "o2pay": {
        "label": "O2Pay",
        "base_url": "https://o2pay.in",
        "env_prefix": "O2PAY",
        "folder": "O2Pay_Reports",
        "output_prefix": "O2Pay_Transaction_Report_",
        "kind": "o2pay",
        "max_slots": 1,
        "month_first_dates": True,  # site writes 12/06/2026 for 6 Dec
    },
}
# Portal software families and their pages.
KIND_PAGES = {
    # Kohinoor / A2Z: Reports > Transaction History Details
    "ledger": {"login": "/Login", "home": "/MyAccount", "report": "/Common/ActivePurchasesLedger_old"},
    # InstantRecharge24: Recharge Report > Search Requests
    "recharge_search": {"login": "/ReCharge/LoginForm.aspx", "home": "/ReCharge/Dealer/DashBoard.aspx",
                        "report": "/ReCharge/Dealer/RechargeSearch.aspx"},
    # rrrecharge.org: User Report > Recharge Report
    "rr_report": {"login": "/Login", "home": "/APIUser", "report": "/RechargeReport"},
    # nexoradigitel.com: Reports > Transaction History (recharge history)
    "nexora": {"login": "/login", "home": "/dashboard/user", "report": "/dashboard/user/recharge/history"},
    # rechargepee.co.in: Reports > Recharge Report (Live Recharge Report)
    "rpee": {"login": "/login", "home": "/user/dashboard", "report": "/reports/recharge_report"},
    # kairecharge.in: Report > Recharge Report; Export Type EXCEL + SEARCH downloads the sheet
    "kai": {"login": "/login", "home": "/Dashboard", "report": "/Recharge"},
    # o2pay.in: Reports > Transaction Report; dates then Export (no Search)
    "o2pay": {"login": "/home/login", "home": "/Dashboard", "report": "/Report/GetProjects"},
    # rdprecharge.com: Reports > Recharge Reports > New-Recharge Report; Show/Hide, dates, Search, Export
    "rdp": {"login": "/Account/Index", "home": "/home/index", "report": "/RechargeReport/Recharge2"},
    # rechargeexchange.com: Downloads CSV > Purchase Report; one date, Download
    "rex": {"login": "/", "home": "/User/Dashboard/Home", "report": "/User/Report/PurchaseReport"},
    # rechargepayapi.in: Report > Recharge Report; Days = Custom, dates, Search, Excel icon
    "rpay": {"login": "/", "home": "/", "report": "/"},
    # corpuser.justrechargeit.com: one-page app; Transactions and Corporate Card from the side menu
    "jri": {"login": "/Corporate/Login", "home": "/#Dashboard/Landing", "report": "/#Transactions/Landing"},
    # allbills.in: Reports > Orders (sign-in is a pop-up on the home page)
    "allbills": {"login": "/", "home": "/", "report": "/reports/my-recent-orders"},
}
CHROME_CDP = "http://127.0.0.1:9222"
# Portal downloads are worked on here (Windows temp), never on the Desktop.
RAW_ROOT = Path(tempfile.gettempdir()) / "RupeeBiz_API_downloads"
# Portals that ask for an OTP on a device they don't know (YePe, Rechargepee,
# GoyalPay...): each ID's sign-in cookies are kept here between runs, so the
# portal remembers this PC like a normal browser does. Same place as the bot
# Chrome profile; never inside the project folder.
REMEMBER_KINDS = {"rpee"}
SESSION_STORE = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "RupeeBiz" / "portal-sessions"


def session_file(account):
    return SESSION_STORE / f"{PORTAL_KEY}_{safe_file_name(account['name'])}.json"


def save_portal_session(context, account):
    """Keep this ID's cookies so the next run is not treated as a new device."""
    if KIND not in REMEMBER_KINDS:
        return
    try:
        SESSION_STORE.mkdir(parents=True, exist_ok=True)
        context.storage_state(path=str(session_file(account)))
    except Exception as error:  # never fail a download over this
        print(f"Could not keep the {LABEL} sign-in for next time: {error}")
# Same office location as the MROBO and RealRobo bots.
LATITUDE = 19.1579
LONGITUDE = 72.9935
LOCATION_ACCURACY = 50
MAX_ACCOUNT_SLOTS = 1


def use_portal(key):
    """Point the module at one portal. Called by each entry script."""
    global PORTAL_KEY, LABEL, BASE_URL, LOGIN_URL, REPORT_URL, ENV_PREFIX
    global BASE_FOLDER, DEBUG_FOLDER, OUTPUT_PREFIX, KIND, HOME_URL, MAX_ACCOUNT_SLOTS, SEPARATE_WORKBOOKS
    global SHARED_SESSION, MONTH_FIRST_DATES, REAL_LOCATION, SEARCH_WAIT_SECONDS, EXPORT_WAIT_SECONDS
    if key not in PORTALS:
        raise ValueError(f"Unknown API portal: {key}. Choose one of: {', '.join(PORTALS)}")
    portal = PORTALS[key]
    PORTAL_KEY = key
    LABEL = portal["label"]
    BASE_URL = portal["base_url"]
    KIND = portal.get("kind", "ledger")
    pages = KIND_PAGES[KIND]
    LOGIN_URL = BASE_URL + pages["login"]
    HOME_URL = BASE_URL + pages["home"]
    REPORT_URL = BASE_URL + pages["report"]
    MAX_ACCOUNT_SLOTS = portal.get("max_slots", 1)
    ENV_PREFIX = portal["env_prefix"]
    # Nothing per API on the Desktop: downloads are worked on in Windows' temp
    # folder and only the day's workbook (Z:\1. Reports\<year>\<MM.Month>\API\API <date>.xlsx) is kept.
    # Problem screenshots, when a download fails, go to Automation/.runtime/api-debug,
    # so the API folder holds nothing but the day's workbooks.
    BASE_FOLDER = RAW_ROOT / key
    DEBUG_FOLDER = Path(__file__).resolve().parents[3] / ".runtime" / "api-debug"
    OUTPUT_PREFIX = portal["output_prefix"]
    SEPARATE_WORKBOOKS = portal.get("separate_workbooks", False)
    SHARED_SESSION = portal.get("shared_session", False)
    REAL_LOCATION = portal.get("real_location", False)
    MONTH_FIRST_DATES = portal.get("month_first_dates", False)
    # How long Search may take to show results, and Export to send the file.
    SEARCH_WAIT_SECONDS = portal.get("search_wait_seconds", 60)
    EXPORT_WAIT_SECONDS = portal.get("export_wait_seconds", 120)


use_portal(os.getenv("RUPEEBIZ_API_PORTAL", "kohinoor"))
PORTAL_DATE_FORMAT = "%d-%m-%Y"
SEARCH_WAIT_SECONDS = 60    # set per portal by use_portal()
EXPORT_WAIT_SECONDS = 120

ENV_FILE = Path(__file__).resolve().parents[1] / ".env"
load_dotenv(ENV_FILE, override=True)

# Columns that hold identifiers or phone numbers: always kept as text so
# leading zeroes and 19-digit IDs are never rounded by Excel.
TEXT_COLUMNS = re.compile(
    r"^(reqid|req\s*id|apirefid|api\s*ref\s*id|mn|mobile|mobile\s*no\.?|op\.?\s*txn|"
    r"number|mobile\s*number|customer\s*number|account\s*number|operator\s*ref.*|utr|"
    r".*order\s*no\.?|reference|payid|rec\s*id|user\s*req\s*id|op\s*_?txn\s*id|customer\s*no\.?|"
    r"operator\s*txn.*|txn\s*id|transaction\s*id|ref.*|.*\bid|"
    r"request\s*id|trans\s*id|client\s*txid|client\s*txn\s*id|recharge\s*id|"
    r"account\s*no|api\s*request\s*id|live\s*id)$",
    re.I,
)
# Columns holding rupee amounts: converted to numbers.
AMOUNT_COLUMNS = re.compile(
    r"^(amt|amount|yourcost|your\s*cost|balance|commission|surcharge|"
    r"openingbal|closingbalance|cost|opening\s*bal(ance)?|closing\s*bal(ance)?|"
    r"direct\s*surcharge|incentive|tds|gst|opening|closing|debit|credit|comm|"
    r"paid|discount|before\s*bal(ance)?|after\s*bal(ance)?|earn|op_?\s*bal|cl_?\s*bal|db_?\s*amt|"
    r"txn\.?\s*amt\.?|txn\s*amount|transaction\s*amount|charges?|margin|total\s*amount|tot\.?\s*amt\.?|"
    r"net\s*amount|net\s*amt|recharge\s*amount|bill\s*amount|profit|fees?|deduction|deducted|cashback|"
    r"total\s*txn\s*amount|total\s*txn\s*cost|txn\s*cost)$",
    re.I,
)
TIMESTAMP_COLUMNS = re.compile(r"^(timestamp|date|date\s*/?\s*time|date\s*&\s*time|datetime|txn\s*date|request\s*date|update\s*on|rec\s*date|request\s*on|time)(\s*\(ist\))?$", re.I)  # Nexora: "Date (IST)" / "Time (IST)"
TIMESTAMP_FORMATS = (
    "%d-%m-%Y %H:%M:%S",
    "%d-%m-%Y %H:%M",
    "%d-%m-%Y",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d",
    "%d-%b-%Y %I:%M:%S %p",
    "%d-%b-%Y %I:%M %p",
    "%d-%b-%Y %H:%M:%S",
    "%d-%b-%Y",
    "%d %b %Y %I:%M:%S %p",
    "%d %b %Y %I:%M %p",
    "%d %b %Y %H:%M:%S",
    "%d %b %Y %H:%M",
    "%d %b %Y",
    "%d %b %y %I:%M:%S %p",
    "%d %b %y %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S",
    "%d/%m/%Y %I:%M:%S %p",
    "%m/%d/%Y %I:%M:%S %p",
    "%m/%d/%Y %H:%M:%S",
)


def requested_dates():
    """Dates come from the hub (RUPEEBIZ_REPORT_DATE_FROM/TO); default today."""
    today = date.today().isoformat()
    raw_from = (os.getenv("RUPEEBIZ_REPORT_DATE_FROM") or os.getenv("RUPEEBIZ_REPORT_DATE") or today).strip()
    raw_to = (os.getenv("RUPEEBIZ_REPORT_DATE_TO") or raw_from).strip()
    date_from = datetime.strptime(raw_from, "%Y-%m-%d").date()
    date_to = datetime.strptime(raw_to, "%Y-%m-%d").date()
    if date_from > date_to:
        raise RuntimeError("From date must be on or before To date.")
    return date_from, date_to


def _api_names(environ=None):
    """'A2Z_01' -> 'NE Airtel A2Z SB Multi': the API names shown in Settings
    (provider_credentials.py). Files and folders are named after them."""
    try:
        root = str(Path(__file__).resolve().parents[3])
        if root not in _sys.path:
            _sys.path.append(root)
        from provider_credentials import api_portal_slots
        # Includes IDs added in Settings (APIS_NN_SLOT / APIS_NN_NAME in .env).
        return {prefix: name for name, prefix in api_portal_slots(os.environ if environ is None else environ).values()}
    except Exception:
        return {}


def _slot_numbers(environ):
    """The portal's own IDs, plus any ID added for it in Settings (APIS_NN_SLOT)."""
    numbers = set(range(1, MAX_ACCOUNT_SLOTS + 1))
    for key, value in environ.items():
        match = re.fullmatch(r"APIS_\d{2}_SLOT", key or "")
        slot = re.fullmatch(rf"{re.escape(ENV_PREFIX)}_(\d{{2}})", (value or "").strip().upper())
        if match and slot and (environ.get(key.replace("_SLOT", "_NAME")) or "").strip():
            numbers.add(int(slot.group(1)))
    return sorted(numbers)


def _inactive_slots(environ):
    """IDs moved to the Archive (or deleted) in Settings are not downloaded."""
    try:
        root = str(Path(__file__).resolve().parents[3])
        if root not in _sys.path:
            _sys.path.append(root)
        from provider_credentials import inactive_api_slots
        return inactive_api_slots(environ)
    except Exception:
        return set()


def load_accounts(environ=None):
    environ = os.environ if environ is None else environ
    # The hub can ask for one ID only (RUPEEBIZ_API_ACCOUNT=02): its own button.
    only = (environ.get("RUPEEBIZ_API_ACCOUNT") or "").strip()
    accounts, skipped = [], []
    archived = _inactive_slots(environ)
    for number in _slot_numbers(environ):
        account_id = f"{number:02d}"
        if only and account_id != only:
            continue
        if f"{ENV_PREFIX}_{account_id}" in archived:
            if only:
                raise RuntimeError(f"{LABEL} Account_{only} is Inactive or in the Archive. Make it Active on the APIs page (or restore it in Settings) first.")
            print(f"Skipped {LABEL} Account_{account_id}: it is Inactive or in the Archive.")
            continue
        username = (environ.get(f"{ENV_PREFIX}_{account_id}_USERNAME") or "").strip()
        password = (environ.get(f"{ENV_PREFIX}_{account_id}_PASSWORD") or "").strip()
        if not username and not password:
            skipped.append(account_id)
            continue
        if not username or not password:
            raise RuntimeError(f"{LABEL} Account_{account_id} needs both a username and password.")
        api_name = _api_names(environ).get(f"{ENV_PREFIX}_{account_id}") or username
        accounts.append({"name": f"Account_{account_id}", "username": username, "password": password,
                         "api_name": api_name})
    if only and not accounts:
        raise RuntimeError(f"{LABEL} Account_{only} has no username and password saved in Settings > Provider Credentials.")
    if skipped:
        print(f"Skipped {LABEL} account slots with no credentials:", ", ".join(skipped))
    LOADED_ACCOUNTS[:] = accounts
    return accounts


# =========================================================
# Value conversion (pure functions, covered by tests)
# =========================================================
def parse_amount(value):
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    if not text:
        return None
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1]
    cleaned = re.sub(r"(?i)\b(?:INR|RS\.?)\b", "", text)
    cleaned = cleaned.replace("₹", "").replace(" ", "").replace(" ", "").replace(",", "")
    # "3.88(1.95%)" -> 3.88 (the rupee amount; the percentage is dropped)
    cleaned = re.sub(r"\([^()]*%\)$", "", cleaned)
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", cleaned):
        return str(value).strip()
    number = float(cleaned) if "." in cleaned else int(cleaned)
    return -number if negative else number


def as_number_if_safe(value):
    """Any other column: numeric-looking text becomes a number when it is safe.
    Whole numbers up to 15 digits with no leading zero, and decimals like
    2.2685 or -21.40 (with an optional rupee sign). Leading-zero values,
    longer IDs, times like 23:23:25 and mixed text stay as text."""
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not text:
        return None
    cleaned = re.sub(r"^(?:₹|Rs\.?|INR)\s*", "", text, flags=re.I)
    if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{2,3})+(?:\.\d+)?", cleaned):
        cleaned = cleaned.replace(",", "")  # 1,23,456.78 grouping
    if re.fullmatch(r"[+-]?(?:0|[1-9]\d{0,14})", cleaned):
        return int(cleaned)
    match = re.fullmatch(r"[+-]?(0|[1-9]\d*)\.(\d+)", cleaned)
    if match and len(match.group(1)) + len(match.group(2)) <= 15:
        return float(cleaned)
    return text


def as_identifier(value):
    """Numeric-looking IDs become numbers (no leading zero), as Ritesh asked,
    even long ones like reqid / apirefid (19 digits): Excel keeps only the
    first 15 digits of those. Mixed values like 189588632_NAME stay text."""
    text = as_identifier_text(value)
    if text is not None and re.fullmatch(r"[1-9]\d*", text):
        return int(text)
    return text


def as_identifier_text(value):
    """Keep IDs exactly as text. Integers from Excel are safe only below 2**53."""
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value)
    text = str(value).strip()
    return text or None


def parse_timestamp(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    raw = str(value or "").strip()
    text = re.sub(r"\s+", " ", raw)
    if not text:
        return None
    candidates = [text]
    # Some portals add milliseconds: "07 Dec 2026 02:24:33:537 PM".
    no_ms = re.sub(r"(\d{1,2}:\d{2}:\d{2})[:.]\d{1,3}\b", r"\1", text)
    if no_ms != text:
        candidates.append(no_ms)
    first_line = raw.splitlines()[0].strip() if "\n" in raw else ""
    if first_line:
        candidates.append(re.sub(r"\s+", " ", first_line))
    found = re.match(r"\d{1,2}-\d{1,2}-\d{4} \d{1,2}:\d{2}:\d{2}", text)
    if found:
        candidates.append(found.group(0))
    formats = TIMESTAMP_FORMATS
    if MONTH_FIRST_DATES:
        # US-style portals: read 12/06/2026 as 6 Dec, not 12 Jun.
        formats = tuple(f.replace("%d/%m/%Y", "%m/%d/%Y").replace("%d-%m-%Y", "%m-%d-%Y") for f in TIMESTAMP_FORMATS)
        formats = ("%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %I:%M %p") + formats
    for candidate in candidates:
        for fmt in formats:
            try:
                return datetime.strptime(candidate, fmt)
            except ValueError:
                continue
    return None


def column_kind(header):
    name = re.sub(r"\s+", " ", str(header or "")).strip()
    if name.lower() in {"s#", "s.no", "s no", "sr no", "sr. no.", "sno"}:
        return "serial"
    if TIMESTAMP_COLUMNS.match(name):
        return "timestamp"
    if AMOUNT_COLUMNS.match(name):
        return "amount"
    if TEXT_COLUMNS.match(name):
        return "text"
    return "other"


def convert_value(kind, value):
    if kind == "timestamp":
        parsed = parse_timestamp(value)
        return parsed if parsed is not None else value
    if kind == "amount":
        return parse_amount(value)
    if kind == "text":
        return as_identifier(value)
    if kind == "serial":
        number = parse_amount(value)
        return int(number) if isinstance(number, float) and number.is_integer() else number
    # Every other column: convert to a number when it is safe to do so.
    return as_number_if_safe(value)


# =========================================================
# Reading the portal export
# =========================================================
def _looks_like_html(file_path):
    """Many ASP.NET portals send an HTML table saved with an .xls name."""
    with open(file_path, "rb") as handle:
        head = handle.read(2048).lstrip().lower()
    return head.startswith((b"<", b"\xef\xbb\xbf<")) or b"<table" in head


def _read_html_table(file_path):
    from html.parser import HTMLParser

    class TableParser(HTMLParser):
        def __init__(self):
            super().__init__()
            self.rows, self.row, self.cell = [], None, None

        def handle_starttag(self, tag, attrs):
            if tag == "tr":
                self.row = []
            elif tag in ("td", "th") and self.row is not None:
                self.cell = []
            elif tag == "br" and self.cell is not None:
                self.cell.append(" ")

        def handle_endtag(self, tag):
            if tag in ("td", "th") and self.cell is not None and self.row is not None:
                self.row.append(re.sub(r"\s+", " ", "".join(self.cell)).strip())
                self.cell = None
            elif tag == "tr" and self.row is not None:
                self.rows.append(self.row)
                self.row = None

        def handle_data(self, data):
            if self.cell is not None:
                self.cell.append(data)

    raw = Path(file_path).read_bytes()
    text = None
    for encoding in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            text = raw.decode(encoding)
            if "<" in text:
                break
        except UnicodeDecodeError:
            continue
    parser = TableParser()
    parser.feed(text or "")
    return parser.rows


def read_export(file_path):
    """Return (headers, rows) from the portal file (XLSX or CSV)."""
    file_path = Path(file_path)
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        try:
            with open(file_path, "r", newline="", encoding="utf-8-sig") as handle:
                raw_rows = [row for row in csv.reader(handle)]
        except UnicodeDecodeError:
            with open(file_path, "r", newline="", encoding="cp1252", errors="replace") as handle:
                raw_rows = [row for row in csv.reader(handle)]
    elif suffix in {".xlsx", ".xlsm"} and not _looks_like_html(file_path):
        book = load_workbook(file_path, read_only=True, data_only=True)
        try:
            raw_rows = [list(row) for row in book.active.iter_rows(values_only=True)]
        finally:
            book.close()
    elif _looks_like_html(file_path):
        raw_rows = _read_html_table(file_path)
    elif suffix == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(file_path))
        sheet = book.sheet_by_index(0)
        raw_rows = [sheet.row_values(i) for i in range(sheet.nrows)]
    else:
        raise ValueError(f"Unsupported {LABEL} export format: {suffix or 'no extension'}")

    header_index = None
    for index, row in enumerate(raw_rows[:30]):
        cells = [str(value).strip().lower() for value in row if value is not None and str(value).strip()]
        if len(cells) >= 3 and any(cell in {"reqid", "timestamp", "apirefid", "status", "requestid", "mobileno",
                                            "transactionid", "accountno"} for cell in cells):
            header_index = index
            break
    if header_index is None:
        for index, row in enumerate(raw_rows[:30]):
            if sum(1 for value in row if value is not None and str(value).strip()) >= 3:
                header_index = index
                break
    if header_index is None:
        return [], []

    headers = [str(value).strip() if value is not None else "" for value in raw_rows[header_index]]
    while headers and not headers[-1]:
        headers.pop()
    rows = []
    for raw in raw_rows[header_index + 1:]:
        if not any(value is not None and str(value).strip() for value in raw):
            continue
        rows.append([raw[i] if i < len(raw) else None for i in range(len(headers))])
    return headers, rows


def build_workbook(raw_file, id_name, requested_from, requested_to, output_folder=None):
    """One account. Returns (path, row_count, data_from, data_to)."""
    return build_combined_workbook([(raw_file, id_name)], requested_from, requested_to, output_folder)


def build_combined_workbook(items, requested_from, requested_to, output_folder=None, name_part="", centralized=True,
                            report=None):
    """Write one workbook for this portal from every account's file.
    items: [(raw_file, id_name), ...]. ID Name is always the first column."""
    headers = []
    loaded = []
    for raw_file, id_name in items:
        file_headers, file_rows = read_export(raw_file)
        for heading in file_headers:
            if heading not in headers:
                headers.append(heading)
        loaded.append((id_name, file_headers, file_rows))
    kinds = [column_kind(header) for header in headers]

    converted = []  # (id_name, values)
    stamps = []
    for id_name, file_headers, file_rows in loaded:
        positions = {heading: index for index, heading in enumerate(file_headers)}
        for raw in file_rows:
            values = []
            for heading, kind in zip(headers, kinds):
                index = positions.get(heading)
                values.append(convert_value(kind, raw[index] if index is not None and index < len(raw) else None))
            for kind, value in zip(kinds, values):
                if kind == "timestamp" and isinstance(value, datetime):
                    stamps.append(value)
                    break
            converted.append((id_name, values))
    id_names = [id_name for _, id_name in items]
    raw_names = [Path(raw_file).name for raw_file, _ in items]

    if stamps:
        data_from, data_to = min(stamps).date(), max(stamps).date()
    else:
        data_from = data_to = None

    book = Workbook()
    sheet = book.active
    sheet.title = "Transactions"
    output_headers = ["ID Name"] + headers
    sheet.append(output_headers)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = [len(str(header)) for header in output_headers]
    # Count rows ourselves: sheet.max_row rescans every cell and made big
    # exports (30,000+ rows) take minutes.
    row_number = 1
    for id_name, values in converted:
        id_value = as_identifier(id_name)
        sheet.append([id_value] + values)
        row_number += 1
        for column_index, (kind, value) in enumerate(zip(["text"] + kinds, [id_value] + values), start=1):
            cell = sheet.cell(row=row_number, column=column_index)
            if kind == "text" and isinstance(value, str):
                cell.number_format = "@"
            elif kind in ("text", "serial") and isinstance(value, int):
                cell.number_format = "0"
            elif isinstance(value, datetime):
                cell.number_format = "dd-mm-yyyy hh:mm:ss"
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                # Integers in non-amount columns are IDs/counts: show them plainly.
                if kind == "other" and isinstance(value, int):
                    cell.number_format = "0"
                else:
                    cell.number_format = "0.00##"  # no thousands commas
            shown = value.strftime("%d-%m-%Y %H:%M:%S") if isinstance(value, datetime) else str(value or "")
            widths[column_index - 1] = max(widths[column_index - 1], len(shown))

    sheet.freeze_panes = "A2"
    if converted:
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(output_headers))}{sheet.max_row}"
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = min(max(width + 2, 10), 40)

    info = book.create_sheet("Run Info")
    info.append(["Field", "Value"])
    info.append(["ID Name", ", ".join(str(name) for name in id_names)])
    info.append(["Requested from", requested_from.strftime("%d %b %Y")])
    info.append(["Requested to", requested_to.strftime("%d %b %Y")])
    info.append(["Data from", data_from.strftime("%d %b %Y") if data_from else "No dated rows"])
    info.append(["Data to", data_to.strftime("%d %b %Y") if data_to else "No dated rows"])
    info.append(["Rows", len(converted)])
    info.append(["Source file", ", ".join(raw_names)])
    info.append(["Created", datetime.now().strftime("%d %b %Y %H:%M:%S")])
    info.column_dimensions["A"].width = 18
    info.column_dimensions["B"].width = 45

    output_folder = Path(output_folder or BASE_FOLDER)
    output_folder.mkdir(parents=True, exist_ok=True)
    # Named after the date you asked for: Centralized <Portal> 06-12-2026.xlsx
    # (the dates actually found in the data are on the Run Info sheet).
    report = report or f"{LABEL} {name_part}".strip()
    if centralized:
        output = output_folder / centralized_name(report, requested_from, requested_to)
    else:
        # One ID's own file: <Portal> <ID name> 06-12-2026.xlsx (no "Centralized").
        output = output_folder / f"{report} {date_label(requested_from, requested_to)}.xlsx"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    temporary = output_folder / f".{output.stem}_{stamp}.tmp.xlsx"
    book.save(temporary)
    try:
        os.replace(temporary, output)
    except PermissionError:
        output = output.with_name(f"{output.stem}_{stamp}{output.suffix}")
        os.replace(temporary, output)
        print("Workbook was open in Excel; saved a timestamped copy instead.")
    return output, len(converted), data_from, data_to


# =========================================================
# One workbook for the day: Z:\1. Reports\<year>\<MM.Month>\API\API <date>.xlsx, one sheet per API ID
# =========================================================
# Sheet order and names (Excel allows at most 31 characters in a sheet name).
API_SHEET_ORDER = [
    "Roam Airtels Allbill Vendolite New_55", "Roam VI Allbill Hado_1213", "Roam Jio Allbill Vendolite New_22",
    "Roam All Allbill Ligiotec_9513", "Roam All Rech I Erech", "Roam All Rech II Erech", "Roam All Rech III Erech",
    "Roam VI Ambika", "UPE Airtel Goyal Multi", "UPE Airtel Brothers SP CO", "PB Airtel Instant Ridhi",
    "DMR Instantpay", "Roam VI Friends MJ", "MU Airtel Kohinoor Kalyani", "Roam Jio AOP SR Comm New",
    "Roam All Digitalbiz Teknova Services", "Roam All O2pay", "Roam Airtel EZYTM",
    "Roam Airtel Nexora Livelong Digital New", "Roam All Ye-Pe New", "Roam All RDP Pakhi New",
    "Roam All RDP Pakhi New II", "UPW Airtel YTC Shri Ram", "ROAM Jio R C Recharge New", "Roam BSNL R C Recharge",
    "UPW Jio Unique Corp", "Roam Jio Speed Kumbeshwar", "Utility Kothari Rpay New", "Roam All Mrecharge Manchanda",
    "Roam All KAI", "NE Airtel A2Z SB Multi", "Roam All Bansal", "Roam All Rechargepee Zaman Telecom",
    "Roam Airtel Rechargepee AXOM_922", "PB Airtel RRR", "Roam All Marval Nixo New", "Utility Marval Nixo New",
    "ROAM All Rechargepay Swamiraj", "Roam All RPAY", "Roam All JRI", "Roam All JRI New", "BH Airtel GlobalPE",
]
# The day's workbook lives on Z:, in the month of the From date:
#   Z:\1. Reports\<year>\<MM>.<Month>\API\API <date>.xlsx  (see provider_folders.py)
# Tests set API_MASTER_FOLDER to a temp folder; None means "use the Z: month folder".
API_MASTER_FOLDER = None


def sheet_title(name):
    """A valid Excel sheet name: no []:*?/\\ and at most 31 characters."""
    return re.sub(r"[\[\]:*?/\\]", " ", str(name)).strip()[:31].strip() or "Sheet"


def _find_sheet(book, title):
    """The sheet called <title>, also when an older run saved it with a trailing space."""
    for name in book.sheetnames:
        if name.strip() == title:
            return name
    return None


def api_master_path(date_from, date_to):
    """Z:\\1. Reports\\2026\\12.December\\API\\API 07-12-2026.xlsx. Stops with a clear
    error if Z: is missing or not writable: nothing is saved elsewhere."""
    folder = Path(API_MASTER_FOLDER) if API_MASTER_FOLDER else api_folder(date_from)
    return folder / f"API {date_label(date_from, date_to)}.xlsx"


def _master_lock(path, wait_seconds=600):
    """Several APIs can finish at once; only one writes the day's workbook at a time."""
    RAW_ROOT.mkdir(parents=True, exist_ok=True)
    lock = RAW_ROOT / f"{path.name}.lock"  # kept out of the API folder
    deadline = time.time() + wait_seconds
    while True:
        try:
            handle = os.open(str(lock), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(handle)
            return lock
        except FileExistsError:
            try:
                if time.time() - lock.stat().st_mtime > 900:  # left behind by a crashed run
                    lock.unlink()
                    continue
            except OSError:
                pass
            if time.time() > deadline:
                raise RuntimeError(f"The day's API workbook stayed busy for {wait_seconds // 60} minutes.")
            time.sleep(1)


def hide_number_as_text_warnings(xlsx_path):
    """Long IDs (reqid, apirefid: 19 digits) stay text so no digit is lost, but
    Excel then marks them with a green 'number stored as text' triangle. Tell
    Excel to ignore that warning on every sheet (the values do not change)."""
    import shutil
    import zipfile
    xlsx_path = Path(xlsx_path)
    rule = '<ignoredErrors><ignoredError sqref="A1:XFD1048576" numberStoredAsText="1"/></ignoredErrors>'
    temporary = RAW_ROOT / f"{xlsx_path.stem}_ignore.tmp.xlsx"
    RAW_ROOT.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(xlsx_path) as source, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                if "<ignoredErrors" not in text:
                    # ignoredErrors must come before these parts of a sheet.
                    positions = [text.find(tag) for tag in ("<smartTags", "<drawing", "<legacyDrawing", "<picture",
                                                             "<oleObjects", "<controls", "<webPublishItems",
                                                             "<tableParts", "<extLst", "</worksheet>")]
                    at = min(position for position in positions if position >= 0)
                    text = text[:at] + rule + text[at:]
                data = text.encode("utf-8")
            target.writestr(item, data)
    shutil.move(str(temporary), str(xlsx_path))


class WorkbookOpenInExcel(RuntimeError):
    """API <date>.xlsx is open in Excel, so Windows will not let it be replaced."""


def _pending_folder(master_path):
    # Sheets waiting for Excel to close the day's workbook (Windows' temp folder).
    return RAW_ROOT / "pending" / master_path.stem


def _pending_items(master_path):
    import json
    folder = _pending_folder(master_path)
    items = []
    for info in sorted(folder.glob("*.json")) if folder.exists() else []:
        try:
            data = json.loads(info.read_text(encoding="utf-8"))
            if "summary" in data:  # one ID's Balance Summary row, no sheet file
                items.append((BALANCE_SUMMARY_SHEET, data["summary"], None, info))
                continue
            built = info.with_suffix(".xlsx")
            if built.is_file():
                items.append((data["sheet_name"], built, data.get("after"), info))
        except (OSError, ValueError, KeyError):
            continue
    return items


def _keep_pending(master_path, sheet_name, built_file, after):
    import json
    folder = _pending_folder(master_path)
    folder.mkdir(parents=True, exist_ok=True)
    stem = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    shutil.copy2(str(built_file), str(folder / f"{stem}.xlsx"))
    (folder / f"{stem}.json").write_text(json.dumps({"sheet_name": sheet_name, "after": after}), encoding="utf-8")


BALANCE_SUMMARY_SHEET = "Balance"  # was "OCPM" before 15-12-2026
# One row per API with the same columns for every API (Opening, Purchase,
# Margin (Discount), Closing), then every figure the portal's page showed, in
# "All figures". Every API in API_SHEET_ORDER gets its row when the sheet is made.
OCPM_COLUMNS = ["Opening", "Purchase", "Margin (Discount)", "Refund", "Debit", "Commission", "Requested", "Closing"]
BALANCE_SUMMARY_KEYS = ["API Name", "ID Name", "Date", *OCPM_COLUMNS, "Read at"]
ALL_FIGURES_SHEET = "All figures"  # every figure the portal showed, one row per API
ALL_FIGURES_KEYS = ["API Name", "ID Name", "Date", "All figures"]
OCPM_NUMBER_FORMAT = "0.00"  # no thousands commas

# Which heading on each portal's page is which column. Headings are compared in
# lower case with only letters and + / - kept ("OP_Bal" -> "opbal", "Payment (+)" -> "payment+").
# Several headings for one column are added up (Nexora: upfront + normal commission).
OCPM_MAP = {
    # Each column copies one figure from the portal page; a column a portal does not have
    # (as listed in "fetching ocpm.xlsx", column D) is left out here and becomes 0.
    # Ivan - Transaction History Details (Kohinoor, A2Z, Digitalbiz, Friends, YTC): no margin, no debit
    "ledger": {"Opening": ["openingbal"], "Purchase": ["addbalance"], "Refund": ["addoldrefund"],
               "Commission": ["commission"], "Requested": ["totalrecharge"], "Closing": ["closingbalance"]},
    # Ezytm - UserDaybook (RDP): no margin
    "rdp": {"Opening": ["opbal"], "Purchase": ["wramt"], "Debit": ["dbamt"], "Commission": ["cmamt"],
            "Requested": ["rcamt"], "Closing": ["clbal"]},
    # ERC - Purchase Daybook (Erech): no commission
    "rex": {"Opening": ["opening"], "Purchase": ["topup"], "Margin (Discount)": ["discount"], "Refund": ["refund"],
            "Requested": ["purchase"], "Closing": ["closing"]},
    # Jri - Business Report: no margin, no request
    "jri": {"Opening": ["openingbalance"], "Purchase": ["paymentcredit"], "Refund": ["refund"],
            "Debit": ["rechargedebit"], "Commission": ["commcredit"], "Closing": ["closingbalance"]},
    # Kai - Ledger: no margin
    "kai": {"Opening": ["opbal", "openingbal"], "Purchase": ["purchase"], "Debit": ["debited"], "Commission": ["comm"],
            "Requested": ["requested"], "Closing": ["clbal", "closingbal", "closing", "closingbalance"]},
    # Nexo - User Daybook: no margin, no request; only the normal sale and the commission
    "nexora": {"Opening": ["opening"], "Purchase": ["purchase"], "Refund": ["refund"], "Debit": ["salenormal"],
               "Commission": ["commission", "upfrontcommission"], "Closing": ["closingbal", "closing"]},
    # Rechargepay - DailyLedger
    "rpay": {"Opening": ["opening"], "Purchase": ["fundtransfer"], "Margin (Discount)": ["commission"], "Refund": ["refund"],
             "Debit": ["debit"], "Commission": ["commission"], "Requested": ["transactions"], "Closing": ["closing"]},
    # O2pay - Reconciliation Report
    "o2pay": {"Opening": ["openingbal"], "Purchase": ["credit"], "Refund": ["trxnrevertamount"], "Debit": ["debit"],
              "Requested": ["trxnamount"], "Closing": ["closingbal"]},
    # Ram - Accounts Ledger (Goyal / Ye-Pe / Rechargepee): no commission
    "rpee": {"Opening": ["openingbalance"], "Purchase": ["payment+"], "Margin (Discount)": ["selfmargin+"], "Refund": ["refund"],
             "Requested": ["success"], "Closing": ["closingbalance", "cosingbalance"]},
    # Siddique - User Ledger (RR, Bansal, Marval, MRecharge, Ambika, Brother): no margin
    "rr_report": {"Opening": ["opening"], "Purchase": ["purchase"], "Refund": ["refunded"], "Debit": ["debited"],
                  "Commission": ["commission"], "Requested": ["requested"], "Closing": ["expected", "closing"]},
    # Self - Account Statement > Daily Report (Instant)
    "recharge_search": {"Opening": ["openingbalance"], "Purchase": ["paymentin+"], "Margin (Discount)": ["commissionpayin+"],
                        "Refund": ["refundin+"], "Commission": ["commissionpayin+"], "Requested": ["recharge-"],
                        "Closing": ["closingbalance"]},
}
OCPM_SUM_ALL = {"nexora"}  # add every listed heading for a column (others: the first one found)


def _ocpm_key(heading):
    return re.sub(r"[^a-z+\-]", "", str(heading or "").lower())


def ocpm_row(pairs, kind=None):
    """[(portal heading, value)] -> the four OCPM columns plus "All figures"."""
    kind = kind or KIND
    mapping = OCPM_MAP.get(kind, OCPM_MAP["ledger"])
    values = {}
    for heading, value in pairs:
        values.setdefault(_ocpm_key(heading), _summary_number(value))
    row = {}
    for column, keys in mapping.items():
        found = [values[key] for key in keys if isinstance(values.get(key), (int, float))]
        if found:
            row[column] = found[0]  # the portal's own figure, never added up
    for column in OCPM_COLUMNS:  # nothing is calculated: a figure the page does not show is 0
        row.setdefault(column, 0)
    row["All figures"] = " | ".join(f"{heading}: {value}" for heading, value in pairs if heading)
    return row


def _keep_pending_summary(master_path, row):
    """Keep one ID's Balance Summary row until the day's workbook is written."""
    import json
    folder = _pending_folder(master_path)
    folder.mkdir(parents=True, exist_ok=True)
    stem = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    (folder / f"{stem}_summary.json").write_text(json.dumps({"summary": row}), encoding="utf-8")


def _summary_number(text):
    """'₹ 1,98,522.18' -> 198522.18 and '₹9,28,708 4142 failed' -> 928708 (the first
    amount in the box); a box with no amount stays text."""
    if isinstance(text, (int, float)):
        return text
    cleaned = re.sub(r"₹|Rs\.?|INR", " ", str(text or ""), flags=re.I)
    found = re.search(r"[+-]?\d[\d,]*(?:\.\d+)?", cleaned)
    if found:
        number = found.group(0).replace(",", "")
        return float(number) if "." in number else int(number)
    return str(text or "").strip()


def _put_summary_row(master, row, sheet_name=BALANCE_SUMMARY_SHEET, keys=None, position=0):
    """Add or replace one API's row (matched by API Name) on an OCPM sheet.
    A sheet written in an older column order is rebuilt in the current order."""
    keys = list(keys or BALANCE_SUMMARY_KEYS)
    existing = _find_sheet(master, sheet_name)
    sheet = master[existing] if existing else None
    old_rows = []
    if sheet is not None:
        old_headers = [cell.value for cell in sheet[1]]
        if [h for h in old_headers if h] != keys:  # older layout: keep the data, rebuild the columns
            for values in sheet.iter_rows(min_row=2, values_only=True):
                old_rows.append({h: v for h, v in zip(old_headers, values) if h})
            index = master.sheetnames.index(existing)
            master.remove(sheet)
            sheet = master.create_sheet(sheet_name, index)
            sheet.append(keys)
            for old in old_rows:
                sheet.append([_ocpm_cell(key, old.get(key)) for key in keys])
    if sheet is None:  # every API listed, in your order, filled in as each one is read
        sheet = master.create_sheet(sheet_name, position)
        sheet.append(keys)
        for name in API_SHEET_ORDER:
            sheet.append([name])
    for column, heading in enumerate(keys, start=1):
        cell = sheet.cell(1, column, heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[get_column_letter(column)].width = max(14, min(len(str(heading)) + 4, 40))
    sheet.column_dimensions["A"].width = 40  # API names
    if "All figures" in keys:
        sheet.column_dimensions[get_column_letter(keys.index("All figures") + 1)].width = 120
    target = None
    wanted = sheet_title(row.get("API Name", "")).casefold()
    for r in range(2, sheet.max_row + 1):
        if sheet_title(sheet.cell(r, 1).value or "").casefold() == wanted:
            target = r
            break
    if target is None:
        target = max(sheet.max_row + 1, 2)
    for column, heading in enumerate(keys, start=1):
        if heading in row:
            sheet.cell(target, column, _ocpm_cell(heading, row[heading]))
    for line in sheet.iter_rows(min_row=2):
        for cell in line:
            if isinstance(cell.value, (int, float)) and keys[cell.column - 1] in OCPM_COLUMNS:
                cell.number_format = OCPM_NUMBER_FORMAT
            elif isinstance(cell.value, (int, float)) and keys[cell.column - 1] == "ID Name":
                cell.number_format = "0"
            elif isinstance(cell.value, (date, datetime)):
                cell.number_format = "dd-mm-yyyy hh:mm" if keys[cell.column - 1] == "Read at" else "dd-mm-yyyy"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(keys))}{sheet.max_row}"


def _ocpm_cell(heading, value):
    """ID numbers as numbers, dates as real dates, amounts as plain numbers."""
    if isinstance(value, str):
        text = value.strip()
        if heading == "ID Name" and re.fullmatch(r"\d{1,15}", text):
            return int(text)
        if heading == "Date" and re.fullmatch(r"\d{2}-\d{2}-\d{4}", text):
            return datetime.strptime(text, "%d-%m-%Y")
        if heading == "Read at" and re.fullmatch(r"\d{2}-\d{2}-\d{4} \d{2}:\d{2}", text):
            return datetime.strptime(text, "%d-%m-%Y %H:%M")
        if heading in OCPM_COLUMNS and re.fullmatch(r"-?[\d,]+(\.\d+)?", text):
            return float(text.replace(",", ""))
    return value


def _copy_sheet(master, sheet_name, built_file, after=None):
    title = sheet_title(sheet_name)
    position = None
    existing = _find_sheet(master, title)
    if existing:
        position = master.sheetnames.index(existing)
        master.remove(master[existing])
    elif after and _find_sheet(master, sheet_title(after)):
        position = master.sheetnames.index(_find_sheet(master, sheet_title(after))) + 1
    target = master.create_sheet(title, position)
    source_book = load_workbook(built_file)
    source = source_book["Transactions"] if "Transactions" in source_book.sheetnames else source_book.active
    for row in source.iter_rows():
        for cell in row:
            new = target.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new.number_format = cell.number_format
                if cell.row == 1:
                    new.font = cell.font.copy()
                    new.fill = cell.fill.copy()
                    new.alignment = cell.alignment.copy()
    for letter, dimension in source.column_dimensions.items():
        target.column_dimensions[letter].width = dimension.width
    target.freeze_panes = "A2"
    if source.auto_filter.ref:
        target.auto_filter.ref = source.auto_filter.ref
    source_book.close()
    return title


def _write_master(master_path, items):
    """Put every (sheet_name, built_file, after) into the day's workbook in one save."""
    if master_path.exists():
        master = load_workbook(master_path)
    else:
        master = Workbook()
        master.remove(master.active)
        for name in API_SHEET_ORDER:  # every API gets its sheet, in your order
            master.create_sheet(sheet_title(name))
    for sheet_name, built_file, after in items:
        if isinstance(built_file, dict):  # a Balance Summary row
            _put_summary_row(master, built_file)
        else:
            _copy_sheet(master, sheet_name, built_file, after)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    # Work file in Windows' temp folder, so nothing half-written shows on the Desktop.
    RAW_ROOT.mkdir(parents=True, exist_ok=True)
    temporary = RAW_ROOT / f"{master_path.stem}_{stamp}.tmp.xlsx"
    master.save(temporary)
    try:
        hide_number_as_text_warnings(temporary)
        try:
            shutil.move(str(temporary), str(master_path))
        except PermissionError as error:
            raise WorkbookOpenInExcel(str(error)) from error
    finally:
        if temporary.exists():
            try:
                temporary.unlink()
            except OSError:
                pass


EXCEL_WAIT_SECONDS = 180


def add_to_api_master(sheet_name, built_file, date_from, date_to, after=None, on_wait=None, wait=True):
    """Copy one ID's Transactions sheet into API <date>.xlsx as the sheet
    <sheet_name>, replacing that sheet if it is already there. Sheets that had
    to wait for Excel earlier are added in the same save.
    If the workbook is open in Excel, wait up to 3 minutes for it to be closed;
    after that the sheet is kept and added by the next API download for that date."""
    master_path = api_master_path(date_from, date_to)
    master_path.parent.mkdir(parents=True, exist_ok=True)
    title = sheet_title(sheet_name)
    deadline = time.time() + (EXCEL_WAIT_SECONDS if wait else 0)
    warned = False
    while True:
        lock = _master_lock(master_path)
        try:
            pending = _pending_items(master_path)
            items = [(name, built, after_name) for name, built, after_name, _ in pending]
            if built_file is not None:
                items.append((sheet_name, built_file, after))
            if not items:
                return master_path
            try:
                _write_master(master_path, items)
            except WorkbookOpenInExcel:
                if time.time() >= deadline:
                    if built_file is not None:
                        _keep_pending(master_path, sheet_name, built_file, after)
                    raise WorkbookOpenInExcel(
                        f"{master_path.name} is open in Excel, so the {title} sheet could not be added. "
                        f"Close {master_path.name}; the sheet is kept and goes in with the next API download "
                        f"for this date (or download {sheet_name} again).") from None
                if not warned:
                    print(f"{master_path.name} is open in Excel. Close it and the {title} sheet will be saved "
                          f"(waiting up to {EXCEL_WAIT_SECONDS // 60} minutes)...")
                    if on_wait:
                        on_wait(f"Close {master_path.name} in Excel to save this sheet")
                    warned = True
            else:
                for _, built, _, info in pending:
                    for leftover in (built, info):
                        if not isinstance(leftover, Path):
                            continue  # a Balance Summary row has no sheet file
                        try:
                            leftover.unlink()
                        except OSError:
                            pass
                for name, built, _, _ in pending:
                    if isinstance(built, dict):
                        print(f"OCPM row saved for '{built.get('API Name', '')}'.")
                    else:
                        print(f"Also saved the waiting sheet '{sheet_title(name)}'.")
                if built_file is not None:
                    print(f"Saved to sheet '{title}' in {master_path}")
                return master_path
        finally:
            try:
                lock.unlink()
            except OSError:
                pass
        time.sleep(5)


# =========================================================
# Browser automation
# =========================================================
def body_text(page):
    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def save_debug(page, account_name, suffix, reason=""):
    folder = DEBUG_FOLDER
    folder.mkdir(parents=True, exist_ok=True)
    stem = f"{safe_file_name(api_name_of(account_name))} {suffix}"
    try:
        try:  # a slow page must not hold the run for 30 s just for a picture
            page.screenshot(path=str(folder / f"{stem}.png"), full_page=True, timeout=8000)
        except Exception as error:
            print("Screenshot skipped:", key_error(error))
        (folder / f"{stem}.html").write_text(page.content(), encoding="utf-8")
        note = f"Error: {reason}\n" if reason else ""
        (folder / f"{stem}.txt").write_text(f"{note}URL: {page.url}\n\n{body_text(page)[:15000]}", encoding="utf-8")
        print("Diagnostic files saved:", folder)
    except Exception as error:
        print("Could not save diagnostics:", error)


def configure_location(context):
    """Share the office location with the portal, like the MROBO/RealRobo bots."""
    try:
        context.grant_permissions(["geolocation"], origin=BASE_URL)
        other = BASE_URL.replace("://www.", "://") if "://www." in BASE_URL else BASE_URL.replace("://", "://www.")
        context.grant_permissions(["geolocation"], origin=other)
        context.set_geolocation({
            "latitude": LATITUDE,
            "longitude": LONGITUDE,
            "accuracy": LOCATION_ACCURACY,
        })
        print(f"Browser location set for {LABEL}.")
    except Exception as error:
        print("Location permission could not be set:", error)


POPUP_CLOSE_SELECTORS = (
    ".modal.show [data-dismiss='modal']",
    ".modal.show [data-bs-dismiss='modal']",
    ".modal.show button.close",
    ".modal.show .btn-close",
    ".modal.in button.close",
    ".modal[style*='block'] button.close",
    ".swal2-container .swal2-close",
    ".swal2-container .swal2-confirm",
    ".sweet-alert button.confirm",
    "[role='dialog'] button[aria-label='Close' i]",
)


NEXORA_POPUP_X_JS = r"""
() => {
  // Visible pop-ups: real dialogs, plus any box that holds a heading-like
  // notice (e.g. "KYC Pending") together with its action buttons.
  const visible = (el) => { const r = el.getBoundingClientRect(); const s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const boxes = [...document.querySelectorAll("[role='dialog'], [role='alertdialog'], [aria-modal='true']")]
    .filter(visible);
  for (const el of document.querySelectorAll('div, section')) {
    const st = getComputedStyle(el);
    if ((st.position === 'fixed' || st.position === 'absolute') && visible(el) &&
        /kyc pending|verify now|i understand/i.test(el.innerText || '')) boxes.push(el);
  }
  // Smallest pop-up first; skip anything with many buttons (that is the page, not a pop-up).
  const area = (el) => { const r = el.getBoundingClientRect(); return r.width * r.height; };
  boxes.sort((a, b) => area(a) - area(b));
  // The X: a button with a close label, or a button with no text (icon only).
  // Never "I Understand", "Verify Now" or any other labelled button.
  for (const box of boxes) {
    if (box.querySelectorAll("button, [role='button']").length > 6) continue;
    for (const b of box.querySelectorAll("button, [role='button']")) {
      const text = (b.innerText || '').trim();
      const label = (b.getAttribute('aria-label') || b.getAttribute('title') || '').trim();
      const isX = /^(close|dismiss)$/i.test(label) || ['×', '✕', '✖', 'x', 'X'].includes(text) ||
                  (text === '' && !!b.querySelector('svg'));
      if (isX && visible(b)) { b.setAttribute('data-rb-close-x', '1'); return true; }
    }
  }
  return false;
}
"""


def close_nexora_popups(page, rounds=4):
    """Nexora (e.g. 'KYC Pending'): click only the X in the corner of each pop-up.
    'I Understand', 'Verify Now' and every other button are never clicked."""
    closed = 0
    for _ in range(rounds):
        try:
            page.evaluate("() => document.querySelectorAll('[data-rb-close-x]').forEach(e => e.removeAttribute('data-rb-close-x'))")
            if not page.evaluate(NEXORA_POPUP_X_JS):
                break
            page.locator("[data-rb-close-x]").first.click(timeout=3000)
            closed += 1
            page.wait_for_timeout(700)
        except Exception:
            break
    if closed:
        print(f"Closed {closed} pop-up(s) with the X button.")


def dismiss_popups(page, rounds=3):
    """Close notice pop-ups (e.g. 'Kindly Update Your Whatsapp...') that cover the page.
    Only close buttons (x / OK) are clicked, never the action buttons inside."""
    if KIND == "nexora":
        return close_nexora_popups(page)
    closed = 0
    for _ in range(rounds):
        clicked = False
        for selector in POPUP_CLOSE_SELECTORS:
            try:
                buttons = page.locator(selector)
                for index in range(buttons.count()):
                    button = buttons.nth(index)
                    if button.is_visible():
                        button.click(timeout=3000)
                        clicked = True
                        closed += 1
                        page.wait_for_timeout(500)
            except Exception:
                continue
        if not clicked:
            break
    # Dialogs with a "Do Later" / "Not now" / "Skip" choice.
    try:
        later = page.get_by_role("dialog").get_by_role(
            "button", name=re.compile(r"^\s*(do later|later|not now|skip|maybe later|close)\s*$", re.I))
        for index in range(later.count()):
            if later.nth(index).is_visible():
                later.nth(index).click(timeout=3000)
                closed += 1
                page.wait_for_timeout(500)
                break
    except Exception:
        pass
    try:
        if KIND != "kai" and page.locator(".modal.show, .modal.in, .swal2-container, [role='dialog']:visible").count():
            # Escape while a page is still loading stops it (and its requests),
            # so only press it once the page has finished loading.
            page.wait_for_load_state("load", timeout=15000)
            page.keyboard.press("Escape")
    except Exception:
        pass
    if closed:
        print(f"Closed {closed} pop-up alert(s).")


def is_logged_in(page):
    return "/login" not in page.url.lower() and page.locator("text=Log out").count() > 0


def logged_in_as(page, username):
    return username in body_text(page)


def on_login_page(page):
    return urlparse(page.url).path.lower() == urlparse(LOGIN_URL).path.lower() or "/login" in page.url.lower()


def login_recharge_search(page, account):
    """InstantRecharge24-style login: username + password, no captcha."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    # The page posts the browser location back to the server right after it
    # loads, which reloads the form and wipes anything typed too early.
    # Wait for that to settle, then fill and confirm both fields before Login.
    user_box = page.locator("#ContentPlaceHolder1_txtusername")
    pass_box = page.locator("#ContentPlaceHolder1_txtpassword")
    for attempt in range(1, 4):
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        page.wait_for_timeout(1500)
        user_box.wait_for(state="visible", timeout=20000)
        user_box.fill(account["username"])
        pass_box.fill(account["password"])
        page.wait_for_timeout(800)
        try:
            filled = user_box.input_value() == account["username"] and bool(pass_box.input_value())
        except Exception:
            filled = False  # page reloaded while checking
        if filled:
            break
        print(f"Login form was reset by the page (attempt {attempt}); filling again.")
    else:
        raise RuntimeError(f"{LABEL} login form kept clearing the username; could not log in.")
    page.locator("#ContentPlaceHolder1_Button1").click()
    try:
        page.wait_for_url(lambda url: "loginform" not in url.lower(), timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    page.wait_for_load_state("domcontentloaded")
    if page.locator("input[type=password]:visible").count():
        save_debug(page, account["name"], "extra_login_step")
        raise RuntimeError(f"{LABEL} asked for another password or PIN after login. Send the debug screenshot.")
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


def login_rr(page, account):
    """rrrecharge.org: login type ApplicationUser, USER ID, PASSWORD, Login."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    if SHARED_SESSION and "/login" not in page.url.lower():
        print(f"Already signed in to {LABEL} in Chrome; reusing the session.")
        page.wait_for_timeout(1500)
        dismiss_popups(page)
        return
    # Some portals (e.g. Ambika) show an advert pop-up over the login form: close it (X only).
    page.wait_for_timeout(1000)
    dismiss_popups(page)
    login_type = page.locator("#ddlLType")
    if login_type.count():
        login_type.select_option(label="ApplicationUser")
    page.locator("#txtUser").fill(account["username"])
    page.locator("#txtPassword").fill(account["password"])
    watcher = _start_otp_watcher(page, account)  # before Login: only a NEW OTP email is used
    try:
        page.locator("#btnLogin").click()
        _rr_wait_for_sign_in(page, account, watcher)
    finally:
        if watcher is not None:
            watcher.close()
    page.wait_for_load_state("domcontentloaded")
    if page.locator("input[type=password]:visible, input[placeholder*='OTP' i]:visible").count():
        save_debug(page, account["name"], "extra_login_step")
        raise RuntimeError(f"{LABEL} asked for an OTP or PIN after login. Send the debug screenshot.")
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


class OtpLoginError(RuntimeError):
    """The portal asked for a login OTP and Gmail did not give a working code."""


# Any box a portal shows for a login OTP.
OTP_BOX = ("#txtOTP, input.otpField, .otpField input, input[autocomplete='one-time-code'], "
           "input[name*='otp' i], input[id*='otp' i], input[placeholder*='OTP' i]")


def _otp_box(page):
    try:
        return _first_visible(page.locator(OTP_BOX))
    except Exception:
        return None


def _otp_search_words():
    """Gmail search words for this portal's OTP email: <PREFIX>_OTP_SEARCH in .env,
    else the portal's setting, else its web address name (e.g. "rechargepee").
    None for Recharge Exchange, which searches by its sender."""
    words = (os.getenv(f"{ENV_PREFIX}_OTP_SEARCH") or PORTALS[PORTAL_KEY].get("otp_gmail_search") or "").strip()
    if words or KIND == "rex":
        return words or None
    host = (urlparse(BASE_URL).hostname or "").lower()
    host = host[4:] if host.startswith("www.") else host
    return host.split(".")[0] or None


def _open_gmail_watcher(page, account, query, recent_minutes=None):
    """Open Gmail in the bot Chrome's own profile (where you signed in to Google).
    Returns (watcher, problem): watcher is None if Gmail could not be read."""
    if not gmail_otp.enabled():
        return None, "reading the OTP from Gmail is switched off (REX_OTP_FROM_GMAIL)"
    browser = page.context.browser
    gmail_context = browser.contexts[0] if browser is not None and browser.contexts else page.context
    watcher = gmail_otp.GmailOtpWatcher(gmail_context, query=query)
    if watcher.start(opener_page=page, recent_minutes=recent_minutes):
        return watcher, ""
    return None, watcher.problem or "Gmail could not be opened"


def _start_otp_watcher(page, account):
    """Portals whose login always emails an OTP (Ambika): open Gmail BEFORE Login and
    note the emails already there. None when this portal has no emailed OTP."""
    search = (os.getenv(f"{ENV_PREFIX}_OTP_SEARCH") or PORTALS[PORTAL_KEY].get("otp_gmail_search") or "").strip()
    if not search or not gmail_otp.enabled():
        return None
    watcher, problem = _open_gmail_watcher(page, account, search)
    if watcher is None:
        print(f"Could not open Gmail before the {LABEL} login ({problem}); it is tried again if the OTP is asked.")
    return watcher


def _otp_fail(page, account, reason):
    """Stop this ID with the hub alert "Login error due to OTP" (it is not retried)."""
    name = account.get("api_name") or account["name"]
    save_debug(page, account["name"], "login_error_otp")
    print(f"Login error due to OTP for {account['name']}: {reason}")
    report_alert(f"{name} · Login error due to OTP", reason, "error")
    raise OtpLoginError(f"Login error due to OTP: {reason}")


def _enter_otp(page, code):
    """Type the code into the OTP box and press the button next to it (Verify,
    Submit, Login...), or Enter if there is none."""
    box = _otp_box(page)
    if box is None:
        raise RuntimeError("the OTP box closed before the code could be typed")
    box.click()
    box.fill("")
    page.keyboard.type(code, delay=60)  # also fills split one-digit-per-box OTP fields
    form = box.locator("xpath=ancestor::form[1]")
    scope = form if form.count() else page
    button = _first_visible(scope.locator("button, input[type=submit], input[type=button], a.btn").filter(
        has_text=re.compile(r"verify|submit|log\s*-?\s*in|sign\s*-?\s*in|continue|confirm|proceed", re.I)))
    if button is None and form.count():
        button = _first_visible(form.locator("input[type=submit], button[type=submit]"))
    if button is not None:
        button.click()
    else:
        page.keyboard.press("Enter")


_ADS_KEEP_OTP_JS = r"""
otpSelector => {
  const closers = [".modal.show [data-dismiss='modal']", ".modal.show [data-bs-dismiss='modal']",
    ".modal.show button.close", ".modal.show .btn-close", ".modal.in button.close",
    ".modal[style*='block'] button.close", ".swal2-container .swal2-close",
    "[role='dialog'] button[aria-label='Close' i]"];
  const visible = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
  let marked = 0;
  for (const selector of closers) {
    for (const button of document.querySelectorAll(selector)) {
      const box = button.closest(".modal, .swal2-container, [role='dialog']");
      if (!visible(button) || (box && box.querySelector(otpSelector))) continue;  // never the OTP pop-up
      button.setAttribute("data-rb-ad-close", "1");
      marked += 1;
    }
  }
  return marked;
}
"""


# The portal's own notice that an OTP was sent, e.g. GoyalPay's "Info!!! Please enter
# OTP sent on mobile/email/whatsapp." with an OK button (OK is pressed only on this one).
OTP_NOTICE = re.compile(r"enter\s+(the\s+)?otp|otp\s+(has\s+been\s+|is\s+|was\s+)?sent", re.I)


def _ack_otp_notice(page):
    """Press OK on the "Please enter OTP sent ..." notice so the OTP box can be used.
    Only a notice about the OTP being sent, never one that holds the OTP box itself."""
    try:
        boxes = page.locator(".swal2-popup, .sweet-alert, .modal.show, [role='dialog']")
        for index in range(boxes.count()):
            box = boxes.nth(index)
            if not box.is_visible() or box.locator(OTP_BOX).count():
                continue
            if not OTP_NOTICE.search(box.inner_text(timeout=1000) or ""):
                continue
            ok = box.locator("button").filter(has_text=re.compile(r"^\s*ok(ay)?\s*$", re.I))
            if ok.count() and ok.first.is_visible():
                ok.first.click(timeout=2000)
                print(f"Pressed OK on the {LABEL} 'enter OTP' notice.")
                page.wait_for_timeout(300)
                return True
    except Exception:
        pass
    return False


def _close_ads_keep_otp(page):
    """Close adverts / notices over the page while it waits for the OTP, so nothing covers
    the OTP box. Only their X / Close buttons are clicked, never a pop-up that holds the
    OTP box, never an OK / Accept button, and no Escape (it could close the OTP box)."""
    closed = 0
    try:
        page.evaluate("() => document.querySelectorAll('[data-rb-ad-close]').forEach(e => e.removeAttribute('data-rb-ad-close'))")
        if page.evaluate(_ADS_KEEP_OTP_JS, OTP_BOX):
            buttons = page.locator("[data-rb-ad-close]")
            for index in range(buttons.count()):
                try:
                    buttons.nth(index).click(timeout=1500)
                    closed += 1
                except Exception:
                    pass
    except Exception:
        pass
    if closed:
        print(f"Closed {closed} advert / notice pop-up(s) before the OTP.")


def _otp_via_gmail_once(page, account, watcher=None, signed_in=None, enter=None):
    """The portal asks for a login OTP: read it from Gmail ONCE and submit it.
    Returns when signed in; otherwise stops with "Login error due to OTP".
    A code is never guessed and never typed by hand here."""
    if signed_in is None:
        on_login_page = "/login" in page.url.lower()
        # Signed in only when the OTP box is gone AND (if we were on a login page) the page left it.
        signed_in = lambda: _otp_box(page) is None and not (on_login_page and "/login" in page.url.lower())
    enter = enter or (lambda code: _enter_otp(page, code))
    opened_here = False
    if watcher is None:  # Gmail was not opened before Login: only an email sent since this login began
        minutes = max(2, (time.time() - _LOGIN_STARTED) / 60 + 1) if _LOGIN_STARTED else 10
        watcher, problem = _open_gmail_watcher(page, account, _otp_search_words(), recent_minutes=minutes)
        if watcher is None:
            _otp_fail(page, account, f"{LABEL} asked for a login OTP and Gmail could not be read ({problem}).")
        opened_here = True
    if _LOGIN_STARTED:
        # A code from an earlier run (e.g. 6 minutes ago) is never typed: the email's
        # own time must be after this login began.
        watcher.login_started = _LOGIN_STARTED
    try:
        print(f"{LABEL} asked for a login OTP for {account['name']}; reading it from Gmail once (up to 90 seconds)…")
        _ack_otp_notice(page)
        _close_ads_keep_otp(page)
        code = watcher.wait_for_code(90)
        if not code and signed_in():  # you typed the OTP yourself in the bot's Chrome meanwhile
            print(f"Signed in to {LABEL} with the OTP typed in Chrome for {account['name']}.")
            return
        if not code:
            _otp_fail(page, account, f"{LABEL} asked for a login OTP and no OTP email was found in Gmail "
                                     f"({watcher.problem or 'no code in the email'}).")
        if signed_in():  # you typed the OTP yourself while the email was on its way
            print(f"Signed in to {LABEL} with the OTP typed in Chrome for {account['name']}.")
            return
        _ack_otp_notice(page)
        _close_ads_keep_otp(page)  # an advert may have popped up while Gmail was read
        enter(code)
        for _ in range(25):  # up to 25 s for the portal to accept it
            page.wait_for_timeout(1000)
            if signed_in():
                print(f"OTP from Gmail accepted for {account['name']}.")
                return
        _otp_fail(page, account, f"{LABEL} did not accept the OTP read from Gmail.")
    finally:
        if opened_here:
            watcher.close()


def _rr_wait_for_sign_in(page, account, watcher):
    """Wait until the login page is left. If the portal asks for an emailed OTP
    (#txtOTP), read it from Gmail once and press Login again; if Gmail has no
    working code, stop with "Login error due to OTP"."""
    deadline = time.time() + 45
    while "/login" in page.url.lower():
        if page.locator("#txtOTP:visible").count():
            def enter(code):
                page.locator("#txtOTP").fill(code)
                page.locator("#btnLogin").click()
            _otp_via_gmail_once(page, account, watcher, signed_in=lambda: "/login" not in page.url.lower(), enter=enter)
            break
        if time.time() > deadline:
            save_debug(page, account["name"], "login_failed")
            text = re.sub(r"\s+", " ", body_text(page))
            raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
        page.wait_for_timeout(1000)


def login_nexora(page, account):
    """nexoradigitel.com: switch to the Password tab, mobile + password, Sign In.
    The site refuses login without the browser location, which is granted earlier."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    page.get_by_role("button", name="Password", exact=True).first.click()
    page.locator("#pwd-number").wait_for(state="visible", timeout=20000)
    page.locator("#pwd-number").fill(account["username"])
    page.locator("#pwd-value").fill(account["password"])
    retry = page.get_by_role("button", name="Retry", exact=True)
    if retry.count() and retry.first.is_visible():
        retry.first.click()  # re-check location after permission was granted
        page.wait_for_timeout(1500)
    page.get_by_role("button", name="Sign In", exact=True).first.click()
    try:
        page.wait_for_url(lambda url: "/login" not in url.lower(), timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    if page.locator("input[autocomplete='one-time-code'], input[placeholder*='OTP' i]").count():
        save_debug(page, account["name"], "extra_login_step")
        raise RuntimeError(f"{LABEL} asked for an OTP after login. Send the debug screenshot.")
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(2500)
    dismiss_popups(page)


def login_rpee(page, account):
    """rechargepee.co.in: Mobile No + Password, Sign In. The site checks an OTP
    step first; if it asks for an OTP the run stops (no OTP is ever guessed)."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)
    if "/login" not in page.url.lower():  # the saved sign-in is still valid
        print(f"Already signed in to {LABEL} (saved sign-in):", page.url)
        dismiss_popups(page)
        return
    page.locator("#txtUsername").wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1500)  # let the page read the browser location
    page.locator("#txtUsername").fill(account["username"])
    page.locator("#txtPassword").fill(account["password"])
    remember = page.locator("input[name=chkRememberMe]")
    try:
        if remember.count() and not remember.first.is_checked():
            remember.first.check(force=True)  # the portal then trusts this PC next time
    except Exception:
        pass
    page.locator("button.checkOTPTime").first.click()
    deadline = time.time() + 45
    while "/login" in page.url.lower():
        # GoyalPay first shows "Please enter OTP sent on mobile/email/whatsapp." with OK.
        _ack_otp_notice(page)
        if _otp_box(page) is not None:
            # Go to the OTP step at once (login() reads the code from Gmail), not after 45 s.
            raise RuntimeError(f"{LABEL} asked for a login OTP.")
        if time.time() > deadline:
            text = re.sub(r"\s+", " ", body_text(page))
            save_debug(page, account["name"], "login_failed")
            raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
        page.wait_for_timeout(500)
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


def login_allbills(page, account):
    """allbills.in: Sign in (top right) opens a pop-up: mobile number + password, Sign in."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)
    user_box = page.locator("input[id^='ab-signin'][id$='-user']")
    if not (user_box.count() and user_box.first.is_visible()):
        opener = _first_visible(page.locator("button").filter(has_text=re.compile(r"^\s*Sign in\s*$", re.I)))
        if opener is None:
            save_debug(page, account["name"], "signin_button_not_found")
            raise RuntimeError("The Sign in button was not found on allbills.in.")
        opener.click()
    user_box.first.wait_for(state="visible", timeout=20000)
    user_box.first.fill(account["username"])
    page.locator("input[id^='ab-signin'][id$='-pass']").first.fill(account["password"])
    page.locator("button[type=submit]").filter(has_text=re.compile(r"Sign in", re.I)).first.click()
    try:
        page.wait_for_function(
            "() => !document.querySelector(\"input[id^='ab-signin'][id$='-pass']\") && /balance/i.test(document.body.innerText)",
            timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        if re.search(r"\botp\b", text, re.I):
            raise RuntimeError(f"{LABEL} asked for an OTP after sign-in. Send the debug screenshot.")
        raise RuntimeError(f"{LABEL} sign-in did not complete. Page says: " + text[:200])
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


def login_kai(page, account):
    """kairecharge.in: LOGIN tab (not OTP), Mobile Number / Password, LOGIN."""
    try:
        page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    except Exception as error:
        print(f"{LABEL} login page was slow to load ({error}); continuing.")
    user_box = page.locator("input[name='UserName']").first
    pass_box = page.locator("input[name='Password']").first
    page.wait_for_timeout(3000)
    if not on_login_page(page):
        print(f"Already signed in to {LABEL}; reusing the session:", page.url)
        return
    user_box.wait_for(state="attached", timeout=60000)
    page.wait_for_timeout(2500)  # let the page settle and read the browser location
    # The site's form fields (React) sometimes drop a value set too early, so
    # type it in and check it stuck; try a few times before giving up.
    for attempt in range(1, 5):
        for box, value in ((user_box, account["username"]), (pass_box, account["password"])):
            box.click(timeout=15000, force=True)
            box.press("Control+A")
            box.press("Delete")
            box.press_sequentially(value, delay=40)
        page.wait_for_timeout(500)
        if user_box.input_value() == account["username"] and pass_box.input_value() == account["password"]:
            break
        print(f"{LABEL} login fields did not keep the typed values (try {attempt}); retrying.")
        page.wait_for_timeout(1500)
    else:
        save_debug(page, account["name"], "login_fields_not_filled")
        raise RuntimeError(f"{LABEL} login fields would not accept the Mobile Number / Password. "
                           "Check the KAI login in Settings (Mobile Number is 10 digits).")
    page.locator("button[type=submit]").filter(has_text=re.compile(r"^\s*LOGIN\s*$", re.I)).first.click(force=True)
    try:
        page.wait_for_url(lambda url: "/login" not in url.lower(), timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        if re.search(r"\botp\b", text, re.I) and page.locator("input[name*='otp' i]:visible").count():
            raise RuntimeError(f"{LABEL} asked for an OTP after login. Send the debug screenshot.")
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    print(f"Signed in to {LABEL}:", page.url)
    # Let the dashboard finish loading before touching anything: KaiRecharge
    # signs out if any of its requests is interrupted (e.g. by Escape).
    try:
        page.wait_for_load_state("networkidle", timeout=30000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    if on_login_page(page):
        save_debug(page, account["name"], "signed_out_after_login")
        raise RuntimeError(f"{LABEL} signed out by itself right after login.")
    dismiss_popups(page)


def login_o2pay(page, account):
    """o2pay.in: Username / Password, Login."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    user_box = page.locator("input[name='username']")
    user_box.wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1500)
    user_box.fill(account["username"])
    page.locator("input[name='password']").fill(account["password"])
    page.locator("button[type=submit]").filter(has_text=re.compile(r"^\s*Login\s*$", re.I)).first.click()
    try:
        page.wait_for_url(lambda url: "/login" not in url.lower() and "authenticate" not in url.lower(),
                          timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        if re.search(r"\botp\b", text, re.I) and page.locator("input[name*='otp' i]:visible").count():
            raise RuntimeError(f"{LABEL} asked for an OTP after login. Send the debug screenshot.")
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    if "sessionexpire" in page.url.lower():
        save_debug(page, account["name"], "login_failed")
        raise RuntimeError(f"{LABEL} opened its session-expired page right after login.")
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(2000)
    dismiss_popups(page)


def login_rdp(page, account):
    """rdprecharge.com: Username / Password, Sign me in."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.locator("#Email").wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1500)
    page.locator("#Email").fill(account["username"])
    page.locator("#Password").fill(account["password"])
    page.locator("form.signin-form button[type=submit]").first.click()
    try:
        page.wait_for_url(lambda url: "/account" not in url.lower(), timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        if re.search(r"\botp\b", text, re.I) and page.locator("input[name*='otp' i]:visible, input[id*='otp' i]:visible").count():
            raise RuntimeError(f"{LABEL} asked for an OTP after login. Send the debug screenshot.")
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(2000)
    dismiss_popups(page)


def _clear_site_cookies(page):
    """Delete only this portal's cookies (works on every Playwright version)."""
    host = urlparse(BASE_URL).hostname.replace("www.", "")
    cookies = [c for c in page.context.cookies() if host in (c.get("domain") or "")]
    if not cookies:
        return 0
    session = page.context.new_cdp_session(page)
    try:
        for cookie in cookies:
            session.send("Network.deleteCookies", {"name": cookie["name"], "domain": cookie["domain"],
                                                   "path": cookie.get("path") or "/"})
    finally:
        session.detach()
    return len(cookies)


def login_rex(page, account):
    """rechargeexchange.com: Mobile / Password, Login, then an email OTP.

    Recharge Exchange asks for the OTP only on the first login in a browser tab;
    after the portal's own Log out, the next ID logs in on the SAME tab without an
    OTP. So this tab is kept open between IDs and between runs, and the previous ID
    is signed out with the portal's Log out (never by deleting its cookies)."""
    page.goto(HOME_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(1500)
    trusted_tab = False  # True once an ID was signed in on this tab: no OTP is expected then
    if "/user/" in page.url.lower():  # an ID is still signed in on this tab
        if account["username"] and account["username"] in body_text(page):
            print(f"{account['name']} is already signed in to {LABEL} on this tab; reusing it.")
            dismiss_popups(page)
            return
        if _rex_logout(page):
            trusted_tab = True
            print(f"Logged out of the previous {LABEL} ID with the portal's Log out (same tab).")
        else:
            # Last resort only: this can make the portal ask for a new OTP.
            cleared = _clear_site_cookies(page)
            print(f"Could not find {LABEL}'s Log out; signed out by clearing {cleared} site cookie(s).")
    # Requests the login page makes (address only, never their content): shows in the
    # log what the portal checks, e.g. an IP / location lookup, if a login is refused.
    page_requests = []

    def note_request(request):
        if request.resource_type in ("xhr", "fetch"):
            page_requests.append(f"{request.method} {request.url.split('?')[0][:120]}")
            if "signin" in request.url.lower():
                page_requests.append("SignIn sends " + _rex_field_summary(request))

    page.on("request", note_request)
    try:  # note whether the login page asks Chrome for the location (result only, never the position)
        page.add_init_script(_REX_GEO_PROBE)
    except Exception:
        pass
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.locator("#txtUser").wait_for(state="visible", timeout=30000)
    try:  # let the page finish its own checks (IP / location lookups) like a person would
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    page.wait_for_timeout(4000)
    _close_rex_ads(page)
    _rex_fill_login(page, account)
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    # Note what is already in Gmail BEFORE the login click, so only a new OTP email is used.
    watcher = None
    if trusted_tab:
        print(f"Same {LABEL} tab as the previous ID: no OTP expected, Gmail is not opened.")
    elif gmail_otp.enabled():
        # Gmail opens in the bot Chrome's own profile (where you signed in to Google),
        # not in this portal's private login window, which has no Google sign-in.
        watcher, problem = _open_gmail_watcher(page, account, None)
        if watcher is None:
            print(f"Could not open Gmail before the {LABEL} login ({problem}); it is tried again if the OTP is asked.")
    try:
        page.locator("#btnLogin").click()
        _rex_wait_for_sign_in(page, account, watcher)
    except Exception:
        if page_requests:
            print(f"{LABEL} login page requests: " + "; ".join(page_requests[-12:]))
        try:
            print(f"{LABEL} location asked by the page: " + str(page.evaluate("() => window.__rexGeo || 'never asked'")))
        except Exception:
            pass
        raise
    finally:
        page.remove_listener("request", note_request)
        if watcher is not None:
            watcher.close()
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(2000)
    dismiss_popups(page)


def _rex_fill_login(page, account):
    """Type the ID and the hub's password key by key, then Tab, like a person.
    (Chrome's own saved-password list cannot be picked by the bot: Chrome keeps it out of reach.)"""
    for selector, value in (("#txtUser", account["username"]), ("#txtPassword", account["password"])):
        box = page.locator(selector)
        box.click()
        box.fill("")
        box.press_sequentially(value, delay=80)
        box.press("Tab")
        page.wait_for_timeout(700)


_REX_GEO_PROBE = """(() => {
  const g = navigator.geolocation; if (!g || g.__rexWrapped) return; g.__rexWrapped = true;
  for (const name of ['getCurrentPosition', 'watchPosition']) {
    const orig = g[name].bind(g);
    g[name] = (ok, fail, opts) => {
      window.__rexGeo = name + ' called';
      return orig(p => { window.__rexGeo = name + ': got location (accuracy ' + Math.round(p.coords.accuracy) + ' m)'; ok && ok(p); },
                  e => { window.__rexGeo = name + ': error ' + e.code + ' ' + e.message; fail && fail(e); }, opts);
    };
  }
})();"""


def _rex_field_summary(request):
    """Names of the fields the login sends and whether each is filled (never the values)."""
    try:
        import json as _json
        from urllib.parse import parse_qs
        body = request.post_data or ""
        try:
            data = _json.loads(body)
            fields = data if isinstance(data, dict) else {}
        except Exception:
            fields = {k: (v[0] if v else "") for k, v in parse_qs(body, keep_blank_values=True).items()}
        if not fields:
            return f"{len(body)} bytes"
        return ", ".join(f"{k}={'filled' if str(v).strip() else 'EMPTY'}" for k, v in fields.items())
    except Exception as exc:
        return f"(could not read: {exc.__class__.__name__})"


def _browser_location_status(page):
    """Whether this tab can read the PC's location (accuracy only; the position is not logged)."""
    try:
        return page.evaluate("""() => new Promise(done => {
            if (!navigator.geolocation) return done("not supported");
            navigator.geolocation.getCurrentPosition(
                p => done("available (about " + Math.round(p.coords.accuracy) + " m accuracy)"),
                e => done("NOT available: " + e.message + " (code " + e.code + ")"),
                { timeout: 45000, maximumAge: 600000 });
        })""")
    except Exception as error:
        return f"could not check ({key_error(error)})"


def _rex_logout(page):
    """Sign out with the portal's own Log out. True once the dashboard is closed."""
    def signed_out():
        page.goto(HOME_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(1000)
        return "/user/" not in page.url.lower()

    pattern = re.compile(r"log\s*-?\s*out|sign\s*-?\s*out", re.I)
    candidates = page.locator("a, button").filter(has_text=pattern)
    hrefs = [page.locator("a[href*='ogout' i]"), page.locator("a[href*='ignout' i]")]
    try:
        for index in range(candidates.count()):
            item = candidates.nth(index)
            href = item.get_attribute("href") or ""
            if href and not href.startswith(("#", "javascript")):
                page.goto(urljoin(page.url, href), wait_until="domcontentloaded", timeout=60000)
            elif item.is_visible():
                item.click(timeout=5000)
            else:
                item.dispatch_event("click")  # Log out sits in a closed profile menu
            page.wait_for_timeout(2000)
            if signed_out():
                return True
        for links in hrefs:
            if links.count():
                page.goto(urljoin(page.url, links.first.get_attribute("href")), wait_until="domcontentloaded",
                          timeout=60000)
                page.wait_for_timeout(2000)
                if signed_out():
                    return True
    except Exception as error:
        print(f"{LABEL} Log out did not work ({key_error(error)}).")
    return False


def _close_rex_ads(page):
    """Close the advert pop-up on the login page (its Close button only)."""
    closed = dismiss_popups(page) or 0
    try:
        buttons = page.locator(".modal.show button, .modal[style*='display: block'] button").filter(
            has_text=re.compile(r"^\s*(close|×|x)\s*$", re.I))
        for index in range(buttons.count()):
            if buttons.nth(index).is_visible():
                buttons.nth(index).click(timeout=3000)
                closed += 1
                page.wait_for_timeout(400)
    except Exception:
        pass
    if closed:
        print(f"Closed {closed} {LABEL} advert pop-up(s).")


def short_reason(error):
    """The key reason for an error, for a pop-up (full text stays in the log)."""
    return key_error(error)


def _rex_enter_otp(page, code):
    """Type the OTP from Gmail into the portal and press its Verify button."""
    page.locator("#txtOTP").fill(code)
    form = page.locator("#txtOTP").locator("xpath=ancestor::form[1]")
    buttons = form.locator("button:visible, input[type=submit]:visible, input[type=button]:visible")
    for index in range(buttons.count()):
        button = buttons.nth(index)
        label = (button.inner_text() or button.get_attribute("value") or "").strip()
        if re.search(r"verify|submit|confirm|login|continue", label, re.I):
            button.click()
            return
    page.locator("#txtOTP").press("Enter")


def _rex_wait_for_sign_in(page, account, watcher):
    deadline = time.time() + 45
    while True:
        if "/user/" in page.url.lower():
            break
        if page.locator("#txtOTP:visible").count():
            _otp_via_gmail_once(page, account, watcher, signed_in=lambda: "/user/" in page.url.lower(),
                                enter=lambda code: _rex_enter_otp(page, code))
            break
        if time.time() > deadline:
            save_debug(page, account["name"], "login_failed")
            text = re.sub(r"\s+", " ", body_text(page))
            raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
        if re.search(r"invalid ip|invalid location", body_text(page), re.I):
            save_debug(page, account["name"], "invalid_ip_location")
            raise RuntimeError(f"{LABEL} says 'invalid ip and location'. This portal also shows this when "
                               "the saved password is wrong: check this ID's password in the hub's credentials.")
        page.wait_for_timeout(1000)


def chrome_extension_names(page):
    """Names of the extensions running in the bot's Chrome (for 'blocked by client')."""
    names = set()
    try:
        session = page.context.browser.new_browser_cdp_session()
        for target in session.send("Target.getTargets").get("targetInfos", []):
            url = target.get("url") or ""
            if url.startswith("chrome-extension://"):
                names.add((target.get("title") or url.split("/")[2]).strip())
        session.detach()
    except Exception as error:
        names.add(f"(could not list extensions: {error})")
    return sorted(names)


def login_rpay(page, account):
    """rechargepayapi.in: Username / Password, SIGNIN."""
    try:
        page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    except Exception as error:
        if "ERR_BLOCKED_BY_CLIENT" not in str(error):
            raise
        # Chrome first tries the https:// address of a plain http:// site (HTTPS
        # upgrade). This site has no https, so that attempt is "blocked" and
        # Chrome falls back to http:// on its own a moment later, or shows a
        # warning page with "Continue to site".
        proceeded = False
        print(f"Chrome tried the https:// address of {LABEL}; waiting for it to fall back to http://.")
        for _ in range(3):
            for _ in range(10):
                page.wait_for_timeout(1000)
                try:
                    if page.locator("#txtUsername").count() > 0 or re.search(r"Report", body_text(page)):
                        proceeded = True
                        break
                except Exception:
                    pass
            if proceeded:
                break
            try:
                page.goto(LOGIN_URL, wait_until="commit", timeout=30000)
            except Exception:
                pass
        if proceeded:
            return _login_rpay_form(page, account)
        try:
            page.wait_for_timeout(1500)
            button = page.locator("#proceed-button, button:has-text('Continue to site')").first
            if button.count():
                print("Chrome showed its 'not secure' warning; clicking Continue to site.")
                button.click(timeout=10000)
                page.wait_for_load_state("domcontentloaded", timeout=60000)
                page.wait_for_timeout(2000)
                proceeded = page.locator("#txtUsername").count() > 0 or bool(re.search(r"Report", body_text(page)))
        except Exception as proceed_error:
            print("Could not continue past Chrome's warning:", str(proceed_error).splitlines()[0])
        if proceeded:
            return _login_rpay_form(page, account)
        extensions = chrome_extension_names(page)
        print("Extensions running in the bot's Chrome:", ", ".join(extensions) or "none found")
        raise RuntimeError(
            f"The bot's Chrome window (opened by run.bat) blocked {LABEL}. This is usually an extension "
            "or a Chrome policy in that window, not the site. Extensions seen: "
            + (", ".join(extensions) or "none") + ". In that window open chrome://settings/security, turn off "
            "'Always use secure connections', and run again.")
    return _login_rpay_form(page, account)


def _login_rpay_form(page, account):
    page.wait_for_timeout(2000)
    if page.locator("#txtUsername").count() == 0 and re.search(r"Report", body_text(page)):
        print(f"Already signed in to {LABEL}; reusing the session.")
        dismiss_popups(page)
        return
    page.locator("#txtUsername").wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1000)
    page.locator("#txtUsername").fill(account["username"])
    page.locator("#txtPassword").fill(account["password"])
    page.locator("#btnSubmig").click()
    try:
        page.wait_for_function("() => !document.querySelector('#txtUsername')", timeout=45000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        if re.search(r"\botp\b", text, re.I) and page.locator("input[id*='otp' i]:visible").count():
            raise RuntimeError(f"{LABEL} asked for an OTP after login. Send the debug screenshot.")
        raise RuntimeError(f"{LABEL} login did not complete. Page says: " + text[:200])
    page.wait_for_load_state("domcontentloaded", timeout=60000)
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


def login_jri(page, account):
    """corpuser.justrechargeit.com: Email Id / Password, Login (opens #Dashboard/Landing)."""
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    user_box = page.locator("#txtUserid")
    user_box.wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1000)
    user_box.fill(account["username"])
    page.locator("#txtPassword").fill(account["password"])
    page.locator("#btnLogin").click()
    try:
        page.wait_for_url(lambda url: "/corporate/login" not in url.lower(), timeout=45000)
        page.locator("a, li, span").filter(has_text=re.compile(r"^\s*Corporate Card\s*$", re.I)).first.wait_for(
            state="visible", timeout=30000)
    except Exception:
        text = re.sub(r"\s+", " ", body_text(page))
        save_debug(page, account["name"], "login_failed")
        raise RuntimeError(f"{LABEL} login did not complete (wrong Email Id/Password shows a browser alert). "
                           "Page says: " + text[:200])
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)


_LOGIN_STARTED = None  # when the current login began (time.time()); OTP emails before it are old


def login(page, account):
    """Sign in. If the portal stops at a login OTP (any API), the code is read from
    Gmail once; with no working code there the ID stops with "Login error due to OTP"."""
    global _LOGIN_STARTED
    _LOGIN_STARTED = time.time()
    try:
        return _login_portal(page, account)
    except OtpLoginError:
        raise
    except Exception:
        if _otp_box(page) is None:
            raise
    _otp_via_gmail_once(page, account)
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)


def _login_portal(page, account):
    if KIND == "jri":
        return login_jri(page, account)
    if KIND == "rpay":
        return login_rpay(page, account)
    if KIND == "rex":
        return login_rex(page, account)
    if KIND == "rdp":
        return login_rdp(page, account)
    if KIND == "o2pay":
        return login_o2pay(page, account)
    if KIND == "kai":
        try:
            return login_kai(page, account)
        except RuntimeError as error:
            if "signed out by itself" not in str(error):
                raise
            print(f"{LABEL} signed out right after login; signing in once more.")
            return login_kai(page, account)
    if KIND == "allbills":
        return login_allbills(page, account)
    if KIND == "rpee":
        return login_rpee(page, account)
    if KIND == "nexora":
        return login_nexora(page, account)
    if KIND == "recharge_search":
        return login_recharge_search(page, account)
    if KIND == "rr_report":
        return login_rr(page, account)
    page.goto(HOME_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(1500)
    if is_logged_in(page):
        if logged_in_as(page, account["username"]):
            print(f"Already signed in to {LABEL}; reusing the session.")
            dismiss_popups(page)
            return
        print(f"A different {LABEL} account is signed in; logging out first.")
        page.locator("text=Log out").first.click()
        page.wait_for_timeout(2000)

    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.locator("#txtUid").fill(account["username"])
    page.locator("#txtPwd").fill(account["password"])
    # The portal finishes its invisible security check in the browser and may
    # submit the form by itself. Wait for either: the dashboard opening, or
    # the Login button becoming active (then click it). Nothing is bypassed.
    deadline = 60
    clicked = False
    for _ in range(deadline * 2):
        if "/login" not in page.url.lower():
            break
        button = page.locator("#btnLogin")
        try:
            # Ready when the button is enabled and either its "disabled" style
            # is gone (Kohinoor) or the security check token is in the form
            # (DigitalBiz keeps the style class after enabling the button).
            ready = button.count() > 0 and button.evaluate(
                "b => !b.disabled && !b.hasAttribute('disabled') && (!b.classList.contains('aspNetDisabled')"
                " || !!((document.querySelector('#g-recaptcha-response') || {}).value))"
            )
        except Exception:
            ready = False  # page is navigating
        if ready and not clicked:
            try:
                button.click(timeout=5000, no_wait_after=True)
                clicked = True
                print("Login submitted.")
            except Exception:
                pass
        page.wait_for_timeout(500)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=30000)
    except Exception:
        pass
    if "/login" in page.url.lower():
        text = re.sub(r"\s+", " ", body_text(page))
        raise RuntimeError(
            f"{LABEL} login did not complete within 60 seconds. Page says: " + text[:200]
        )
    print(f"Signed in to {LABEL}:", page.url)
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    if not logged_in_as(page, account["username"]):
        print("Warning: could not confirm the signed-in account number on the page.")


def date_inputs(page):
    """Return the From and To date inputs."""
    if KIND in ("recharge_search", "rr_report"):
        # Fields sit next to their labels and can start empty, so find them
        # by label rather than by value.
        labels = ("Request Date From", "Request Date To") if KIND == "recharge_search" else ("From Date", "To Date")
        pairs = []
        for label in labels:
            field = page.locator(
                f"xpath=//*[contains(normalize-space(text()),'{label}')]/following::input[not(@type='hidden')][1]"
            )
            if field.count() == 0:
                break
            pairs.append(field.first)
        if len(pairs) == 2:
            return pairs[0], pairs[1]
        by_id = [page.locator(f"input[id*='{key}' i]:visible") for key in ("from", "to")]
        if all(item.count() for item in by_id):
            return by_id[0].first, by_id[1].first
    candidates = page.locator("input[type=text], input:not([type])")
    found = []
    for index in range(candidates.count()):
        item = candidates.nth(index)
        try:
            if item.is_visible() and re.fullmatch(r"\d{1,2}[-/]\d{1,2}[-/]\d{4}", (item.input_value() or "").strip()):
                found.append(item)
        except Exception:
            continue
    if len(found) < 2:
        raise RuntimeError("Could not find the From/To date fields on the report page.")
    return found[0], found[1]


def set_date(page, field, value):
    if KIND == "recharge_search":
        field.click()
        field.fill(value)
        page.keyboard.press("Escape")
        page.locator("body").click(position={"x": 5, "y": 5})
        return
    field.evaluate(
        """(el, v) => {
            el.removeAttribute('readonly');
            el.value = v;
            el.dispatchEvent(new Event('input', {bubbles: true}));
            el.dispatchEvent(new Event('change', {bubbles: true}));
            if (window.jQuery) { try { window.jQuery(el).datepicker && window.jQuery(el).datepicker('update', v); } catch (e) {} }
        }""",
        value,
    )
    page.keyboard.press("Escape")


def click_button(page, label):
    target = page.locator(
        f"input[type=submit][value='{label}'], input[type=button][value='{label}'], "
        f"button:text-is('{label}'), a:text-is('{label}')"
    ).first
    target.wait_for(state="visible", timeout=20000)
    return target


def portal_date(value):
    if KIND == "rr_report":
        return value.strftime("%d %b %Y")  # e.g. 06 Dec 2026
    if KIND == "recharge_search":
        return f"{value.month}/{value.day}/{value.year}"  # e.g. 12/6/2026
    return value.strftime(PORTAL_DATE_FORMAT)  # e.g. 06-12-2026


def read_portal_date(text):
    fmt = {"recharge_search": "%m/%d/%Y", "rr_report": "%d %b %Y"}.get(KIND, PORTAL_DATE_FORMAT)
    try:
        return datetime.strptime(text.strip(), fmt).date()
    except ValueError:
        return None


def choose_all_status(page):
    radio = page.locator("input[type=radio][value='All' i], input[type=radio][id*='All' i]")
    if radio.count() == 0:
        label = page.locator("label:text-is('All')")
        if label.count():
            label.first.click()
            return
        print("Status 'All' option not found; using the portal default.")
        return
    radio.first.check()


def open_recharge_search(page, account_name):
    """Recharge Report > Search Requests > Advance Search (dates are inside Advance Search)."""
    try:
        page.get_by_text("Recharge Report", exact=True).first.click(timeout=15000)
        page.wait_for_timeout(800)
        page.get_by_text("Search Requests", exact=True).first.click(timeout=15000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Search Requests directly.")
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(1500)
    advance = page.locator("a, span, div, input").filter(has_text=re.compile(r"^\s*Advance\s+Se(arch|rach)\s*$", re.I))
    if advance.count() == 0:
        advance = page.get_by_text(re.compile(r"Advance\s+Se(arch|rach)", re.I))
    if advance.count() == 0:
        save_debug(page, account_name, "advance_search_not_found")
        raise RuntimeError("The Advance Search link was not found on Search Requests.")
    advance.first.click()
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    page.wait_for_timeout(1500)


def open_rr_report(page, account_name):
    """User Report > Recharge Report, then Top = ALL."""
    try:
        page.get_by_text("User Report", exact=False).first.click(timeout=15000)
        page.wait_for_timeout(600)
        page.get_by_role("link", name="Recharge Report", exact=True).first.click(timeout=15000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Recharge Report directly.")
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    page.wait_for_timeout(1000)
    dismiss_popups(page)
    top = page.locator("xpath=//*[normalize-space(text())='Top']/following::select[1]")
    if top.count() == 0:
        top = page.locator("select").filter(has=page.locator("option", has_text="ALL"))
    if top.count() == 0:
        save_debug(page, account_name, "top_select_not_found")
        raise RuntimeError("The 'Top' selector was not found on Recharge Report.")
    top.first.select_option(label="ALL")
    print("Top set to ALL.")


def _first_visible(locator):
    for index in range(locator.count()):
        item = locator.nth(index)
        try:
            if item.is_visible():
                return item
        except Exception:
            continue
    return None


SAFE = ":not([href*='whatsapp' i]):not([href*='wa.me' i]):not([href*='telegram' i]):not([href*='t.me' i])"


def rr_buttons(page):
    """The magnifier (search) and green Excel buttons next to the 'Enter Search' box."""
    # While the page is still loading the report, the search button shows a
    # spinner and "Requesting" instead of the magnifier. Wait for it to finish.
    try:
        page.wait_for_function(
            "() => { const b = document.querySelector('#btnSearch');"
            " return !b || !/requesting/i.test(b.innerText || ''); }", timeout=120000)
    except Exception:
        pass
    search = _first_visible(page.locator(
        f"#btnSearch{SAFE}, "
        f"button:has(i[class*='search' i]){SAFE}, a:has(i[class*='search' i]){SAFE}, "
        f"span:has(i[class*='search' i]), button:has(svg[class*='search' i]){SAFE}, "
        f"[id*='search' i]:is(button, a, input[type=button], input[type=submit]){SAFE}"
    ))
    excel = _first_visible(page.locator(
        f"#btnExport{SAFE}, "
        f"button:has([class*='excel' i]){SAFE}, a:has([class*='excel' i]){SAFE}, "
        f"button:has(img[src*='xcel' i]){SAFE}, a:has(img[src*='xcel' i]){SAFE}, "
        f"[id*='excel' i]:is(button, a, input, span){SAFE}, [id*='export' i]:is(button, a, input, span){SAFE}, "
        f"[title*='excel' i]{SAFE}, [title*='export' i]{SAFE}"
    ))
    if search is None or excel is None:
        save_debug(page, "Account_01", "report_buttons_not_found")
        raise RuntimeError("Could not find the search or Excel button on Recharge Report. "
                           "The page HTML was saved in the Debug folder.")
    return search, excel


# IDs whose page did not visibly confirm the dates (a portal changed its layout,
# a date shows in a new format ...). They are not failed for that: the downloaded
# file's own row dates are checked instead (check_file_dates).
_PAGE_DATES_UNCONFIRMED = set()


def page_dates_unconfirmed(page, account_name, message):
    try:
        save_debug(page, account_name, "date_range_not_applied", message)
    except Exception:
        pass
    if OCPM_MODE:  # balance figures are read off the page itself: no file to check them by
        raise RuntimeError(message)
    _PAGE_DATES_UNCONFIRMED.add(account_name)
    print(f"Note: {message} The page layout may have changed, so the downloaded "
          "file's own dates will be checked instead.")


def file_date_share(raw_file, date_from, date_to):
    """(rows with a date, share of them inside the requested dates, first, last)."""
    headers, rows = read_export(raw_file)
    kinds = [column_kind(header) for header in headers]
    stamps = []
    for raw in rows:
        for index, kind in enumerate(kinds):
            if kind == "timestamp" and index < len(raw):
                value = convert_value(kind, raw[index])
                if isinstance(value, datetime):
                    stamps.append(value.date())
                    break
    if not stamps:
        return 0, 1.0, None, None
    inside = sum(date_from <= day <= date_to for day in stamps)
    return len(stamps), inside / len(stamps), min(stamps), max(stamps)


def check_file_dates(account_name, raw_file, date_from, date_to):
    """For an ID whose page did not confirm the dates: accept the file when its
    rows are for the requested dates, fail it (and let the retry run) when not."""
    if account_name not in _PAGE_DATES_UNCONFIRMED:
        return ""
    _PAGE_DATES_UNCONFIRMED.discard(account_name)
    dated, share, first, last = file_date_share(raw_file, date_from, date_to)
    if not dated:
        print(f"{account_name}: the file has no dates to check; kept as downloaded.")
        return "Dates not confirmed by the page or the file"
    if share < 0.9:
        raise RuntimeError(f"The portal gave rows for {first:%d %b %Y} to {last:%d %b %Y}, "
                           f"not {date_from:%d %b %Y} to {date_to:%d %b %Y}.")
    print(f"{account_name}: the file's rows are for the requested dates ({first:%d %b %Y} to {last:%d %b %Y}); "
          "the page check is not needed.")
    return ""


def _nexora_url_has_range(url, date_from, date_to):
    """The new Recharge history page shows no dd/mm/yyyy text (rows say "Dec 30"),
    but its address holds the range it applied: ?from=2026-12-30T00:00&to=2026-12-30T23:59."""
    from urllib.parse import parse_qs, urlparse
    query = parse_qs(urlparse(url).query)
    start = (query.get("from") or [""])[0]
    end = (query.get("to") or [""])[0]
    return start.startswith(f"{date_from.isoformat()}T") and end.startswith(f"{date_to.isoformat()}T")


def watch_popups(page):
    """After sign-in: whenever a notice pop-up (KYC, WhatsApp update ...) covers the
    page, close it with its X before the bot's next click. OTP and export windows
    are left alone, and nothing like Start KYC / Verify Now is ever clicked."""
    def close(_):
        try:
            dismiss_popups(page)
        except Exception:
            pass
    try:
        popup = page.locator("[role='dialog'], [role='alertdialog'], .modal.show, .swal2-popup").filter(
            has_not_text=re.compile(r"otp|one.time|export|download", re.I))
        page.add_locator_handler(popup, close, no_wait_after=True)
    except Exception as error:  # older Playwright: the usual closes still run
        print("Pop-up watcher not available:", key_error(error))


def open_nexora_history(page, account_name, date_from, date_to):
    """Reports > Transaction History with the date range applied, then verify it."""
    from urllib.parse import quote
    start = f"{date_from.isoformat()}T00:00:00+05:30"
    end = f"{date_to.isoformat()}T23:59:00+05:30"
    try:
        page.get_by_text("Reports", exact=True).first.click(timeout=10000)
        page.wait_for_timeout(600)
        page.get_by_text(re.compile(r"^\s*(Transaction|Recharge) History\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Transaction History directly.")
    # The page keeps the chosen range in its address (from/to), the same as
    # picking the dates and pressing Apply.
    page.goto(f"{REPORT_URL}?from={quote(start)}&to={quote(end)}&sort=-createdAt",
              wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_load_state("networkidle", timeout=30000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    dismiss_popups(page)
    if "/login" in page.url.lower():
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    shown = f"{date_from:%d/%m/%Y}"
    shown_to = f"{date_to:%d/%m/%Y}"
    if not (_nexora_url_has_range(page.url, date_from, date_to)
            or page.get_by_text(re.compile(re.escape(shown) + r".*" + re.escape(shown_to))).count()):
        page_dates_unconfirmed(page, account_name, f"Transaction History does not show {shown} to {shown_to} after applying the dates.")
    print(f"Date range {shown} to {shown_to} applied.")


RPEE_SET_DATES_JS = """
([fromText, toText]) => {
  const $ = window.jQuery;
  const pick = (selector, text) => {
    const field = $(selector);
    const picker = field.data('daterangepicker');
    if (!picker) return false;
    const day = moment(text, 'DD-MM-YYYY');
    picker.setStartDate(day);
    picker.setEndDate(day);
    field.trigger('apply.daterangepicker', [picker]);  // same as picking the day and pressing Apply
    field.val(text);
    return true;
  };
  if (!pick('#txtFromDate', fromText)) return 'from';
  if (!pick('#txtToDate', toText)) return 'to';
  return 'ok';
}
"""


def open_rpee_report(page, account_name, date_from, date_to):
    """Reports > Recharge Report: set From/To dates, Show 100, Search."""
    if (date_from.year, date_from.month) != (date_to.year, date_to.month):
        raise RuntimeError(f"{LABEL} only allows dates within one month. Choose dates in the same month.")
    try:
        page.get_by_text("Reports", exact=True).first.click(timeout=10000)
        page.wait_for_timeout(600)
        page.get_by_role("link", name=re.compile(r"^\s*Recharge Report\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Recharge Report directly.")
    if "/reports/recharge_report" not in page.url.lower():
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    page.locator("#txtFromDate").wait_for(state="attached", timeout=30000)
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    if on_login_page(page):
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    from_text, to_text = f"{date_from:%d-%m-%Y}", f"{date_to:%d-%m-%Y}"
    result = page.evaluate(RPEE_SET_DATES_JS, [from_text, to_text])
    if result != "ok":
        save_debug(page, account_name, "date_picker_not_found")
        raise RuntimeError(f"Could not set the {result} date on Recharge Report.")
    try:
        page.evaluate("() => { const s = window.jQuery && window.jQuery('#cmbShow');"
                      " if (s && s.length) { s.val('100').trigger('change'); } }")
    except Exception:
        pass
    shown = (page.locator("#txtFromDate").input_value().strip(), page.locator("#txtToDate").input_value().strip())
    if shown != (from_text, to_text):
        page_dates_unconfirmed(page, account_name, f"Recharge Report shows {shown[0]} to {shown[1]}, not {from_text} to {to_text}.")
    print(f"Date Range set to {from_text} to {to_text}; clicking Search.")
    page.locator(".btnSearchTransactions").first.click()
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(2500)


def allbills_range_label(date_from, date_to):
    """The range label the Orders page shows: '6 Dec 2026' or '1 Dec \u2013 6 Dec 2026'."""
    if date_from == date_to:
        return f"{date_from.day} {date_from:%b %Y}"
    return f"{date_from.day} {date_from:%b} \u2013 {date_to.day} {date_to:%b %Y}"


def open_allbills_orders(page, account_name, date_from, date_to):
    """Reports > Orders with a Custom date range. The page reads the range from
    its address (from/to), the same as choosing Custom and both dates."""
    page.goto(f"{REPORT_URL}?from={date_from.isoformat()}&to={date_to.isoformat()}",
              wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_load_state("networkidle", timeout=30000)
    except Exception:
        pass
    page.wait_for_timeout(2500)
    dismiss_popups(page)
    if page.locator("input[id^='ab-signin']").count() or "/reports/my-recent-orders" not in page.url:
        save_debug(page, account_name, "orders_page_not_open")
        raise RuntimeError(f"{LABEL} Orders page did not open (session may have expired).")
    label = allbills_range_label(date_from, date_to)
    text = re.sub(r"\s+", " ", body_text(page)).replace("\u2013", "-")
    wanted = (f"{date_from:%d/%b/%Y}", f"{date_to:%d/%b/%Y}")
    values = page.locator("input").evaluate_all("els => els.map(e => e.value)")
    if label.replace("\u2013", "-") not in text and not (wanted[0] in values and wanted[1] in values):
        page_dates_unconfirmed(page, account_name, f"Orders page does not show the range {label}.")
    print(f"Date range {label} applied.")


def _mui_dialog(page):
    dialog = page.locator("[role='dialog']:visible").last
    dialog.wait_for(state="visible", timeout=10000)
    return dialog


def pick_mui_date(page, label, target, account_name):
    """Open a Material date field, move to the month, click the day, press OK."""
    # KaiRecharge's labels are not linked to their inputs, so use the input
    # name (FromDate / ToDate) first and the label text as a fallback.
    field = page.locator(f"input[name='{label.replace(' ', '')}']")
    if field.count() == 0:
        field = page.locator(f"xpath=//label[normalize-space()='{label}']/following::input[1]")
    if field.count() == 0:
        save_debug(page, account_name, "date_field_not_found")
        raise RuntimeError(f"The '{label}' field was not found on Recharge Report.")
    # Open the calendar with the small calendar icon next to the date.
    icon = field.first.locator("xpath=following-sibling::*//button")
    if icon.count():
        icon.first.click()
    else:
        field.first.click()
    try:
        dialog = _mui_dialog(page)
    except Exception:
        field.first.click()
        dialog = _mui_dialog(page)
    month_title = f"{target:%B %Y}"
    for _ in range(48):
        text = re.sub(r"\s+", " ", dialog.inner_text())
        if month_title in text:
            break
        shown = re.search(r"(January|February|March|April|May|June|July|August|September|October|November|December) (\d{4})", text)
        if not shown:
            save_debug(page, account_name, "calendar_month_not_found")
            raise RuntimeError("Could not read the month shown in the date picker.")
        current = datetime.strptime(f"1 {shown.group(1)} {shown.group(2)}", "%d %B %Y").date()
        backwards = (target.year, target.month) < (current.year, current.month)
        name = "Previous month" if backwards else "Next month"
        arrow = dialog.get_by_role("button", name=re.compile(name, re.I))
        if arrow.count() == 0:
            # Older calendars: two arrow icons in the month header (left = back).
            arrows = dialog.locator("[class*='CalendarHeader-iconButton'], [class*='switchHeader'] button")
            arrow = arrows.first if backwards else arrows.last
        arrow.first.click()
        page.wait_for_timeout(400)
    else:
        save_debug(page, account_name, "calendar_month_not_reached")
        raise RuntimeError(f"The date picker did not reach {month_title}.")
    days = dialog.locator("button:not([disabled])").filter(has_text=re.compile(rf"^\s*{target.day}\s*$"))
    day = None
    for index in range(days.count()):
        item = days.nth(index)
        classes = item.get_attribute("class") or ""
        if "OutsideMonth" in classes or "hidden" in classes.lower() or "dayDisabled" in classes:
            continue
        if item.is_visible():
            day = item
            break
    if day is None:
        save_debug(page, account_name, "calendar_day_not_found")
        raise RuntimeError(f"Day {target.day} could not be clicked in the date picker.")
    day.click()
    page.wait_for_timeout(300)
    ok = dialog.get_by_role("button", name=re.compile(r"^\s*OK\s*$", re.I))
    if ok.count() and ok.first.is_visible():
        ok.first.click()
    page.wait_for_timeout(500)
    value = field.first.input_value().strip()
    if value.lower() != f"{target:%d/%b/%Y}".lower():
        page_dates_unconfirmed(page, account_name, f"{label} shows {value}, not {target:%d/%b/%Y}.")


def open_kai_report(page, account_name, date_from, date_to):
    """Report > Recharge Report, From/To dates, Export Type EXCEL."""
    from_box = page.locator("input[name='FromDate']").first

    def report_open(seconds):
        try:
            from_box.wait_for(state="visible", timeout=seconds * 1000)
            return True
        except Exception:
            return False

    page.wait_for_timeout(2000)  # the dashboard builds its menu after login
    opened = False
    # 1) The visible side menu: Report > Recharge Report.
    try:
        report_menu = _first_visible(page.get_by_text("Report", exact=True))
        if report_menu is not None:
            report_menu.click(timeout=10000)
            page.wait_for_timeout(800)
        item = _first_visible(page.get_by_text("Recharge Report", exact=True))
        if item is not None:
            item.click(timeout=10000)
            opened = report_open(20)
    except Exception as error:
        print("Menu click did not work:", str(error).splitlines()[0])
    # 2) The menu's own link, clicked inside the page (keeps the signed-in session).
    if not opened and on_login_page(page) is False:
        clicked = page.evaluate("""() => {
            const link = [...document.querySelectorAll('a[href]')].find(a => /\\/Recharge\\/?$/i.test(a.getAttribute('href')));
            if (link) { link.click(); return true; }
            history.pushState({}, '', '/Recharge');
            window.dispatchEvent(new PopStateEvent('popstate', {state: {}}));
            return false;
        }""")
        print("Opening Recharge Report inside the site" + (" (menu link)." if clicked else " (page route)."))
        opened = report_open(20)
    if not opened:
        if on_login_page(page):
            save_debug(page, account_name, "report_not_opened")
            raise RuntimeError(f"{LABEL} went back to its login page while opening Recharge Report.")
        save_debug(page, account_name, "report_not_opened")
        raise RuntimeError(f"Could not open {LABEL} Report > Recharge Report from the dashboard.")
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    if on_login_page(page):
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    pick_mui_date(page, "From Date", date_from, account_name)
    pick_mui_date(page, "To Date", date_to, account_name)
    print(f"Dates set to {date_from:%d/%b/%Y} and {date_to:%d/%b/%Y}.")
    export = page.locator("[role='combobox'], [role='button'][aria-haspopup='listbox']").filter(
        has_text=re.compile(r"Select Download|EXCEL|PDF", re.I))
    if export.count() == 0:
        save_debug(page, account_name, "export_type_not_found")
        raise RuntimeError("The Export Type field was not found on Recharge Report.")
    export.first.click()
    page.get_by_role("option", name=re.compile(r"^\s*EXCEL\s*$", re.I)).first.click(timeout=10000)
    page.wait_for_timeout(500)
    if "EXCEL" not in export.first.inner_text().upper():
        save_debug(page, account_name, "export_type_not_set")
        raise RuntimeError("Export Type did not change to EXCEL.")
    print("Export Type set to EXCEL.")


# Sets a date box through whichever date-picker widget the page uses, so the
# value is in the page's own format. Returns the text shown in the box.
O2PAY_SET_DATE_JS = r"""
([el, iso]) => {
  const [y, m, d] = iso.split('-').map(Number);
  const date = new Date(y, m - 1, d);
  const $ = window.jQuery;
  const fire = () => { ['input', 'change', 'blur'].forEach(t => el.dispatchEvent(new Event(t, {bubbles: true})));
                       if ($) $(el).trigger('change'); };
  if (el.type === 'date') { el.value = iso; fire(); return 'native:' + el.value; }
  if (el._flatpickr) { el._flatpickr.setDate(date, true); return 'flatpickr:' + el.value; }
  if ($ && $(el).data('datepicker') && $.fn.datepicker) {
    $(el).datepicker('setDate', date); $(el).datepicker('hide'); fire(); return 'datepicker:' + el.value; }
  if ($ && $(el).data('daterangepicker')) {
    const p = $(el).data('daterangepicker'); p.setStartDate(date); p.setEndDate(date);
    el.value = p.startDate.format(p.locale.format); fire(); return 'daterangepicker:' + el.value; }
  if ($ && $(el).data('DateTimePicker')) { $(el).data('DateTimePicker').date(date); fire(); return 'datetimepicker:' + el.value; }
  if ($ && $(el).hasClass('hasDatepicker')) {
    $(el).datepicker('setDate', date); fire(); return 'jqueryui:' + el.value; }
  return null;
}
"""


O2PAY_HELD_DATE_JS = r"""
(el) => {
  const $ = window.jQuery;
  const iso = d => (d instanceof Date && !isNaN(d))
    ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}` : null;
  try {
    if (el._flatpickr && el._flatpickr.selectedDates.length) return iso(el._flatpickr.selectedDates[0]);
    if ($ && $.fn.datepicker && ($(el).data('datepicker') || $(el).hasClass('hasDatepicker')))
      return iso($(el).datepicker('getDate'));
    if ($ && $(el).data('DateTimePicker')) { const m = $(el).data('DateTimePicker').date(); return m ? m.format('YYYY-MM-DD') : null; }
  } catch (e) {}
  return null;
}
"""


def _shown_date_either(text, target):
    """True when the box text is the target date as day/month or month/day."""
    text = (text or "").strip()
    for fmt in ("%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y", "%Y-%m-%d", "%d %b %Y", "%d-%b-%Y", "%d/%b/%Y"):
        try:
            if datetime.strptime(text, fmt).date() == target:
                return True
        except ValueError:
            continue
    return False


def _o2pay_date_box(page, label):
    box = _first_visible(page.locator(f"input[placeholder='{label}' i]"))
    if box is None:
        key = "from" if label.lower().startswith("from") else "to"
        box = _first_visible(page.locator(f"input[id*='{key}' i][type!='hidden'], input[name*='{key}' i][type!='hidden']"))
    return box


def _shown_date(text):
    text = (text or "").strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y", "%d-%b-%Y", "%d/%b/%Y", "%d %B %Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _as_handle(box):
    return box.element_handle() if hasattr(box, "element_handle") else box


def set_o2pay_date(page, label, target, account_name, box=None, typed_format="%d/%m/%Y"):
    box = box if box is not None else _o2pay_date_box(page, label)
    if box is None:
        save_debug(page, account_name, "date_box_not_found")
        raise RuntimeError(f"The {label} box was not found on the report page.")
    how = page.evaluate(O2PAY_SET_DATE_JS, [_as_handle(box), target.strftime("%Y-%m-%d")])
    if how is None:
        # No known picker: type the date like the portal's other pages (dd/mm/yyyy).
        box.click()
        box.fill(target.strftime(typed_format))
        box.press("Tab")
        how = "typed:" + box.input_value()
    page.wait_for_timeout(400)
    shown = box.input_value().strip()
    # Ask the date-picker which date it now holds (the box text may be
    # month/day/year, e.g. '12/06/2026' for 6 Dec).
    held = page.evaluate(O2PAY_HELD_DATE_JS, _as_handle(box))
    print(f"{label}: set via {how.split(':')[0]}, box shows '{shown}'"
          + (f", picker holds {held}." if held else "."))
    if held:
        ok = held == target.strftime("%Y-%m-%d") and _shown_date_either(shown, target)
    else:
        ok = _shown_date(shown) == target
    if not ok:
        save_debug(page, account_name, "date_not_set")
        raise RuntimeError(f"{label} shows '{shown}', not {target:%d/%m/%Y}. Send the debug screenshot.")


def open_o2pay_report(page, account_name, date_from, date_to):
    """Reports > Transaction Report, From/To dates. No Search: Export uses the dates directly."""
    try:
        page.get_by_text("Reports", exact=True).first.click(timeout=10000)
        page.wait_for_timeout(700)
        page.get_by_text("Transaction Report", exact=True).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Transaction Report directly.")
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    if "getprojects" not in page.url.lower():
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    if on_login_page(page) or "sessionexpire" in page.url.lower():
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    page.locator("input[placeholder='From Date' i], input[id*='from' i]").first.wait_for(state="visible", timeout=30000)
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    set_o2pay_date(page, "From Date", date_from, account_name)
    set_o2pay_date(page, "To Date", date_to, account_name)
    _O2PAY_RANGE[account_name] = (date_from, date_to)


O2PAY_EXPORT_JS = r"""() => {
  // Buttons in the same filter row as the To Date box, skipping calendar
  // icons (inside the date box group) and the search magnifier.
  const to = [...document.querySelectorAll('input')].find(i => /to\s*date/i.test(i.placeholder || ''));
  const usable = row => [...row.querySelectorAll("button, a.btn, a[class*='btn'], input[type=button], input[type=submit]")]
    .filter(b => b.getClientRects().length && !b.closest('.input-group')
      && !b.querySelector("[class*='search' i]") && !/search/i.test((b.innerText || b.value || '') + ' ' + (b.title || '')));
  let row = to;
  while (row && usable(row).length < 1) row = row.parentElement;
  if (!row || row === document.body) return null;
  const buttons = usable(row);
  return buttons[buttons.length - 1];
}"""


def o2pay_export_button(page):
    """The red file icon at the right of the filter row (not the search magnifier)."""
    element = page.evaluate_handle(O2PAY_EXPORT_JS).as_element()
    if element is not None:
        return element
    outside_menu = ":not(nav *):not(aside *):not([class*='sidebar' i] *)"
    return _first_visible(page.locator(", ".join(
        f"{tag}{outside_menu}" for tag in (
            "button:has(i[class*='excel' i])", "a:has(i[class*='excel' i])",
            "button:has(i[class*='fa-file' i])", "button[title*='export' i]", "button[title*='excel' i]",
            "a[title*='export' i]", "a[title*='excel' i]"))))


_O2PAY_RANGE = {}
_RDP_RANGE = {}
# The Export button sends the date boxes as shown (12/06/2026). If the server
# rejects that, the other common forms are tried; the data dates in the final
# workbook name show which period was really returned.
O2PAY_DATE_FORMATS = ("%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d-%b-%Y")
# Fetch from inside the page so cookies, browser headers and referrer are
# exactly what the site's own Export button sends.
O2PAY_FETCH_JS = r"""
async (url) => {
  const r = await fetch(url, {credentials: 'include'});
  const buf = new Uint8Array(await r.arrayBuffer());
  let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
  return {status: r.status, url: r.url, type: r.headers.get('content-type') || '',
          disposition: r.headers.get('content-disposition') || '', b64: btoa(bin)};
}
"""


def _o2pay_detect_date_order(file_path, start, end):
    """Decide from the file itself whether 12-06-2026 means 6 Dec or 12 Jun:
    pick the reading that puts the rows inside the requested dates."""
    global MONTH_FIRST_DATES
    try:
        headers, rows = read_export(file_path)
    except Exception:
        return
    columns = [i for i, h in enumerate(headers) if column_kind(h) == "timestamp"]
    votes = {True: 0, False: 0}
    for row in rows[:500]:
        for i in columns:
            for month_first in (True, False):
                MONTH_FIRST_DATES = month_first
                stamp = parse_timestamp(row[i])
                if stamp and start <= stamp.date() <= end:
                    votes[month_first] += 1
    MONTH_FIRST_DATES = votes[True] >= votes[False]
    print("File dates read as", "month-day-year." if MONTH_FIRST_DATES else "day-month-year.")


def _o2pay_fetch_part(page, account_name, folder, start, end):
    import base64
    problems = []
    for fmt in O2PAY_DATE_FORMATS:
        url = (f"{BASE_URL}/Report/TransactionExport?fromdate={start.strftime(fmt)}"
               f"&todate={end.strftime(fmt)}&mobilenumber=")
        result = page.evaluate(O2PAY_FETCH_JS, url)
        body = base64.b64decode(result["b64"])
        kind, disposition = result["type"].lower(), result["disposition"]
        snippet = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", body[:6000].decode("utf-8", "ignore"))).strip()[:160]
        if "sessionexpire" in result["url"].lower() or "/login" in result["url"].lower():
            raise RuntimeError(f"{LABEL} session expired before the export.")
        if result["status"] != 200 or not body:
            problems.append(f"{start.strftime(fmt)}: HTTP {result['status']} {snippet}")
            print(f"Export with dates like {start.strftime(fmt)} failed (HTTP {result['status']}).")
            continue
        if "html" in kind and not disposition and b"<table" not in body[:200000].lower():
            problems.append(f"{start.strftime(fmt)}: page instead of file: {snippet}")
            print(f"Export with dates like {start.strftime(fmt)} returned a page, not a file.")
            continue
        found = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', disposition, re.I)
        name = Path(found.group(1)).name if found else ""
        suffix = Path(name).suffix.lower() if name else ""
        if suffix not in {".xls", ".xlsx", ".csv"}:
            suffix = ".xlsx" if body[:2] == b"PK" else (".xls" if b"<" in body[:500] or body[:4] == b"\xd0\xcf\x11\xe0" else ".csv")
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        destination = folder / f"{OUTPUT_PREFIX}{start:%Y%m%d}_{end:%Y%m%d}_{stamp}{suffix}"
        destination.write_bytes(body)
        print(f"Portal file saved (dates sent as {start.strftime(fmt)}):", destination)
        _o2pay_detect_date_order(destination, start, end)
        return destination
    save_debug(page, account_name, "export_failed")
    raise RuntimeError(f"{LABEL} export failed for every date format. " + " | ".join(problems)[:600])


def o2pay_export(page, account_name, folder):
    """The Export button just opens /Report/TransactionExport?fromdate=MM/DD/YYYY&todate=...
    (the site allows at most 7 days per export). Fetch that same address with the
    signed-in session, 7 days at a time, instead of letting the tab navigate away."""
    date_from, date_to = _O2PAY_RANGE[account_name]
    files = []
    start = date_from
    while start <= date_to:
        end = min(start + timedelta(days=6), date_to)
        print(f"Exporting {start:%d %b %Y} to {end:%d %b %Y}.")
        files.append(_o2pay_fetch_part(page, account_name, folder, start, end))
        start = end + timedelta(days=1)
    if len(files) == 1:
        return files[0]
    # Several 7-day files: join them into one raw file (one header row).
    headers, rows = [], []
    for part in files:
        part_headers, part_rows = read_export(part)
        if part_headers and not headers:
            headers = part_headers
        rows.extend(part_rows)
    combined = folder / f"{OUTPUT_PREFIX}{date_from:%Y%m%d}_{date_to:%Y%m%d}_joined_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(combined, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(["" if value is None else value for value in row] for row in rows)
    print("Joined", len(files), "export files:", combined)
    return combined


RDP_DATE_BOX_JS = r"""
(label) => {
  // The input right after the 'From-Date' / 'To-Date' caption.
  const caption = [...document.querySelectorAll('label, span, div, b, strong, p')]
    .find(e => e.children.length === 0 && (e.innerText || '').trim().toLowerCase() === label.toLowerCase());
  if (!caption) return null;
  let box = caption.parentElement;
  while (box && !box.querySelector('input:not([type=hidden])')) box = box.parentElement;
  return box ? box.querySelector('input:not([type=hidden])') : null;
}
"""


def _rdp_date_box(page, label):
    direct = page.locator("#txtFromDate" if label.lower().startswith("from") else "#txtToDate")
    if direct.count():
        return direct.first
    element = page.evaluate_handle(RDP_DATE_BOX_JS, label).as_element()
    if element is not None:
        return element
    key = "from" if label.lower().startswith("from") else "to"
    return _first_visible(page.locator(f"input[id*='{key}' i]:not([type=hidden]), input[name*='{key}' i]:not([type=hidden])"))


def rdp_export(page, account_name, folder):
    """Export opens /Export/ExportCSV?rt=7&f=dd/mm/yyyy&e=dd/mm/yyyy (the site's own
    Export button builds this address). Fetch it with the signed-in page instead of
    letting the tab navigate away."""
    try:
        return _rdp_fetch_export(page, account_name, folder)
    except Exception as error:
        if account_name in _RDP_SEARCHED or "session expired" in str(error):
            raise
        print(f"Direct export did not work ({key_error(error)}); opening New-Recharge Report and searching first.")
        date_from, date_to = _RDP_RANGE[account_name]
        _open_rdp_report_full(page, account_name, date_from, date_to)
        return _rdp_fetch_export(page, account_name, folder)


def _rdp_fetch_export(page, account_name, folder):
    import base64
    date_from, date_to = _RDP_RANGE[account_name]
    url = f"{BASE_URL}/Export/ExportCSV?rt=7&f={date_from:%d/%m/%Y}&e={date_to:%d/%m/%Y}"
    print("Exporting (same address as the Export button).")
    result = page.evaluate(O2PAY_FETCH_JS, url)
    body = base64.b64decode(result["b64"])
    snippet = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", body[:6000].decode("utf-8", "ignore"))).strip()[:200]
    if "/account" in result["url"].lower():
        raise RuntimeError(f"{LABEL} session expired before the export.")
    if result["status"] != 200 or not body:
        save_debug(page, account_name, "export_failed")
        raise RuntimeError(f"{LABEL} export failed (HTTP {result['status']}): {snippet}")
    if "html" in result["type"].lower() and not result["disposition"] and b"<table" not in body[:200000].lower():
        save_debug(page, account_name, "export_failed")
        raise RuntimeError(f"{LABEL} export returned a page, not a file: {snippet}")
    found = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', result["disposition"], re.I)
    suffix = Path(found.group(1)).suffix.lower() if found else ""
    if suffix not in {".xls", ".xlsx", ".csv"}:
        suffix = ".xlsx" if body[:2] == b"PK" else (".xls" if body.lstrip()[:1] == b"<" else ".csv")
    destination = folder / f"{OUTPUT_PREFIX}{date_from:%Y%m%d}_{date_to:%Y%m%d}_{datetime.now():%Y%m%d_%H%M%S}{suffix}"
    destination.write_bytes(body)
    print("Portal file saved:", destination)
    _o2pay_detect_date_order(destination, date_from, date_to)
    return destination


_RDP_SEARCHED = set()


def open_rdp_report(page, account_name, date_from, date_to):
    """Fast path: the export address carries the dates itself, so the slow on-page
    Search (it draws every row, 20,000+ on the Pakhi IDs) is skipped. rdp_export
    falls back to the full page Search only if the direct export does not work."""
    if on_login_page(page) or "/account" in page.url.lower():
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    _RDP_RANGE[account_name] = (date_from, date_to)
    _RDP_SEARCHED.discard(account_name)
    print(f"Dates {date_from:%d/%m/%Y} to {date_to:%d/%m/%Y}: exporting directly (no on-page Search).")


def _open_rdp_report_full(page, account_name, date_from, date_to):
    """Reports > Recharge Reports > New-Recharge Report, Show/Hide, dates, Search."""
    _RDP_SEARCHED.add(account_name)
    try:
        page.locator("a").filter(has_text=re.compile(r"^\s*Reports\s*$", re.I)).first.hover(timeout=10000)
        page.wait_for_timeout(500)
        page.locator("a").filter(has_text=re.compile(r"^\s*Recharge Reports\s*$", re.I)).first.hover(timeout=10000)
        page.wait_for_timeout(500)
        page.locator("a").filter(has_text=re.compile(r"^\s*New.?Recharge Report\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening New-Recharge Report directly.")
    if "recharge2" not in page.url.lower():
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    if on_login_page(page) or "/account" in page.url.lower():
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    from_box = _rdp_date_box(page, "From-Date")
    if from_box is None or not from_box.is_visible():
        # The red Show/Hide text sits in the panel header (#btnClose), which toggles the panel.
        toggle = _first_visible(page.locator("#btnClose"))
        if toggle is None:
            toggle = _first_visible(page.locator("a, button, span, div").filter(
                has_text=re.compile(r"^\s*Show\s*/\s*Hide\s*$", re.I)))
        if toggle is None:
            save_debug(page, account_name, "show_hide_not_found")
            raise RuntimeError("The Show/Hide link was not found on New-Recharge Report.")
        toggle.click()
        page.wait_for_timeout(1000)
        from_box = _rdp_date_box(page, "From-Date")
    to_box = _rdp_date_box(page, "To-Date")
    if from_box is None or to_box is None:
        save_debug(page, account_name, "date_box_not_found")
        raise RuntimeError("The From-Date / To-Date boxes were not found after Show/Hide.")
    set_o2pay_date(page, "From-Date", date_from, account_name, box=from_box)
    set_o2pay_date(page, "To-Date", date_to, account_name, box=to_box)
    _RDP_RANGE[account_name] = (date_from, date_to)
    search = _first_visible(page.locator("#btnSearch"))
    if search is None:
        search = _first_visible(page.locator("button, input[type=button], input[type=submit], a.btn").filter(
        has_text=re.compile(r"^\s*Search\s*$", re.I)))
    if search is None:
        search = _first_visible(page.locator("input[type=button][value='Search' i], input[type=submit][value='Search' i]"))
    if search is None:
        save_debug(page, account_name, "search_button_not_found")
        raise RuntimeError("The Search button was not found on New-Recharge Report.")
    print("Clicking Search.")
    search.click()
    try:
        page.wait_for_load_state("networkidle", timeout=120000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    # Search may reload the page: the boxes must still hold the requested dates.
    for label, target in (("From-Date", date_from), ("To-Date", date_to)):
        box = _rdp_date_box(page, label)
        if box is not None and box.input_value().strip() and _shown_date(box.input_value()) != target:
            page_dates_unconfirmed(page, account_name, f"{label} shows {box.input_value()} after Search, not {target:%d/%m/%Y}.")


_REX_RANGE = {}
_RPAY_RANGE = {}


def open_rex_report(page, account_name, date_from, date_to):
    """Downloads CSV > Purchase Report (one date per download)."""
    try:
        page.locator("a, button").filter(has_text=re.compile(r"^\s*Downloads CSV\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_timeout(600)
        page.locator("a").filter(has_text=re.compile(r"^\s*Purchase Report\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        print("Menu click did not work; opening Purchase Report directly.")
    if "purchasereport" not in page.url.lower():
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
    if "/user/" not in page.url.lower():
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    _REX_RANGE[account_name] = (date_from, date_to)


def _rex_date_box(page):
    box = _first_visible(page.locator("input[type=date], input[id*='date' i]:not([type=hidden]), input[name*='date' i]:not([type=hidden])"))
    if box is None:
        box = _first_visible(page.locator("main input:not([type=hidden]), .card input:not([type=hidden]), form input:not([type=hidden])"))
    return box


def _pump(page, ms):
    """Wait while letting Playwright deliver events, even if this tab has closed."""
    for candidate in [page] + list(page.context.pages):
        try:
            if not candidate.is_closed():
                candidate.wait_for_timeout(ms)
                return
        except Exception:
            continue
    time.sleep(ms / 1000)


def catch_file(page, trigger, folder, timeout_seconds=300):
    """Click and keep the file, whether the browser downloads it or the tab is sent
    to a file address (then the response is kept). Works even if the tab closes."""
    downloads, responses = [], []
    context = page.context

    def on_response(response):
        try:
            disposition = response.headers.get("content-disposition") or ""
            if "attachment" in disposition.lower():
                responses.append((response, disposition))
        except Exception:
            pass

    context.on("response", on_response)
    page.on("download", lambda d: downloads.append(d))
    context.on("page", lambda extra: extra.on("download", lambda d: downloads.append(d)))
    trigger.click()
    deadline = time.time() + timeout_seconds
    while time.time() < deadline and not downloads and not responses:
        _pump(page, 1000)
    if responses and not downloads:
        # A file address opened in the tab usually turns into a browser download.
        for _ in range(10):
            if downloads:
                break
            _pump(page, 1000)
    try:
        context.remove_listener("response", on_response)
    except Exception:
        pass
    if downloads:
        return save_download(downloads[0], folder)
    if responses:
        response, disposition = responses[0]
        found = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', disposition, re.I)
        name = Path(found.group(1)).name if found else f"{OUTPUT_PREFIX}export.csv"
        destination = folder / f"{Path(name).stem}_{datetime.now():%Y%m%d_%H%M%S}{Path(name).suffix or '.csv'}"
        try:
            body = response.body()
        except Exception as error:
            raise RuntimeError(f"{LABEL} sent a file but it could not be read: {error}")
        destination.write_bytes(body)
        print("Portal file saved:", destination)
        return destination
    raise RuntimeError(f"No file was downloaded from {LABEL} within {timeout_seconds // 60} minutes.")


def join_raw_files(files, folder, date_from, date_to):
    """Several part files (one per date or 7-day block) -> one raw CSV, one header."""
    if len(files) == 1:
        return files[0]
    headers, rows = [], []
    for part in files:
        part_headers, part_rows = read_export(part)
        if part_headers and not headers:
            headers = part_headers
        rows.extend(part_rows)
    combined = folder / f"{OUTPUT_PREFIX}{date_from:%Y%m%d}_{date_to:%Y%m%d}_joined_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(combined, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(["" if value is None else value for value in row] for row in rows)
    print("Joined", len(files), "files:", combined)
    return combined


def rex_export(page, account_name, folder):
    date_from, date_to = _REX_RANGE[account_name]
    files = []
    day = date_from
    while day <= date_to:
        if "purchasereport" not in page.url.lower():
            page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(1500)
        box = _rex_date_box(page)
        if box is None:
            save_debug(page, account_name, "date_box_not_found")
            raise RuntimeError("The Date box was not found on Purchase Report.")
        how = page.evaluate(O2PAY_SET_DATE_JS, [_as_handle(box), day.strftime("%Y-%m-%d")])
        if how is None:
            box.fill(day.strftime("%Y-%m-%d"))
            box.press("Escape")
        page.wait_for_timeout(400)
        shown = box.input_value().strip()
        if _shown_date(shown) != day:
            save_debug(page, account_name, "date_not_set")
            raise RuntimeError(f"Date shows '{shown}', not {day:%Y-%m-%d}. Send the debug screenshot.")
        print(f"Date set to {shown}; clicking Download.")
        page.keyboard.press("Escape")
        button = _first_visible(page.locator("button, a, input[type=button], input[type=submit]").filter(
            has_text=re.compile(r"^\s*Download\s*$", re.I)))
        if button is None:
            button = _first_visible(page.locator("input[value='Download' i]"))
        if button is None:
            save_debug(page, account_name, "download_button_not_found")
            raise RuntimeError("The Download button was not found on Purchase Report.")
        files.append(catch_file(page, button, folder))
        day += timedelta(days=1)
    raw = join_raw_files(files, folder, date_from, date_to)
    _o2pay_detect_date_order(raw, date_from, date_to)
    return raw


def open_rpay_report(page, account_name, date_from, date_to):
    """Report > Recharge Report, Days = Custom, From/To (dd-MMM-yyyy), Search."""
    try:
        page.locator("a, span").filter(has_text=re.compile(r"^\s*Report\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_timeout(700)
        page.locator("a").filter(has_text=re.compile(r"^\s*Recharge Report\s*$", re.I)).first.click(timeout=10000)
        page.wait_for_load_state("domcontentloaded", timeout=60000)
    except Exception:
        save_debug(page, account_name, "menu_not_found")
        raise RuntimeError("Report > Recharge Report was not found in the menu. Send the debug screenshot.")
    page.wait_for_timeout(1500)
    print("Recharge Report:", page.url)
    days = None
    for index in range(page.locator("select").count()):
        candidate = page.locator("select").nth(index)
        if candidate.is_visible() and "custom" in candidate.inner_text().lower():
            days = candidate
            break
    if days is None:
        save_debug(page, account_name, "days_not_found")
        raise RuntimeError("The Days box (Today / Yesterday / Custom) was not found on Recharge Report.")
    days.select_option(label="Custom")
    try:
        page.wait_for_load_state("networkidle", timeout=30000)  # the page may post back
    except Exception:
        pass
    page.wait_for_timeout(1500)
    boxes = page.locator("input[placeholder='dd-MMM-yyyy' i]:visible")
    if boxes.count() < 2:
        save_debug(page, account_name, "date_box_not_found")
        raise RuntimeError("The From / To boxes did not appear after choosing Custom.")
    set_o2pay_date(page, "From", date_from, account_name, box=boxes.nth(0), typed_format="%d-%b-%Y")
    set_o2pay_date(page, "To", date_to, account_name, box=boxes.nth(1), typed_format="%d-%b-%Y")
    search = _first_visible(page.locator("button, input[type=submit], input[type=button], a.btn").filter(
        has_text=re.compile(r"^\s*Search\s*$", re.I)))
    if search is None:
        search = _first_visible(page.locator("input[value='Search' i]"))
    if search is None:
        save_debug(page, account_name, "search_button_not_found")
        raise RuntimeError("The Search button was not found on Recharge Report.")
    print("Clicking Search.")
    search.click()
    try:
        page.wait_for_load_state("networkidle", timeout=180000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    boxes = page.locator("input[placeholder='dd-MMM-yyyy' i]")
    if boxes.count() >= 2:
        shown = (boxes.nth(0).input_value().strip(), boxes.nth(1).input_value().strip())
        if (_shown_date(shown[0]), _shown_date(shown[1])) != (date_from, date_to):
            page_dates_unconfirmed(page, account_name, f"After Search the page shows {shown[0]} to {shown[1]}, not the requested dates.")
    _RPAY_RANGE[account_name] = (date_from, date_to)


def rpay_export(page, account_name, folder):
    button = _first_visible(page.locator(
        "input[type=image][src*='excel' i], a:has(img[src*='excel' i]), img[src*='excel' i], "
        "[id*='excel' i]:not(input[type=text]), [title*='excel' i], a:has(i[class*='excel' i]), "
        "button:has(i[class*='excel' i]), a:has(svg[class*='excel' i])"))
    if button is None:
        save_debug(page, account_name, "excel_button_not_found")
        raise RuntimeError("The Excel button was not found on Recharge Report.")
    print("Clicking the Excel button.")
    raw = catch_file(page, button, folder, timeout_seconds=600)
    date_from, date_to = _RPAY_RANGE[account_name]
    _o2pay_detect_date_order(raw, date_from, date_to)
    return raw


JRI_SET_DATE_JS = r"""
([el, text]) => {
  el.removeAttribute('readonly');
  el.value = text;
  const $ = window.jQuery;
  if ($) {
    const picker = $(el).data('daterangepicker');
    if (picker) { picker.setStartDate(text); picker.setEndDate(text); el.value = text; }
    $(el).trigger('change');
  } else {
    el.dispatchEvent(new Event('change', {bubbles: true}));
  }
  return el.value;
}
"""

# Picks an option of the (bootstrap-select) drop-down that offers it, e.g. Success or Withdrawals.
JRI_SELECT_JS = r"""
(pattern) => {
  const re = new RegExp(pattern, 'i');
  for (const select of document.querySelectorAll('select')) {
    const option = [...select.options].find(o => re.test((o.textContent || '').trim()));
    if (!option) continue;
    select.value = option.value;
    option.selected = true;
    const $ = window.jQuery;
    if ($) {
      if ($.fn.selectpicker) { try { $(select).selectpicker('refresh'); } catch (e) {} }
      $(select).trigger('change');
    } else {
      select.dispatchEvent(new Event('change', {bubbles: true}));
    }
    return (option.textContent || '').trim();
  }
  return null;
}
"""

JRI_DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{4}\s+\d{1,2}:\d{2}\s*[AP]M$", re.I)


def _jri_date_boxes(page):
    boxes = []
    inputs = page.locator("input[type=text]:visible, input:not([type]):visible")
    for index in range(inputs.count()):
        box = inputs.nth(index)
        try:
            if JRI_DATE_RE.match((box.input_value() or "").strip()):
                boxes.append(box)
        except Exception:
            continue
    return boxes


def _jri_open_menu(page, item, account_name):
    link = _first_visible(page.locator("a").filter(has_text=re.compile(rf"^\s*{item}\s*$", re.I)))
    if link is None:
        save_debug(page, account_name, "menu_not_found")
        raise RuntimeError(f"The {item} menu was not found on {LABEL}.")
    # A heavy JRI page can keep the browser busy for minutes on a slow PC:
    # let clicks and reads wait for it instead of failing after 30 s.
    page.set_default_timeout(180000)
    link.click()
    checks = (OCPM_WAIT_SECONDS if OCPM_MODE else 180) * 2  # heavy accounts load slowly
    for check in range(checks):
        page.wait_for_timeout(500)
        if check == checks // 2:  # still the old page half-way: click the menu once more
            again = _first_visible(page.locator("a").filter(has_text=re.compile(rf"^\s*{item}\s*$", re.I)))
            if again is not None:
                again.click()
        if len(_jri_date_boxes(page)) >= 2 and _first_visible(page.locator("button, a, input[type=button]").filter(
                has_text=re.compile(r"^\s*Search\s*$", re.I))) is not None:
            return
    save_debug(page, account_name, "page_not_ready")
    raise RuntimeError(f"The {item} page on {LABEL} did not show its date boxes and Search button.")


def _jri_search(page, account_name, item, date_from, date_to, choice):
    """Open a side-menu page, set the two date-time boxes, pick the drop-down choice, Search."""
    _jri_open_menu(page, item, account_name)
    start_text = f"{date_from:%d/%m/%Y} 12:00 AM"
    end_text = f"{date_to:%d/%m/%Y} 11:59 PM"
    boxes = _jri_date_boxes(page)
    page.evaluate(JRI_SET_DATE_JS, [boxes[0].element_handle(), start_text])
    page.evaluate(JRI_SET_DATE_JS, [boxes[1].element_handle(), end_text])
    page.keyboard.press("Escape")
    picked = page.evaluate(JRI_SELECT_JS, rf"^{choice}$")
    if picked is None:
        # Drop-down without a hidden <select>: open it and click the entry.
        toggle = _first_visible(page.locator("button.dropdown-toggle, .dropdown-toggle"))
        if toggle is not None:
            toggle.click()
            page.wait_for_timeout(500)
            entry = _first_visible(page.locator("li a, li span, .dropdown-menu a").filter(
                has_text=re.compile(rf"^\s*{choice}\s*$", re.I)))
            if entry is not None:
                entry.click()
                picked = choice
    if picked is None:
        save_debug(page, account_name, "choice_not_found")
        raise RuntimeError(f"Could not choose {choice} on {LABEL} {item}.")
    print(f"{item}: {start_text} to {end_text}, {picked}; clicking Search.")
    _first_visible(page.locator("button, a, input[type=button]").filter(
        has_text=re.compile(r"^\s*Search\s*$", re.I))).click()
    try:
        page.wait_for_load_state("networkidle", timeout=180000)
    except Exception:
        pass
    page.wait_for_timeout(2500)
    shown = [(box.input_value() or "").strip() for box in _jri_date_boxes(page)[:2]]
    if shown != [start_text, end_text]:
        page_dates_unconfirmed(page, account_name, f"{LABEL} {item} shows {' to '.join(shown) or 'no dates'} after Search, "
                           f"not {start_text} to {end_text}.")


def _jri_export(page, account_name, item, folder):
    button = None
    for second in range(180):  # the Export button shows once the rows have loaded
        button = _first_visible(page.locator("button, a").filter(has_text=re.compile(r"^\s*Export\s*$", re.I)))
        if button is not None:
            break
        if second >= 15 and second % 5 == 0 and re.search(r"no records found", body_text(page), re.I):
            break  # an empty day: no need to wait the full 3 minutes
        page.wait_for_timeout(1000)
    if button is None:
        save_debug(page, account_name, "export_not_found")
        raise RuntimeError(f"The Export button did not appear on {LABEL} {item} (maybe no rows for this date).")
    print(f"Clicking Export on {item}.")
    return catch_file(page, button, folder, timeout_seconds=300)


def jri_card_export(page, account_name, date_from, date_to):
    """Corporate Card > dates > Withdrawals > Search > Export."""
    folder = account_folder(account_name)
    folder.mkdir(parents=True, exist_ok=True)
    _jri_search(page, account_name, "Corporate Card", date_from, date_to, "Withdrawals")
    return _jri_export(page, account_name, "Corporate Card", folder)


def open_report_and_search(page, account_name, date_from, date_to):
    if KIND == "jri":
        return _jri_search(page, account_name, "Transactions", date_from, date_to, "Success")
    if KIND == "rpay":
        return open_rpay_report(page, account_name, date_from, date_to)
    if KIND == "rex":
        return open_rex_report(page, account_name, date_from, date_to)
    if KIND == "rdp":
        return open_rdp_report(page, account_name, date_from, date_to)
    if KIND == "o2pay":
        return open_o2pay_report(page, account_name, date_from, date_to)
    if KIND == "kai":
        return open_kai_report(page, account_name, date_from, date_to)
    if KIND == "allbills":
        return open_allbills_orders(page, account_name, date_from, date_to)
    if KIND == "rpee":
        return open_rpee_report(page, account_name, date_from, date_to)
    if KIND == "nexora":
        return open_nexora_history(page, account_name, date_from, date_to)
    if KIND == "rr_report":
        open_rr_report(page, account_name)
    elif KIND == "recharge_search":
        open_recharge_search(page, account_name)
    else:
        page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(1500)
    if on_login_page(page):
        raise RuntimeError(f"{LABEL} session expired before the report page opened.")
    dismiss_popups(page)
    from_text, to_text = portal_date(date_from), portal_date(date_to)
    from_field, to_field = date_inputs(page)
    set_date(page, from_field, from_text)
    set_date(page, to_field, to_text)
    if KIND == "recharge_search":
        choose_all_status(page)
    print(f"Date Range set to {from_text} to {to_text}; clicking Search.")
    if SEARCH_WAIT_SECONDS > 60:
        print(f"{LABEL} searches slowly: waiting up to {SEARCH_WAIT_SECONDS // 60} minutes for the results.")
        # Search may reload the whole page; let that page load take as long too.
        page.set_default_navigation_timeout(SEARCH_WAIT_SECONDS * 1000)
    global _SUMMARY_BEFORE_SEARCH
    _SUMMARY_BEFORE_SEARCH = None
    if OCPM_MODE and KIND == "ledger":  # the boxes show today until Search has really applied the dates
        try:
            _SUMMARY_BEFORE_SEARCH = page.evaluate(BALANCE_SUMMARY_JS)
        except Exception:
            pass
    if KIND == "rr_report":
        rr_buttons(page)[0].click()
    else:
        click_button(page, "Search").click()
    try:
        page.wait_for_load_state("networkidle", timeout=SEARCH_WAIT_SECONDS * 1000)
    except Exception:
        pass
    page.wait_for_timeout(1500)
    # After the search the page must still show the requested range;
    # otherwise the export would silently cover a different period.
    shown_from, shown_to = date_inputs(page)
    shown = (shown_from.input_value().strip(), shown_to.input_value().strip())
    if (read_portal_date(shown[0]), read_portal_date(shown[1])) != (date_from, date_to):
        page_dates_unconfirmed(page, account_name, f"Portal shows {shown[0]} to {shown[1]} after Search, not {from_text} to {to_text}.")


# The Download button submits the filter form (chkExport=Yes) and the server
# answers with the file. Sending that same form from inside the page keeps the
# tab open (letting the tab itself navigate to the file closed it).
RPEE_FORM_FETCH_JS = r"""
async () => {
  const button = document.querySelector('.btnDownloadSearchTransactions');
  const form = (button && button.closest('form')) || document.querySelector('#frmRechargeReport');
  if (!form) return {error: 'form not found'};
  const data = new URLSearchParams(new FormData(form));
  if (!data.has('chkExport')) data.set('chkExport', 'Yes');
  const r = await fetch(form.action, {method: 'POST', body: data, credentials: 'include'});
  const buf = new Uint8Array(await r.arrayBuffer());
  let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
  return {status: r.status, url: r.url, type: r.headers.get('content-type') || '',
          disposition: r.headers.get('content-disposition') || '', b64: btoa(bin),
          from: data.get('txtFromDate'), to: data.get('txtToDate')};
}
"""


def rpee_export(page, account_name, folder):
    import base64
    result = page.evaluate(RPEE_FORM_FETCH_JS)
    if result.get("error"):
        save_debug(page, account_name, "download_form_not_found")
        raise RuntimeError("The Download form was not found on Recharge Report.")
    print(f"Downloading (same form as the Download button, dates {result.get('from')} to {result.get('to')}).")
    body = base64.b64decode(result["b64"])
    snippet = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", body[:6000].decode("utf-8", "ignore"))).strip()[:200]
    if on_login_page(page) or "/login" in result["url"].lower():
        raise RuntimeError(f"{LABEL} session expired before the download.")
    if result["status"] != 200 or not body:
        save_debug(page, account_name, "download_failed")
        raise RuntimeError(f"{LABEL} download failed (HTTP {result['status']}): {snippet}")
    kind = result["type"].lower()
    if ("html" in kind or "json" in kind) and not result["disposition"] and b"<table" not in body[:200000].lower():
        save_debug(page, account_name, "download_failed")
        raise RuntimeError(f"{LABEL} download returned a page, not a file: {snippet}")
    found = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', result["disposition"], re.I)
    suffix = Path(found.group(1)).suffix.lower() if found else ""
    if suffix not in {".xls", ".xlsx", ".csv"}:
        suffix = ".xlsx" if body[:2] == b"PK" else (".xls" if body.lstrip()[:1] == b"<" else ".csv")
    destination = folder / f"{OUTPUT_PREFIX}{datetime.now():%Y%m%d_%H%M%S}{suffix}"
    destination.write_bytes(body)
    print("Portal file saved:", destination)
    return destination


def api_name_of(account_name):
    """The API name of one ID (e.g. NE Airtel A2Z SB Multi); its login if unknown."""
    for account in LOADED_ACCOUNTS:
        if account.get("name") == account_name:
            return account.get("api_name") or account.get("username") or account_name
    return account_name


# The portal's own download is only an input: it is kept out of the reports
# folder (in Windows' temp folder), so <Portal>_Reports holds just the final
# files, <API name> <date>.xlsx, with no per-ID folders.


def account_folder(account_name):
    """Where one ID's raw portal download goes (temp, not the reports folder)."""
    return RAW_ROOT / PORTAL_KEY / safe_file_name(api_name_of(account_name))


def name_raw_file(raw_file, account, date_from, date_to, label=None):
    """Rename one ID's downloaded file to <API name> 06-12-2026.<ext>
    (or <API name> Corporate Card 06-12-2026.<ext> when label says so)."""
    raw_file = Path(raw_file)
    name = account.get("api_name") or account["username"]
    if label:
        name = f"{name} {label}"
    target = raw_file.with_name(f"{safe_file_name(name)} {date_label(date_from, date_to)}{raw_file.suffix}")
    if target == raw_file:
        return raw_file
    if target.exists():
        target = target.with_name(f"{target.stem}_{datetime.now():%H%M%S}{target.suffix}")
    try:
        raw_file.rename(target)
        return target
    except OSError:
        return raw_file


# The balance boxes shown above the results after Search (openingbal, addbalance,
# baltransfer, addoldrefund, commission, surcharge, totalrecharge, closingbalance).
# Found by their headings, wherever they are on the page, not by position.
BALANCE_SUMMARY_JS = r"""
() => {
  const norm = t => (t || '').replace(/\s+/g, ' ').trim();
  const isBalance = heads => heads.some(h => /opening\s*bal/i.test(h)) && heads.some(h => /closing\s*bal/i.test(h));
  for (const table of document.querySelectorAll('table')) {
    if (!table.getClientRects().length) continue;
    const rows = [...table.querySelectorAll('tr')];
    if (rows.length < 2) continue;
    const heads = [...rows[0].querySelectorAll('th, td')].map(c => norm(c.innerText));
    if (!isBalance(heads)) continue;
    const values = [...rows[1].querySelectorAll('th, td')].map(c => norm(c.innerText));
    if (values.length !== heads.length) continue;
    return heads.map((h, i) => [h, values[i]]);
  }
  return null;
}
"""


# Any balance table on the page: the table whose headings include an opening
# and a closing balance. Returns its headings and every day row (TOTAL rows left
# out). A table laid out top-to-bottom (label in the first column, as GoyalPay's
# Quick Summary) is read too: then each label is a heading and the last column
# (TOTAL) its value.
OCPM_TABLE_JS = r"""
() => {
  const norm = t => (t || '').replace(/\s+/g, ' ').trim();
  const opening = h => /^op(ening)?[\s._-]*(bal(ance)?)?\.?$|opening\s*bal/i.test(h);
  const closing = h => /^(cl|closing|cosing)[\s._-]*(bal(ance)?)?\.?$|clos\w*\s*bal|cosing\s*bal|^expected$/i.test(h);
  for (const table of document.querySelectorAll('table')) {
    if (!table.getClientRects().length) continue;
    const rows = [...table.querySelectorAll('tr')].map(tr => [...tr.querySelectorAll('th, td')].map(c => norm(c.innerText)));
    const headIndex = rows.findIndex(r => r.some(opening) && r.some(closing));
    if (headIndex >= 0) {
      const heads = rows[headIndex];
      const data = rows.slice(headIndex + 1).filter(r => r.length === heads.length && r.some(v => v) && !/^total\b/i.test(r[0] || ''));
      if (data.length) return {heads, rows: data};
      continue;
    }
    const labels = rows.filter(r => r.length >= 2);
    if (labels.some(r => opening(r[0])) && labels.some(r => closing(r[0]))) {
      return {heads: labels.map(r => r[0]), rows: [labels.map(r => r[r.length - 1])]};
    }
  }
  return null;
}
"""


def _ocpm_pairs(found):
    """One (heading, value) list for the whole date range: opening from the first
    day, closing from the last day, every other amount added up."""
    heads, rows = found["heads"], found["rows"]
    if len(rows) == 1:
        return list(zip(heads, rows[0]))
    pairs = []
    for index, heading in enumerate(heads):
        values = [row[index] for row in rows]
        if re.search(r"date|day|user|name|sr\.?\s*no|action|txns", heading, re.I):
            pairs.append((heading, values[0] if values[0] == values[-1] else f"{values[0]} to {values[-1]}"))
        elif re.search(r"^op|opening", heading, re.I):
            pairs.append((heading, values[0]))
        elif re.search(r"^cl|clos|cosing", heading, re.I):
            pairs.append((heading, values[-1]))
        else:
            numbers = [_summary_number(value) for value in values]
            if all(isinstance(number, (int, float)) for number in numbers):
                pairs.append((heading, str(round(sum(numbers), 4))))
            else:
                pairs.append((heading, " / ".join(values)))
    return pairs


# OCPM pages with a lot of data can take minutes to load: wait up to this long for each step.
OCPM_WAIT_SECONDS = 180
OCPM_WAIT_MS = OCPM_WAIT_SECONDS * 1000


def _ocpm_read_table(page, account_name, wait_seconds=OCPM_WAIT_SECONDS):
    found = None
    for _ in range(wait_seconds):
        found = page.evaluate(OCPM_TABLE_JS)
        if found:
            break
        page.wait_for_timeout(1000)
    if not found:
        save_debug(page, account_name, "ocpm_table_not_found")
        raise RuntimeError("no opening / closing balance table on the page")
    return _ocpm_pairs(found)


def _ocpm_click_search(page):
    button = _first_visible(page.locator("button, input[type=submit], input[type=button], a.btn").filter(
        has_text=re.compile(r"^\s*search\s*$", re.I)))
    if button is None:
        button = _first_visible(page.locator("input[value='Search' i]"))
    if button is None:  # icon-only search button (magnifier)
        button = _first_visible(page.locator("button:has([class*='search' i]), a:has([class*='search' i]), "
                                             "button[title*='search' i]"))
    if button is None:  # a form with one submit button and no label (o2pay: magnifier in a <span>)
        submits = page.locator("button[type=submit]:visible, input[type=submit]:visible")
        if submits.count() == 1:
            button = submits.first
    if button is None:
        raise RuntimeError("the Search button was not found")
    button.click()
    page.wait_for_timeout(1000)
    try:  # User Ledger portals: the magnifier shows "Requesting" until the new figures are in
        page.wait_for_function("() => { const b = document.querySelector('#btnSearch');"
                               " return !b || !/requesting/i.test(b.innerText || ''); }", timeout=OCPM_WAIT_MS)
    except Exception:
        pass
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(2500)


def _ocpm_open_rdp(page, account_name, date_from, date_to):
    # The User-DayBook keeps the dates in its address: ?i=1&f=MM/DD/YYYY&e=MM/DD/YYYY.
    page.goto(f"{BASE_URL}/DailyReport/UserDayBook?i=1&f={date_from:%m/%d/%Y}&e={date_to:%m/%d/%Y}",
              wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(2500)
    boxes = [_rdp_date_box(page, "from-Date"), _rdp_date_box(page, "to-Date")]
    shown = [_shown_date((box.input_value() if box is not None else "") or "") for box in boxes]
    if shown != [date_from, date_to]:
        for label, box, target in (("from-Date", boxes[0], date_from), ("to-Date", boxes[1], date_to)):
            set_o2pay_date(page, label, target, account_name, box=box, typed_format="%m/%d/%Y")
        _ocpm_click_search(page)


def _ocpm_open_rex(page, account_name, date_from, date_to):
    page.goto(f"{BASE_URL}/User/ReportUser/BuyerDayBook", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(2000)
    boxes = page.locator("input[type=date]:visible")
    if boxes.count() < 2:
        boxes = page.locator("main input:visible, .card input:visible, form input:visible")
    if boxes.count() < 2:
        raise RuntimeError("the From Date / To Date boxes were not found")
    set_o2pay_date(page, "From Date", date_from, account_name, box=boxes.nth(0), typed_format="%Y-%m-%d")
    set_o2pay_date(page, "To Date", date_to, account_name, box=boxes.nth(1), typed_format="%Y-%m-%d")
    _ocpm_click_search(page)


def _ocpm_open_jri(page, account_name, date_from, date_to):
    reports = _first_visible(page.locator("a, span").filter(has_text=re.compile(r"^\s*Reports\s*$", re.I)))
    if reports is not None:
        reports.click()
        page.wait_for_timeout(800)
    _jri_open_menu(page, "Business Report", account_name)
    start_text, end_text = f"{date_from:%d/%m/%Y} 12:00 AM", f"{date_to:%d/%m/%Y} 11:59 PM"
    boxes = _jri_date_boxes(page)
    page.evaluate(JRI_SET_DATE_JS, [boxes[0].element_handle(), start_text])
    page.evaluate(JRI_SET_DATE_JS, [boxes[1].element_handle(), end_text])
    page.keyboard.press("Escape")
    _ocpm_click_search(page)
    shown = [(box.input_value() or "").strip() for box in _jri_date_boxes(page)[:2]]
    if shown != [start_text, end_text]:
        raise RuntimeError(f"Business Report shows {' to '.join(shown) or 'no dates'}, not {start_text} to {end_text}")


def _ocpm_open_kai(page, account_name, date_from, date_to):
    page.evaluate("""() => {
        const link = [...document.querySelectorAll('a[href]')].find(a => /\\/UserLedger\\/?$/i.test(a.getAttribute('href')));
        if (link) { link.click(); return; }
        history.pushState({}, '', '/UserLedger');
        window.dispatchEvent(new PopStateEvent('popstate', {state: {}}));
    }""")
    page.locator("input[name='FromDate']").first.wait_for(state="visible", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(1500)
    pick_mui_date(page, "From Date", date_from, account_name)
    pick_mui_date(page, "To Date", date_to, account_name)
    before = page.evaluate(OCPM_TABLE_JS)
    _ocpm_click_search(page)
    _ocpm_wait_new_figures(page, account_name, before, date_to)


def _nexora_range_text(date_from, date_to):
    return f"{date_from:%b} {date_from.day}, {date_from.year} → {date_to:%b} {date_to.day}, {date_to.year}"


def _nexora_shown_range(page):
    """(button, "Dec 13, 2026 → Dec 13, 2026") with the days written without a leading 0,
    whether the page shows "Dec 01" or "Dec 1", so it compares with _nexora_range_text."""
    trigger = _first_visible(page.locator("button[data-slot='popover-trigger'], button[aria-haspopup='dialog']").filter(
        has_text=re.compile(r"[A-Z][a-z]{2} \d{1,2}, \d{4}")))
    if trigger is None:
        return None, ""
    found = re.findall(r"([A-Z][a-z]{2}) (\d{1,2}), (\d{4})", trigger.inner_text())
    if not found:
        return trigger, ""
    parts = [f"{mon} {int(day)}, {year}" for mon, day, year in found]
    return trigger, " → ".join(parts if len(parts) > 1 else parts * 2)


def _nexora_pick_day(page, target):
    """Click one day in the open calendar, moving month by month to it."""
    from datetime import datetime as _dt
    label = re.compile(rf"{target:%B} {target.day}(st|nd|rd|th)?,? {target.year}", re.I)
    for _ in range(36):
        day = _first_visible(page.locator(f"[data-day='{target:%Y-%m-%d}'] button, button[data-day='{target:%Y-%m-%d}']"))
        if day is None:
            candidates = page.locator("[role='dialog'] button[aria-label], [data-slot='popover-content'] button[aria-label]")
            for index in range(candidates.count()):
                item = candidates.nth(index)
                if label.search(item.get_attribute("aria-label") or "") and item.is_visible():
                    day = item
                    break
        if day is not None:
            day.click()
            page.wait_for_timeout(400)
            return
        caption = _first_visible(page.locator("[role='dialog'] .rdp-caption_label, [role='dialog'] [class*='caption_label'], "
                                              "[data-slot='popover-content'] [class*='caption'], [role='dialog'] [role='status']"))
        shown = None
        if caption is not None:
            try:
                shown = _dt.strptime(re.sub(r"\s+", " ", caption.inner_text()).strip()[:20], "%B %Y").date()
            except ValueError:
                shown = None
        backwards = shown is None or (shown.year, shown.month) > (target.year, target.month)
        arrow = _first_visible(page.locator("[role='dialog'] button, [data-slot='popover-content'] button").filter(
            has=page.locator("xpath=self::*[contains(translate(@aria-label,'PREVIOUSNEXT','previousnext'),'"
                             + ("previous" if backwards else "next") + "')]")))
        if arrow is None:
            arrow = _first_visible(page.locator(
                "[role='dialog'] button[aria-label*='%s' i], [data-slot='popover-content'] button[aria-label*='%s' i]"
                % (("previous", "previous") if backwards else ("next", "next"))))
        if arrow is None:
            raise RuntimeError(f"could not move the Day Book calendar to {target:%B %Y}")
        arrow.click()
        page.wait_for_timeout(300)
    raise RuntimeError(f"{target:%d %b %Y} was not found in the Day Book calendar")


def _nexora_preset_range(page, date_from, date_to):
    """Day Book with Today / Yesterday / 7 days / 30 days / Pick dates buttons (Dec 2026 layout).
    Picks the day, then checks the table's Date column shows only that day."""
    today = date.today()
    if date_from == date_to and date_from in (today, today - timedelta(days=1)):
        name = "Today" if date_from == today else "Yesterday"
        page.get_by_role("button", name=name, exact=True).first.click(timeout=15000)
    else:
        page.get_by_role("button", name="Pick dates", exact=True).first.click(timeout=15000)
        page.wait_for_timeout(800)
        _nexora_pick_day(page, date_from)
        if date_to != date_from:
            _nexora_pick_day(page, date_to)
        apply = _first_visible(page.locator("[role='dialog'] button, [data-slot='popover-content'] button").filter(
            has_text=re.compile(r"^\s*(Apply|Done|OK|Search)\s*$", re.I)))
        if apply is not None:
            apply.click()
        page.keyboard.press("Escape")
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(2500)
    found = page.evaluate(OCPM_TABLE_JS)
    if not found or not found.get("rows"):
        raise RuntimeError("the Day Book table did not load")
    if not _ocpm_row_dates_ok(found, date_from, date_to):
        dates = ", ".join(row[0] for row in found["rows"])
        raise RuntimeError(f"Day Book shows {dates}, not {date_from:%d %b %Y} to {date_to:%d %b %Y}")
    print(f"Day Book set to {date_from:%d %b %Y}" + (f" to {date_to:%d %b %Y}." if date_to != date_from else "."))


def _ocpm_open_nexora(page, account_name, date_from, date_to):
    page.goto(f"{BASE_URL}/dashboard/user/day-book", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(2000)
    dismiss_popups(page)
    wanted = _nexora_range_text(date_from, date_to)
    trigger, shown = _nexora_shown_range(page)
    if trigger is None:
        return _nexora_preset_range(page, date_from, date_to)
    if shown != wanted:
        trigger.click()  # opens the calendar
        page.wait_for_timeout(800)
        _nexora_pick_day(page, date_from)
        _, shown = _nexora_shown_range(page)
        if date_to != date_from or shown != wanted:
            _nexora_pick_day(page, date_to)
        apply = _first_visible(page.locator("[role='dialog'] button, [data-slot='popover-content'] button").filter(
            has_text=re.compile(r"^\s*(Apply|Done|OK|Search)\s*$", re.I)))
        if apply is not None:
            apply.click()
        page.keyboard.press("Escape")
        try:
            page.wait_for_load_state("networkidle", timeout=60000)
        except Exception:
            pass
        page.wait_for_timeout(2500)
        _, shown = _nexora_shown_range(page)
    if shown != wanted:
        raise RuntimeError(f"Day Book shows {shown or 'no dates'}, not {wanted}")
    print(f"Day Book set to {shown}.")


def _ocpm_open_rpay(page, account_name, date_from, date_to):
    page.goto(f"{BASE_URL}/APIUser/DailyLedger.aspx", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(1500)
    days = None
    for index in range(page.locator("select").count()):
        candidate = page.locator("select").nth(index)
        if candidate.is_visible() and "custom" in candidate.inner_text().lower():
            days = candidate
            break
    if days is None:
        raise RuntimeError("the Days box has no Custom choice")
    days.select_option(label="Custom")
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(1500)
    boxes = page.locator("input[placeholder='dd-MMM-yyyy' i]:visible")
    if boxes.count() < 2:
        boxes = page.locator("input[type=text]:visible")
    if boxes.count() < 2:
        raise RuntimeError("the From / To boxes did not appear after choosing Custom")
    set_o2pay_date(page, "From", date_from, account_name, box=boxes.nth(0), typed_format="%d-%b-%Y")
    set_o2pay_date(page, "To", date_to, account_name, box=boxes.nth(1), typed_format="%d-%b-%Y")
    _ocpm_click_search(page)


def _ocpm_open_o2pay(page, account_name, date_from, date_to):
    page.goto(f"{BASE_URL}/Report/BalSummary", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.locator("input[placeholder='From Date' i], input[id*='from' i]").first.wait_for(state="visible", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(1500)
    set_o2pay_date(page, "From Date", date_from, account_name)
    set_o2pay_date(page, "To Date", date_to, account_name)
    _ocpm_click_search(page)


def _ocpm_open_rpee(page, account_name, date_from, date_to):
    page.goto(f"{BASE_URL}/accounts/account_ledger", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(2000)
    if page.locator("#txtFromDate").count() and page.locator("#txtToDate").count():
        from_text, to_text = f"{date_from:%d-%m-%Y}", f"{date_to:%d-%m-%Y}"
        if page.evaluate(RPEE_SET_DATES_JS, [from_text, to_text]) != "ok":
            raise RuntimeError("could not set the dates")
    else:
        boxes = [box for box in (_o2pay_date_box(page, "From Date"), _o2pay_date_box(page, "To Date")) if box is not None]
        if len(boxes) < 2:
            save_debug(page, account_name, "ocpm_dates_not_found")
            raise RuntimeError("the date boxes on Account Ledger were not found (send a screenshot of the top of that page)")
        set_o2pay_date(page, "From Date", date_from, account_name, box=boxes[0])
        set_o2pay_date(page, "To Date", date_to, account_name, box=boxes[1])
    quick = _first_visible(page.locator("button, a, input[type=submit], input[type=button]").filter(
        has_text=re.compile(r"quick|search|submit|show", re.I)))
    if quick is None:
        raise RuntimeError("the Search / Quick Summary button was not found")
    quick.click()
    try:
        page.wait_for_load_state("networkidle", timeout=60000)
    except Exception:
        pass
    page.wait_for_timeout(2500)


def _ocpm_idle(pairs):
    """No activity: every amount other than opening / closing is 0 and opening = closing.
    Such a day looks the same as today, so an unchanged summary is fine."""
    numbers = {_ocpm_key(h): _summary_number(v) for h, v in pairs}
    opening = next((n for k, n in numbers.items() if re.match(r"op", k)), None)
    closing = next((n for k, n in numbers.items() if re.match(r"cl|expected", k)), None)
    others = [n for k, n in numbers.items() if not re.match(r"op|cl|expected|date|user", k)]
    return (isinstance(opening, (int, float)) and opening == closing
            and all(not isinstance(n, (int, float)) or n == 0 for n in others))


OCPM_CHANGE_WAIT_SECONDS = 90  # how long Search may take to replace today's figures


def _ocpm_wait_new_figures(page, account_name, before, date_to):
    """The summary row first shows today's running figures. For a past day, wait until
    Search has replaced them, then until they stop changing; never read today's as that day."""
    deadline = time.time() + OCPM_WAIT_SECONDS
    current = page.evaluate(OCPM_TABLE_JS)
    if before and date_to < date.today():
        change_by = time.time() + OCPM_CHANGE_WAIT_SECONDS
        while current == before and time.time() < change_by:
            page.wait_for_timeout(2000)
            current = page.evaluate(OCPM_TABLE_JS)
        if current == before and not (current and _ocpm_idle(_ocpm_pairs(current))):
            save_debug(page, account_name, "ocpm_summary_not_updated")
            raise RuntimeError("The summary still shows today's figures after Search, "
                               f"not {date_to:%d-%m-%Y}. Nothing was saved for this ID.")
    stable = 0
    while stable < 2 and time.time() < deadline:  # same figures on 3 reads, 2 seconds apart
        page.wait_for_timeout(2000)
        again = page.evaluate(OCPM_TABLE_JS)
        stable = stable + 1 if again == current else 0
        current = again


def _ocpm_open_user_ledger(page, account_name, date_from, date_to):
    """RR / New Bansal / Marvalpay / MRecharge / Ambika / Brother: User Report > User Ledger,
    From and To Date, Search. The figures are in the row under Opening ... Expected."""
    try:
        page.get_by_text("User Report", exact=False).first.click(timeout=15000)
        page.wait_for_timeout(600)
        page.get_by_role("link", name="User Ledger", exact=True).first.click(timeout=15000)
        page.wait_for_url(re.compile(r"/UserLedger", re.I), timeout=30000)
    except Exception:
        print("Menu click did not work; opening User Ledger directly.")
        page.goto(f"{BASE_URL}/UserLedger", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.locator("xpath=//*[contains(normalize-space(text()),'From Date')]/following::input[not(@type='hidden')][1]"
                 ).first.wait_for(state="visible", timeout=OCPM_WAIT_MS)
    page.wait_for_timeout(1500)
    dismiss_popups(page)
    from_text, to_text = portal_date(date_from), portal_date(date_to)
    from_field, to_field = date_inputs(page)
    set_date(page, from_field, from_text)
    set_date(page, to_field, to_text)
    print(f"User Ledger dates set to {from_text} to {to_text}; clicking Search.")
    before = page.evaluate(OCPM_TABLE_JS)  # today's running figures, shown before Search
    _ocpm_click_search(page)
    _ocpm_wait_new_figures(page, account_name, before, date_to)
    shown = [(field.input_value() or "").strip() for field in date_inputs(page)]
    if shown != [from_text, to_text]:
        raise RuntimeError(f"User Ledger shows {' to '.join(shown) or 'no dates'}, not {from_text} to {to_text}")


def _ocpm_row_dates_ok(found, date_from, date_to):
    """True when the Date column holds only days inside the range (either d/m or m/d reading)."""
    heads = found["heads"]
    index = next((i for i, h in enumerate(heads) if re.search(r"date", h, re.I)), None)
    if index is None:
        return True
    for row in found["rows"]:
        text = row[index]
        days = []
        for a, b, y in re.findall(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", text):
            for d, m in ((int(a), int(b)), (int(b), int(a))):
                try:
                    days.append(date(int(y), m, d))
                except ValueError:
                    pass
        # "Thu, 31 Dec, 2026" (Nexora Day Book) or "Dec 31, 2026"
        for d, mon, y in re.findall(r"\b(\d{1,2}) ([A-Za-z]{3})[a-z]*,? (\d{4})", text) + [
                (d, mon, y) for mon, d, y in re.findall(r"\b([A-Za-z]{3})[a-z]* (\d{1,2}),? (\d{4})", text)]:
            try:
                days.append(datetime.strptime(f"{d} {mon[:3].title()} {y}", "%d %b %Y").date())
            except ValueError:
                pass
        if days and not any(date_from <= day <= date_to for day in days):
            return False
    return True


def _ocpm_open_instant(page, account_name, date_from, date_to):
    """InstantRecharge24: Account Statement > Daily Report, Start / End Date, Search."""
    try:
        page.get_by_text("Account Statement", exact=True).first.click(timeout=15000)
        page.wait_for_timeout(800)
        page.locator("a").filter(has_text=re.compile(r"^\s*Daily\s+Report\s*$", re.I)).first.click(timeout=15000)
        page.wait_for_url(re.compile(r"DailyReport", re.I), timeout=30000)
    except Exception:
        print("Menu click did not work; opening Daily Report directly.")
        page.goto(f"{BASE_URL}/ReCharge/Dealer/DailyReport.aspx", wait_until="domcontentloaded", timeout=OCPM_WAIT_MS)
    page.locator("input[type=submit][value='Search' i], button:text-is('Search')").first.wait_for(
        state="visible", timeout=OCPM_WAIT_MS)
    boxes = []
    for label in ("Start Date", "End Date"):
        box = page.locator(f"xpath=//*[contains(normalize-space(text()),'{label}')]/following::input"
                           f"[not(@type='hidden') and not(@type='submit') and not(@type='button')][1]")
        if box.count():
            boxes.append(box.first)
    if len(boxes) < 2:  # labels not in their own element: the first two visible text boxes
        texts = page.locator("input[type=text]:visible, input:not([type]):visible")
        boxes = [texts.nth(0), texts.nth(1)] if texts.count() >= 2 else []
    if len(boxes) < 2:
        save_debug(page, account_name, "page_not_ready")
        raise RuntimeError("The Start / End Date boxes were not found on Daily Report.")
    for box, value in zip(boxes, (date_from, date_to)):
        text = f"{value.month:02d}/{value.day:02d}/{value.year}"
        box.click()
        box.fill(text)
        page.keyboard.press("Escape")
        page.locator("body").click(position={"x": 5, "y": 5})
    print(f"Daily Report dates set to {date_from:%m/%d/%Y} to {date_to:%m/%d/%Y}; clicking Search.")
    _ocpm_click_search(page)
    found = None
    for _ in range(OCPM_WAIT_SECONDS):
        found = page.evaluate(OCPM_TABLE_JS)
        if found:
            break
        page.wait_for_timeout(1000)
    if found and not _ocpm_row_dates_ok(found, date_from, date_to):
        dates = [row[0] for row in found["rows"]]
        raise RuntimeError(f"Daily Report shows {', '.join(dates)}, not {date_from:%d-%m-%Y} to {date_to:%d-%m-%Y}")


OCPM_OPENERS = {"rdp": _ocpm_open_rdp, "rex": _ocpm_open_rex, "jri": _ocpm_open_jri, "kai": _ocpm_open_kai,
                "nexora": _ocpm_open_nexora, "rpay": _ocpm_open_rpay, "o2pay": _ocpm_open_o2pay, "rpee": _ocpm_open_rpee,
                "rr_report": _ocpm_open_user_ledger, "recharge_search": _ocpm_open_instant}


JRI_NOT_YET = "JRI_NOT_YET"  # read_ocpm_page: JRI shows a day's figures only after it ends


def read_ocpm_page(page, account_name, date_from, date_to):
    """After the download: open this portal's balance page (Day Book, Ledger,
    Business Report ...) for the same dates, click Search and read the figures.
    Never stops the download: a problem is only noted in the log."""
    opener = OCPM_OPENERS.get(KIND)
    if opener is None or page.is_closed():
        return None
    try:
        opener(page, account_name, date_from, date_to)
        pairs = _ocpm_read_table(page, account_name)
    except Exception as error:
        if KIND == "jri" and date_to >= date.today() and re.search(r"no records found", body_text(page), re.I):
            # JRI's Business Report has a day's figures only after that day has ended:
            # nothing to fix, so no screenshot and no second try (both only cost time).
            print(f"{account_name}: JRI's Business Report has no figures for today yet; fetch today's OCPM tomorrow.")
            return JRI_NOT_YET
        try:
            save_debug(page, account_name, "ocpm_not_read", str(error))
        except Exception:
            pass
        print(f"{account_name}: OCPM figures could not be read ({key_error(error)}); the download itself is kept.")
        return None
    print(f"{account_name}: OCPM figures read: " + ", ".join(f"{h} {v}" for h, v in pairs))
    return pairs


_SUMMARY_BEFORE_SEARCH = None


def wait_summary_for_dates(page, account_name, date_to):
    """Kohinoor-type ledgers: the balance boxes first show today's running figures. After
    Search they must change to the searched day and then stay the same, else stop (never
    save today's figures as the searched day)."""
    before = _SUMMARY_BEFORE_SEARCH
    deadline = time.time() + OCPM_WAIT_SECONDS
    current = None
    if before and date_to < date.today():
        change_by = time.time() + OCPM_CHANGE_WAIT_SECONDS
        while time.time() < change_by:
            current = page.evaluate(BALANCE_SUMMARY_JS)
            if current and current != before:
                break
            page.wait_for_timeout(2000)
        else:
            if _ocpm_idle(before):
                current = before
            else:
                save_debug(page, account_name, "ocpm_summary_not_updated")
                raise RuntimeError("The balance boxes still show today's figures after Search, "
                                   f"not {date_to:%d-%m-%Y}. Nothing was saved for this ID.")
    stable = 0
    while time.time() < deadline and stable < 2:  # same figures on 3 reads, 2 seconds apart
        page.wait_for_timeout(2000)
        again = page.evaluate(BALANCE_SUMMARY_JS)
        stable = stable + 1 if again == current else 0
        current = again
    save_debug(page, account_name, "ocpm_ledger_page")  # a copy of the page the figures came from


def read_balance_summary(page, account_name):
    """The balance boxes for the searched dates, as [(heading, value)], or None.
    Never stops the download: if the page has no such boxes, it is only noted."""
    try:
        pairs = page.evaluate(BALANCE_SUMMARY_JS)
    except Exception as error:
        print(f"{account_name}: balance summary could not be read ({key_error(error)}); continuing.")
        return None
    if not pairs:
        print(f"{account_name}: no balance summary (opening / closing balance) on this page; continuing.")
        return None
    print(f"{account_name}: balance summary read: " + ", ".join(f"{h} {v}" for h, v in pairs))
    return pairs


def export_report(page, account_name):
    folder = account_folder(account_name)
    folder.mkdir(parents=True, exist_ok=True)
    if KIND == "jri":
        return _jri_export(page, account_name, "Transactions", folder)
    dismiss_popups(page)
    if KIND == "nexora":
        download = nexora_export(page, account_name)
        return save_download(download, folder)
    if KIND == "o2pay":
        return o2pay_export(page, account_name, folder)
    if KIND == "rdp":
        return rdp_export(page, account_name, folder)
    if KIND == "rex":
        return rex_export(page, account_name, folder)
    if KIND == "rpay":
        return rpay_export(page, account_name, folder)
    if KIND == "kai":
        button = _first_visible(page.locator("button[type=submit]").filter(has_text=re.compile(r"^\s*SEARCH\s*$", re.I)))
        if button is None:
            save_debug(page, account_name, "search_button_not_found")
            raise RuntimeError("The SEARCH button was not found on Recharge Report.")
        print("Clicking SEARCH (with Export Type EXCEL the sheet downloads).")
        return kai_export(page, button, folder, account_name)
    if KIND == "allbills":
        button = _first_visible(page.locator("button").filter(has_text=re.compile(r"^\s*Download Excel\s*$", re.I)))
        if button is None:
            save_debug(page, account_name, "download_button_not_found")
            raise RuntimeError("The Download Excel button was not found on Orders.")
        print("Clicking Download Excel (the site prepares the file first).")
        return save_download(catch_download(page, button, timeout_seconds=600), folder)
    if KIND == "rpee":
        return rpee_export(page, account_name, folder)
    if KIND == "rr_report":
        trigger = rr_buttons(page)[1]
    elif KIND == "recharge_search":
        # Excel icon at the top right of the results (javascript __doPostBack ... lnkexcel2).
        button = page.locator("a[id*='lnkexcel2' i], a[href*='lnkexcel2' i]")
        if button.count() == 0:
            button = page.locator("a[id*='lnkexcel' i], a[href*='lnkexcel' i], input[id*='excel' i]")
        if button.count() == 0:
            save_debug(page, account_name, "excel_button_not_found")
            raise RuntimeError("The Excel export icon was not found on Search Requests.")
        trigger = button.first
    else:
        trigger = click_button(page, "Export")
    if EXPORT_WAIT_SECONDS > 120:
        print(f"Clicking Export; waiting up to {EXPORT_WAIT_SECONDS // 60} minutes for {LABEL} to send the file.")
    with page.expect_download(timeout=EXPORT_WAIT_SECONDS * 1000) as info:
        # Slow portals keep Export greyed out while the results load, and the click
        # then waits for the page to post back: allow the full export time for both
        # (the default 30 seconds was not enough for Friends Recharge).
        trigger.click(timeout=EXPORT_WAIT_SECONDS * 1000)
    return save_download(info.value, folder)


def kai_export(page, button, folder, account_name, timeout_seconds=600):
    """SEARCH with Export Type EXCEL: the site answers with a file link
    (ReportPath) and opens it in a new tab. Read that link from the site's
    answer and fetch the file in this logged-in session; a normal browser
    download is accepted too, whichever comes first."""
    from urllib.parse import urljoin
    links, downloads = [], []

    def on_response(response):
        try:
            if response.request.resource_type not in ("xhr", "fetch"):
                return
            body = response.text()
        except Exception:
            return
        found = re.search(r'ReportPath\\?"\s*:\s*\\?"(.+?)\\?"', body)
        if found and found.group(1).strip():
            links.append(urljoin(page.url, found.group(1).replace("\\", "").strip()))

    page.on("response", on_response)
    page.on("download", lambda d: downloads.append(d))
    page.context.on("page", lambda extra: extra.on("download", lambda d: downloads.append(d)))
    button.click()
    deadline = time.time() + timeout_seconds
    while time.time() < deadline and not links and not downloads:
        page.wait_for_timeout(1000)
    if downloads:
        return save_download(downloads[0], folder)
    if not links:
        save_debug(page, account_name, "export_link_not_found")
        raise RuntimeError(f"{LABEL} did not return an Excel file within {timeout_seconds // 60} minutes.")
    url = links[0]
    print("Excel file link received; downloading it.")
    response = page.context.request.get(url, timeout=300000)
    if not response.ok:
        raise RuntimeError(f"{LABEL} Excel file could not be downloaded (HTTP {response.status}).")
    name = Path(url.split("?")[0]).name or f"{OUTPUT_PREFIX}export.xlsx"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destination = folder / f"{Path(name).stem}_{stamp}{Path(name).suffix or '.xlsx'}"
    destination.write_bytes(response.body())
    if destination.stat().st_size == 0:
        raise RuntimeError(f"Downloaded {LABEL} file is empty.")
    print("Portal file saved:", destination)
    return destination


def catch_download(page, trigger, timeout_seconds=180):
    """Click and return the download, whether it starts in this tab or a new one."""
    collected = []
    page.on("download", lambda d: collected.append(d))
    page.context.on("page", lambda extra: extra.on("download", lambda d: collected.append(d)))
    trigger.click()
    deadline = time.time() + timeout_seconds
    while time.time() < deadline and not collected:
        page.wait_for_timeout(1000)
    if not collected:
        raise RuntimeError(f"No file was downloaded from {LABEL} within {timeout_seconds // 60} minutes.")
    return collected[0]


def save_download(download, folder):
    failure = download.failure()
    if failure:
        raise RuntimeError(f"Browser reported a download failure: {failure}")
    name = Path(download.suggested_filename or f"{OUTPUT_PREFIX}export.xls").name
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destination = folder / f"{Path(name).stem}_{stamp}{Path(name).suffix}"
    download.save_as(str(destination))
    if not destination.exists() or destination.stat().st_size == 0:
        raise RuntimeError(f"Downloaded {LABEL} file is missing or empty.")
    print("Portal file saved:", destination)
    return destination


NEXORA_EXPORT_ROWS_JS = r"""
() => {
  const button = [...document.querySelectorAll("button, a, [role='button']")]
    .find(b => /export current filters|export this list/i.test(b.innerText || '') && b.getClientRects().length > 0);
  if (!button) return null;
  let box = button;
  while (box && !/recent exports|earlier exports/i.test(box.innerText || '')) box = box.parentElement;
  if (!box) return [];
  const stamp = /\d{1,2} [A-Za-z]{3},\s*\d{1,2}:\d{2}\s*[ap]m/gi;
  const hits = [...box.querySelectorAll('*')].filter(e => {
    const text = e.innerText || ''; const found = text.match(stamp);
    return found && found.length === 1 && /download|failed|rows|—|-|processing|pending|queued|preparing/i.test(text.replace(found[0], ''));
  });
  const rows = hits.filter(e => !hits.some(o => o !== e && e.contains(o)));
  document.querySelectorAll('[data-rb-export-row]').forEach(e => e.removeAttribute('data-rb-export-row'));
  rows.forEach((r, i) => r.setAttribute('data-rb-export-row', String(i)));
  return rows.map(r => (r.innerText || '').replace(/\s+/g, ' ').trim());
}
"""


def _nexora_download_icon(page):
    return _first_visible(page.locator(
        "button[aria-label*='download' i], button[title*='download' i], "
        "button[aria-label*='export' i], button[title*='export' i], "
        "button:has(svg[class*='download' i])"
    ))


def _nexora_open_export_menu(page, account_name):
    rows = page.evaluate(NEXORA_EXPORT_ROWS_JS)
    if rows is not None:
        return rows
    icon = _nexora_download_icon(page)
    if icon is None:
        save_debug(page, account_name, "download_button_not_found")
        raise RuntimeError("The small download button was not found on Transaction History.")
    icon.click()
    page.wait_for_timeout(1200)
    rows = page.evaluate(NEXORA_EXPORT_ROWS_JS)
    if rows is None:
        save_debug(page, account_name, "export_menu_not_found")
        raise RuntimeError('The "Export current filters to CSV" menu did not open.')
    return rows


def nexora_export(page, account_name, wait_minutes=10):
    """Small download icon -> "Export current filters to CSV". The site builds the
    CSV in the background and lists it under Recent exports; when the new entry
    shows "Download", click it. Nothing else in the menu is clicked."""
    collected = []
    page.on("download", lambda d: collected.append(d))
    page.context.on("page", lambda extra: extra.on("download", lambda d: collected.append(d)))
    before = _nexora_open_export_menu(page, account_name)
    newest_before = before[0] if before else ""
    print("Clicking 'Export this list' (was 'Export current filters to CSV').")
    page.get_by_role("button", name=re.compile(r"export current filters|export this list", re.I)).first.click()
    deadline = time.time() + wait_minutes * 60
    while time.time() < deadline:
        page.wait_for_timeout(3000)
        if collected:  # the site downloaded the CSV straight away
            return collected[0]
        try:
            rows = _nexora_open_export_menu(page, account_name)
        except RuntimeError:
            continue
        if not rows or (rows[0] == newest_before and len(rows) <= len(before or [])):
            continue
        newest = rows[0]
        if re.search(r"failed", newest, re.I):
            save_debug(page, account_name, "export_failed")
            raise RuntimeError(f"Nexora reported the export as FAILED ({newest}).")
        # Older layout: a "Download" link; new layout (Dec 2026): a "18,724 rows" button.
        link = page.locator("[data-rb-export-row='0']").locator("a, button").filter(
            has_text=re.compile(r"^\s*(download|[\d,]+\s+rows?)\s*$", re.I))
        if link.count() == 0:
            print("Export still being prepared:", newest)
            continue
        print("New export ready:", newest)
        with page.expect_download(timeout=120000) as info:
            link.first.click()
        return info.value
    save_debug(page, account_name, "export_not_ready")
    raise RuntimeError(f"The Nexora export was not ready after {wait_minutes} minutes.")


def process_account(browser, account, date_from, date_to):
    """Download one account's portal file. The combined workbook is built in main()."""
    name = account["name"]
    _PAGE_DATES_UNCONFIRMED.discard(name)
    if OCPM_MODE and KIND != "ledger" and KIND not in OCPM_OPENERS:
        return ocpm_account(None, account, date_from, date_to)  # no balance page set up yet: no sign-in
    isolated = (KIND in ("recharge_search", "rr_report", "nexora", "rpee", "allbills", "kai", "o2pay", "rdp", "rex", "rpay", "jri")
                and not SHARED_SESSION) or not browser.contexts
    # Kohinoor/A2Z: reuse Chrome's own profile (its security check expects a
    # normal Chrome session). Multi-account portals: a fresh context per
    # account so logins never mix, like the RealRobo bots.
    remembered = session_file(account) if KIND in REMEMBER_KINDS else None
    if isolated and remembered is not None and remembered.is_file():
        print(f"Using this PC's saved {LABEL} sign-in for {name} (the portal remembers this device).")
        try:
            context = browser.new_context(accept_downloads=True, storage_state=str(remembered))
        except Exception as error:
            print(f"Saved {LABEL} sign-in could not be used ({error}); signing in fresh.")
            context = browser.new_context(accept_downloads=True)
    else:
        context = browser.new_context(accept_downloads=True) if isolated else browser.contexts[0]
    if REAL_LOCATION:
        print(f"Using this PC's real location for {LABEL} (no override).")
        try:
            # Allow the site to read the PC's REAL location (no fake position is set),
            # so it never waits on an unanswered "Allow location?" prompt.
            context.grant_permissions(["geolocation"], origin=BASE_URL)
            context.grant_permissions(["geolocation"], origin=BASE_URL.replace("://", "://www."))
        except Exception as error:
            print(f"Could not allow location for {LABEL}: {key_error(error)}")
    else:
        configure_location(context)
    # Never open WhatsApp / Telegram links from support buttons or pop-ups.
    # (Only in the bot's own browser session, never in your normal Chrome tabs.)
    if isolated:
        context.route(re.compile(r"https?://([^/]*\.)?(whatsapp\.com|wa\.me|telegram\.(me|org)|t\.me)/", re.I),
                      lambda route: route.abort())
    page = None
    if KIND == "rex":
        # Recharge Exchange: reuse the tab kept open from the last ID / last run,
        # so the next ID logs in there without a new OTP.
        host = urlparse(BASE_URL).hostname.replace("www.", "")
        for open_tab in context.pages:
            if host in (open_tab.url or "") and not open_tab.is_closed():
                page = open_tab
                print(f"Reusing the open {LABEL} tab.")
                break
    if page is None:
        page = context.new_page()
    mark_running(page)  # the tab title reads "BOT RUNNING" while this ID runs
    if isolated:
        # Close any extra tab a portal opens (for example a WhatsApp chat link).
        if KIND not in ("nexora", "rpee", "allbills", "kai", "o2pay", "rdp", "rex", "rpay", "jri"):
            context.on("page", lambda extra: extra.close() if extra is not page else None)
    # Browser alert()/confirm() boxes: log and accept so the run never freezes.
    page.on("dialog", lambda dialog: (print(f"Browser alert closed: {dialog.message[:120]}"), dialog.accept()))
    # Requests the site's own pages make that fail or are refused: some sites
    # (KaiRecharge) sign out as soon as one fails, so keep them for the debug file.
    network_problems = []

    def note_response(response):
        try:
            if response.status >= 400 and response.request.resource_type in ("xhr", "fetch", "document"):
                network_problems.append(f"{response.status} {response.request.method} {response.url[:160]}")
        except Exception:
            pass

    def note_failed(request):
        try:
            if request.resource_type in ("xhr", "fetch", "document"):
                network_problems.append(f"FAILED {request.method} {request.url[:160]} ({request.failure})")
        except Exception:
            pass

    page.on("response", note_response)
    page.on("requestfailed", note_failed)
    try:
        page.bring_to_front()
        if KIND in ("kai", "rex"):
            # KaiRecharge / Recharge Exchange check the browser location; a minimized
            # window may delay it, so the Chrome window stays on screen while it runs.
            # KaiRecharge sends the browser location with every request and signs
            # out when one fails; a minimized window may delay the location, so
            # its Chrome window stays on screen while it runs.
            print(f"Keeping the {LABEL} window on screen while it runs.")
        else:
            minimize_window(page)  # headed Chrome, kept minimized
        login(page, account)
        watch_popups(page)
        if isolated:
            save_portal_session(context, account)
        if OCPM_MODE:
            return ocpm_account(page, account, date_from, date_to)
        open_report_and_search(page, name, date_from, date_to)
        raw_file = name_raw_file(export_report(page, name), account, date_from, date_to)
        date_note = check_file_dates(name, raw_file, date_from, date_to)
        rows = len(read_export(raw_file)[1])
        print(f"{name}: {rows} rows downloaded.")
        extra_file = ""
        if KIND == "jri":
            card_file = name_raw_file(jri_card_export(page, name, date_from, date_to), account,
                                      date_from, date_to, label="Corporate Card")
            print(f"{name}: {len(read_export(card_file)[1])} Corporate Card rows downloaded.")
            extra_file = str(card_file)
        return {"account": name, "status": "SUCCESS", "rows": rows, "filename": raw_file.name,
                "file_path": str(raw_file), "id_name": account["username"], "api_name": account.get("api_name", ""), "error": "", "details": date_note,
                "extra_file": extra_file}
    except Exception as error:
        failed = {"status": "FAILED", "error": str(error)}
        # A failure the retry pass will try again gets no hub alert yet: if the retry
        # succeeds there is nothing to report. The retry alerts if it fails again.
        if retry_failed.IN_RETRY or not retry_failed.should_retry(failed):
            report_alert(f"{account.get('api_name') or name} · not downloaded", short_reason(error))
        else:
            print(f"{name}: no alert yet; this ID is tried once more after the others.")
        print(f"\nFAILED: {name}\nReason: {error}")
        if network_problems:
            print("Site requests that failed:", "; ".join(network_problems[-5:]))
        if not page.is_closed():
            save_debug(page, name, "automation_error",
                       str(error) + ("\nSite requests that failed:\n" + "\n".join(network_problems[-20:])
                                     if network_problems else ""))
        return {"account": name, "status": "FAILED", "rows": "", "filename": "",
                "file_path": "", "id_name": account["username"], "api_name": account.get("api_name", ""), "error": str(error), "details": ""}
    finally:
        try:
            if KIND == "rex" and not page.is_closed():
                unmark_running(page)  # keep the Recharge Exchange tab open: the next ID logs in there without an OTP
            else:
                page.close()
            if isolated:
                context.close()
        except Exception:
            pass


# ---------- OCPM: its own run and its own workbook ----------
# The hub's "Fetch OCPM" button runs the API scripts with RUPEEBIZ_API_MODE=ocpm:
# sign in, open the balance page for the dates, Search, read Opening / Purchase /
# Margin / Closing. No transactions are downloaded. Saved in
# Z:\1. Reports\<year>\<MM.Month>\API\Balance <date>.xlsx, one row per API.
OCPM_MODE = (os.environ.get("RUPEEBIZ_API_MODE") or "").strip().lower() == "ocpm"


def ocpm_account(page, account, date_from, date_to):
    name = account["name"]
    if KIND != "ledger" and KIND not in OCPM_OPENERS:
        return {"account": name, "id_name": account["username"], "api_name": account.get("api_name", ""),
                "rows": "", "filename": "", "file_path": "", "status": "NOT SET UP", "details": "",
                "error": f"OCPM is not set up for {LABEL} yet: send a screenshot of its balance page."}
    if KIND == "ledger":
        open_report_and_search(page, name, date_from, date_to)
        wait_summary_for_dates(page, name, date_to)
        pairs = read_balance_summary(page, name)
    else:
        pairs = read_ocpm_page(page, name, date_from, date_to)
    result = {"account": name, "id_name": account["username"], "api_name": account.get("api_name", ""),
              "rows": "", "filename": "", "file_path": "", "details": ""}
    if pairs == JRI_NOT_YET:
        result.update(status="NO DATA YET",
                      error="JRI shows today's Opening / Closing only after the day ends. Fetch today's Balance tomorrow.")
        return result
    if not pairs:
        result.update(status="FAILED", error="The opening / closing figures could not be read from the balance page.")
        report_alert(f"{account.get('api_name') or name} · OCPM not read", result["error"])
        return result
    row = ocpm_row(pairs)
    result.update(status="SUCCESS", error="", ocpm=row,
                  details=", ".join(f"{key} {row[key]}" for key in OCPM_COLUMNS if isinstance(row.get(key), (int, float))))
    return result


def ocpm_path(date_from, date_to):
    folder = Path(API_MASTER_FOLDER) if API_MASTER_FOLDER else api_folder(date_from)
    return folder / f"Balance {date_label(date_from, date_to)}.xlsx"


def _ocpm_old_path(date_from, date_to):
    """The name used before 15-12-2026; its rows are carried into the Balance file."""
    folder = Path(API_MASTER_FOLDER) if API_MASTER_FOLDER else api_folder(date_from)
    return folder / f"OCPM {date_label(date_from, date_to)}.xlsx"


def _ocpm_move_all_figures(book):
    """Files saved before 15-12-2026 kept "All figures" on the OCPM sheet: move it to its own sheet."""
    name = _find_sheet(book, BALANCE_SUMMARY_SHEET)
    if not name or _find_sheet(book, ALL_FIGURES_SHEET):
        return
    headers = [cell.value for cell in book[name][1]]
    if "All figures" not in headers:
        return
    for values in book[name].iter_rows(min_row=2, values_only=True):
        old = {h: v for h, v in zip(headers, values) if h}
        if old.get("API Name"):
            _put_summary_row(book, old, ALL_FIGURES_SHEET, ALL_FIGURES_KEYS, position=1)


def finish_ocpm(results, date_from, date_to):
    """Write this run's OCPM rows into Balance <date>.xlsx (one row per API, replaced
    when fetched again). Waits up to 3 minutes if the file is open in Excel."""
    rows = []
    for r in results:
        if r.get("status") == "SUCCESS" and r.get("ocpm"):
            row = {"API Name": r.get("api_name") or r["id_name"], "ID Name": r["id_name"],
                   "Date": date_label(date_from, date_to), **r["ocpm"],
                   "Read at": datetime.now().strftime("%d-%m-%Y %H:%M")}
            rows.append(row)
    if not rows:
        return None
    path = ocpm_path(date_from, date_to)
    path.parent.mkdir(parents=True, exist_ok=True)
    deadline = time.time() + EXCEL_WAIT_SECONDS
    warned = False
    while True:
        lock = _master_lock(path)
        try:
            old_path = _ocpm_old_path(date_from, date_to)
            if path.exists():
                book = load_workbook(path)
            elif old_path.exists():  # first Balance file for this date: keep the rows of the OCPM file
                book = load_workbook(old_path)
            else:
                book = Workbook()
                book.remove(book.active)
            old_sheet = _find_sheet(book, "OCPM")
            if old_sheet and not _find_sheet(book, BALANCE_SUMMARY_SHEET):
                book[old_sheet].title = BALANCE_SUMMARY_SHEET  # files saved before 15-12-2026
            _ocpm_move_all_figures(book)
            for row in rows:
                _put_summary_row(book, row)
                _put_summary_row(book, row, ALL_FIGURES_SHEET, ALL_FIGURES_KEYS, position=1)
            RAW_ROOT.mkdir(parents=True, exist_ok=True)
            temporary = RAW_ROOT / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S_%f}.tmp.xlsx"
            book.save(temporary)
            try:
                shutil.move(str(temporary), str(path))
            except PermissionError:
                temporary.unlink(missing_ok=True)
                if time.time() >= deadline:
                    message = f"{path.name} is open in Excel, so the OCPM figures were not saved. Close it and fetch again."
                    for r in results:
                        if r.get("status") == "SUCCESS":
                            r["status"], r["error"] = "NOT SAVED - EXCEL OPEN", message
                    print(message)
                    return None
                if not warned:
                    print(f"{path.name} is open in Excel. Close it and the figures will be saved "
                          f"(waiting up to {EXCEL_WAIT_SECONDS // 60} minutes)...")
                    warned = True
                time.sleep(3)
                continue
        finally:
            try:
                lock.unlink()
            except OSError:
                pass
        for r in results:
            if r.get("status") == "SUCCESS":
                r["filename"] = path.name
        print(f"OCPM figures saved for {len(rows)} API(s) in {path}")
        return path


def latest_raw_file(account_name):
    folder = account_folder(account_name)
    files = [p for p in folder.glob("*") if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def safe_name(text):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(text)).strip("_") or "ID"


def defer_master_save():
    """Bulk run from the hub: each API's sheet waits, and the hub writes the day's
    workbook ONCE after the last API (flush_api_master), instead of rewriting the
    whole (large) file after every API."""
    return os.getenv("RUPEEBIZ_DEFER_MASTER", "").strip() == "1"


def flush_api_master(date_from, date_to):
    """Write every waiting sheet into API <date>.xlsx in one save (end of a bulk run)."""
    master_path = api_master_path(date_from, date_to)
    waiting = _pending_items(master_path)
    if not waiting:
        print(f"No waiting sheets for {master_path.name}.")
        return master_path
    print(f"Saving {len(waiting)} waiting sheet(s) into {master_path} in one save...")
    master = add_to_api_master("", None, date_from, date_to)
    print(f"Saved: {master}")
    return master


def finish(results, date_from, date_to):
    """Put every downloaded ID into the day's workbook, Z:\\1. Reports\\<year>\\<MM.Month>\\API\\API <date>.xlsx,
    each on its own sheet named after the API name in Settings. All IDs of this
    run (and any sheets still waiting for Excel) are written in ONE save, so
    opening the workbook halfway through can no longer leave an ID out."""
    successes = [r for r in results if r["status"] == "SUCCESS"]
    if not successes:
        return None
    built_folder = RAW_ROOT / PORTAL_KEY / "built"
    master_path = api_master_path(date_from, date_to)
    summaries = []
    for r in successes:
        api_name = r.get("api_name") or r["id_name"]
        api = safe_file_name(api_name)
        output, rows, data_from, data_to = build_combined_workbook(
            [(Path(r["file_path"]), r["id_name"])], date_from, date_to, output_folder=built_folder,
            report=api, centralized=False)
        _keep_pending(master_path, api_name, output, None)
        if r.get("extra_file"):
            # JRI: Corporate Card withdrawals on their own sheet, next to the ID's sheet.
            card_output, card_rows, _, _ = build_combined_workbook(
                [(Path(r["extra_file"]), r["id_name"])], date_from, date_to, output_folder=built_folder,
                report=f"{api} Corporate Card", centralized=False)
            _keep_pending(master_path, f"{api_name} Corporate Card", card_output, api_name)
            print(f"{r['account']}: {card_rows} Corporate Card rows.")
        details = f"Data dates {data_from:%d %b %Y} to {data_to:%d %b %Y}" if data_from else "No dated rows returned"
        summaries.append((r, api_name, rows, details))

    def waiting(message):
        for r, _, _, _ in summaries:
            r["details"] = message
        save_provider_progress(results)

    if defer_master_save():
        for r, api_name, rows, details in summaries:
            r["filename"] = master_path.name
            r["details"] = details
            print(f"{r['account']}: {rows} rows ready for sheet '{sheet_title(api_name)}'; "
                  f"it goes into {master_path.name} with the other APIs at the end of the bulk run.")
        return master_path
    try:
        master = add_to_api_master("", None, date_from, date_to, on_wait=waiting)
    except WorkbookOpenInExcel:
        message = (f"{master_path.name} is open in Excel, so this download could not be added. "
                   f"Close {master_path.name}; the sheet is kept and goes in with the next API download for this date.")
        for r, _, _, _ in summaries:
            r["status"] = "NOT SAVED - EXCEL OPEN"
            r["error"] = message
            r["details"] = ""
        print(message)
        return None
    for r, api_name, rows, details in summaries:
        r["filename"] = master.name
        r["details"] = details
        print(f"{r['account']}: {rows} rows on sheet '{sheet_title(api_name)}'. {details}.")
    return master


def main():
    parser = argparse.ArgumentParser(description="Download API portal Transaction History Details.")
    parser.add_argument("--portal", choices=sorted(PORTALS), help="Which API portal to download.")
    parser.add_argument("--rebuild-latest", action="store_true",
                        help="Rebuild the workbook from the latest downloaded portal file without opening Chrome.")
    parser.add_argument("--flush-api-workbook", action="store_true",
                        help="Write the sheets a bulk run left waiting into API <date>.xlsx (one save).")
    args = parser.parse_args()
    if args.flush_api_workbook:
        flush_api_master(*requested_dates())
        return
    if args.portal:
        use_portal(args.portal)

    date_from, date_to = requested_dates()
    accounts = load_accounts()
    if not accounts:
        raise RuntimeError(
            f"No {LABEL} account is configured. Add it under Settings > Provider Credentials "
            f"(saved as {ENV_PREFIX}_NN_USERNAME / {ENV_PREFIX}_NN_PASSWORD in Playwright/DailyReport/.env)."
        )
    print("=" * 65)
    print(f"{LABEL.upper()} {'OCPM FETCH (opening / purchase / margin / closing)' if OCPM_MODE else 'TRANSACTION DOWNLOAD'}")
    print("=" * 65)
    print(f"Requested: {date_from:%d %b %Y} to {date_to:%d %b %Y}")
    print("Accounts:", len(accounts))
    print("Saving to:", ocpm_path(date_from, date_to) if OCPM_MODE else api_master_path(date_from, date_to))
    # Sheets that waited earlier because Excel had the workbook open go in now.
    if not OCPM_MODE and not defer_master_save() and _pending_items(api_master_path(date_from, date_to)):
        try:
            add_to_api_master("", None, date_from, date_to, wait=False)
        except WorkbookOpenInExcel:
            print(f"{api_master_path(date_from, date_to).name} is still open in Excel; "
                  "the waiting sheets will be added once it is closed.")

    results = []
    if args.rebuild_latest:
        for account in accounts:
            raw = latest_raw_file(account["name"])
            if raw is None:
                results.append({"account": account["name"], "status": "FAILED", "rows": "", "filename": "",
                                "file_path": "", "id_name": account["username"], "api_name": account.get("api_name", ""), "error": "No downloaded file found."})
                continue
            results.append({"account": account["name"], "status": "SUCCESS", "rows": len(read_export(raw)[1]),
                            "filename": raw.name, "file_path": str(raw), "id_name": account["username"], "api_name": account.get("api_name", ""), "error": ""})
        finish(results, date_from, date_to)
        save_provider_progress(results)
    else:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as playwright:
            try:
                browser = playwright.chromium.connect_over_cdp(CHROME_CDP)
            except Exception as error:
                raise RuntimeError("Could not connect to Chrome. Start Chrome with remote debugging on port 9222 (run.bat does this).") from error
            for index, account in enumerate(accounts, start=1):
                print(f"\nACCOUNT PROGRESS: {index}/{len(accounts)}")
                results.append(process_account(browser, account, date_from, date_to))
                save_provider_progress(results)
            # Timeouts / Playwright glitches: run those IDs once more before the workbook is built.
            retry_failed_once(accounts, results,
                              lambda account: process_account(browser, account, date_from, date_to),
                              ["SUCCESS", "NOT SET UP", "NO DATA YET"], save_provider_progress)
            if OCPM_MODE:
                finish_ocpm(results, date_from, date_to)
            else:
                finish(results, date_from, date_to)
            save_provider_progress(results)
            print("Chrome session remains open.")

    succeeded = sum(r["status"] == "SUCCESS" for r in results)
    print(f"\nFinished: {succeeded}/{len(results)} accounts.")
    if not succeeded:
        # Say why on the last line, so the hub shows the real reason (not "Unknown error").
        blocked = [r["error"] for r in results if r["status"] == "NOT SAVED - EXCEL OPEN"]
        if blocked:
            print(blocked[0], file=_sys.stderr)
        for reason in dict.fromkeys(r["error"] for r in results if r.get("error") and not blocked):
            print(f"Reason: {reason}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
