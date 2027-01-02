from datetime import date, time as datetime_time
from pathlib import Path
import hmac
import csv
import shutil
import subprocess
import threading
import time
from tempfile import mkdtemp
import os
import re
import sys
import uuid
import logging

BASE = Path(__file__).resolve().parent
sys.path.append(str(BASE / "hub_deps"))

from dotenv import dotenv_values, load_dotenv

load_dotenv(BASE / ".env")
sys.path.append(str(BASE / "Playwright" / "DailyReport"))
from report_paths import REPORTS_ROOT  # dynamic save folder: this PC's Desktop, or RUPEEBIZ_REPORTS_DIR
from provider_progress import key_error  # short, plain-English reason for a pop-up
from report_paths import centralized_name  # Centralized <Report> <dd-mm-yyyy>.xlsx
from provider_folders import files_root, month_folder, provider_date_path  # Z:\1. Reports\<year>\<MM.Month>\...

# Every bot started by the hub saves under the same folder.
os.environ["RUPEEBIZ_REPORTS_DIR"] = str(REPORTS_ROOT)

from fastapi import FastAPI, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel
from starlette.middleware.trustedhost import TrustedHostMiddleware
from starlette.background import BackgroundTask

from hdfc_dashboard import BANK_TODAY_MAX_BYTES, MAX_BYTES, generate_main_report
from provider_credentials import (
    _API_PORTAL_SLOTS,
    add_api_account,
    api_portal_slots,
    api_row_state,
    delete_provider_account,
    read_provider_credentials,
    rename_api_account,
    reveal_provider_password,
    set_api_account_archived,
    set_api_slot_active,
    save_provider_credentials,
)
from report_database import (
    daily_stock_folder,
    default_stock_folder,
    set_daily_stock_folder,
    create_report_run,
    fail_report_run,
    finish_report_run,
    save_input_files,
    save_main_report_rows,
    is_locked,
    save_daily_stock,
    save_main_only,
    save_report_output,
    working_files,
)
from cutoff_report import generate_cutoff_report
from previous_report import AUTO_PREFIX, find_previous
from report_formulas import save_report_cells
from urllib.parse import quote
from formula_rules import save_fixes as save_formula_fixes
from formula_rules_api import build_router as build_formula_rules_router
import download_log  # path + summary of every download in app.hub_downloads
import hub_runs  # local copy of finished runs (Today / Processing History without the database)
from stock_upload_formats import EXCEL_EXTENSIONS, stock_workbook_bytes
from purchase_tracker import UPLOAD_EXTENSIONS, daily_input_review, provider_inputs
from purchase_month import monthly_tracker
from report_infographic import infographic
import hub_scheduler

logger = logging.getLogger(__name__)

app = FastAPI(title="RupeeBiz Central Data Hub", docs_url=None, redoc_url=None)
import socket as _socket
import hub_auth  # sign-in, 2-step codes and the activity log (PostgreSQL)


def _hub_hosts():
    """Names other computers may use to open the hub: this PC's name and its network addresses.
    Add more with RUPEEBIZ_HUB_HOSTS=name1,name2 in .env."""
    hosts = {"127.0.0.1", "localhost"}
    try:
        name = _socket.gethostname()
        hosts.update({name, name.lower()})
        hosts.update(_socket.gethostbyname_ex(name)[2])
    except Exception:
        pass
    hosts.update(h.strip() for h in os.environ.get("RUPEEBIZ_HUB_HOSTS", "").split(",") if h.strip())
    return sorted(hosts)


app.add_middleware(TrustedHostMiddleware, allowed_hosts=_hub_hosts())
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12"
def _now_text():
    """This PC's local time, for the live summaries' Started / Ended."""
    from datetime import datetime as _datetime
    return _datetime.now().isoformat(timespec="seconds")


PROVIDER_PROGRESS_FIELDS = ("account", "status", "rows", "filename", "error", "details", "started_at", "finished_at")
BANK_LIMIT = 75 * 1024 * 1024
PURCHASE_REVIEW = "/api/reports/purchase-tracker/daily-review"
PURCHASE_MONTH = "/api/reports/purchase-tracker/monthly"
REPORT_INFOGRAPHIC = "/api/reports/infographic"
PROVIDER_STAT_PATH = "/api/providers/stat"
PURCHASE_UPDATE_PATH = "/api/providers/purchase-update"
PURCHASE_REPORT_EXPORT_PATH = "/api/providers/purchase-report-export"
INFOGRAPHIC_LIMIT = 256 * 1024 * 1024
DEFAULT_PLAYWRIGHT_HOME = (
    BASE / "Playwright"
    if (BASE / "Playwright" / "DailyReport").is_dir()
    else Path(r"C:\Playwright")
)
PLAYWRIGHT_HOME = Path(
    os.environ.get("RUPEEBIZ_PLAYWRIGHT_HOME", str(DEFAULT_PLAYWRIGHT_HOME))
)
PROVIDER_ENV_FILE = PLAYWRIGHT_HOME / "DailyReport" / ".env"
# Keep the admin passcode out of provider subprocess environments.
PROVIDER_CREDENTIALS_ACCESS_PASSWORD = os.environ.pop(
    "RUPEEBIZ_PROVIDER_CREDENTIALS_PASSWORD", ""
)
# The bots run with the same Python as the hub (the .runtime environment that
# run.bat builds on this laptop), so no PC-specific Python path is needed.
DEFAULT_PLAYWRIGHT_PYTHON = Path(sys.executable)
# Password for the APIs page (RUPEEBIZ_APIS_PASSWORD in .env). Kept out of the
# bots' environment, never written in the code.
APIS_PAGE_PASSWORD = os.environ.pop("RUPEEBIZ_APIS_PASSWORD", "")
# The APIs page opens without a password. Set RUPEEBIZ_APIS_LOCK=on in .env to
# ask for RUPEEBIZ_APIS_PASSWORD again.
APIS_PAGE_LOCKED = os.environ.pop("RUPEEBIZ_APIS_LOCK", "").strip().lower() in {"1", "on", "true", "yes"}
PLAYWRIGHT_PYTHON = Path(
    os.environ.get("RUPEEBIZ_PLAYWRIGHT_PYTHON", str(DEFAULT_PLAYWRIGHT_PYTHON))
)
PROVIDER_STAT_JOBS = {
    "mrobo": {
        "label": "MROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "MROBO" / "mrobo_all.py",
        "report": REPORTS_ROOT
        / "MRobotics_Reports"
        / "MRobotics_Statistics_Centralized.xlsx",
    },
    "realrobo": {
        "label": "RealROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "RealRobo" / "RR_all.py",
        "report": REPORTS_ROOT
        / "RealRobo_Reports"
        / "RealRobo_Statistics_Centralized.xlsx",
    },
}
PROVIDER_EXPORT_JOBS = {
    "mrobo": {
        "label": "MROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "MROBO" / "Export_mrobo.py",
        "folder": REPORTS_ROOT / "MRobotics_Reports",
        "prefix": "MRobotics_Export_Centralized_",
    },
    "realrobo": {
        "label": "RealROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "RealRobo" / "Export_realrobo.py",
        "folder": REPORTS_ROOT / "RealRobo_Reports",
        "prefix": "RealRobo_Export_Centralized_",
    },
}
PROVIDER_PURCHASE_REPORT_JOBS = {
    "mrobo": {
        "label": "MROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "MROBO" / "Download_Purchase_MROBO.py",
        "folder": REPORTS_ROOT / "MRobotics_Reports",
        "prefix": "MROBO_Purchase_Centralized_",
    },
    "realrobo": {
        "label": "RealROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "RealRobo" / "Download_Purchase_RealRobo.py",
        "folder": REPORTS_ROOT / "RealRobo_Reports",
        "prefix": "RealRobo_Purchase_Centralized_",
    },
}
PROVIDER_TRANSACTION_JOBS = {
    "kohinoor": {
        "label": "Kohinoor API",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_Kohinoor_Transactions.py",
        "folder": REPORTS_ROOT / "Kohinoor_Reports",
        "prefix": "Kohinoor_Transaction_History_",
    },
    "a2z": {
        "label": "A2Z Payments",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_A2Z_Transactions.py",
        "folder": REPORTS_ROOT / "A2Z_Reports",
        "prefix": "A2Z_Transaction_History_",
    },
    "instant": {
        "label": "InstantRecharge24",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_InstantRecharge24_Transactions.py",
        "folder": REPORTS_ROOT / "InstantRecharge24_Reports",
        "prefix": "InstantRecharge24_Recharge_Report_",
    },
    "rr": {
        "label": "RR Recharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_RRRecharge_Transactions.py",
        "folder": REPORTS_ROOT / "RRRecharge_Reports",
        "prefix": "RRRecharge_Recharge_Report_",
    },
    "nexora": {
        "label": "Nexora Digitel",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_Nexora_Transactions.py",
        "folder": REPORTS_ROOT / "Nexora_Reports",
        "prefix": "Nexora_Transaction_History_",
    },
    "rpee": {
        "label": "RechargePee",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_RechargePee_Transactions.py",
        "folder": REPORTS_ROOT / "RechargePee_Reports",
        "prefix": "RechargePee_Recharge_Report_",
    },
    "allbills": {
        "label": "AllBills",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_AllBills_Transactions.py",
        "folder": REPORTS_ROOT / "AllBills_Reports",
        "prefix": "AllBills_Orders_",
    },
    "newbansal": {
        "label": "New Bansal Recharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_NewBansal_Transactions.py",
        "folder": REPORTS_ROOT / "NewBansal_Reports",
        "prefix": "NewBansal_Recharge_Report_",
    },
    "digitalbiz": {
        "label": "DigitalBiz",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_DigitalBiz_Transactions.py",
        "folder": REPORTS_ROOT / "DigitalBiz_Reports",
        "prefix": "DigitalBiz_Transaction_History_",
    },
    "kai": {
        "label": "KaiRecharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_KaiRecharge_Transactions.py",
        "folder": REPORTS_ROOT / "KaiRecharge_Reports",
        "prefix": "KaiRecharge_Recharge_Report_",
    },
    "marvalpay": {
        "label": "Marvalpay",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_Marvalpay_Transactions.py",
        "folder": REPORTS_ROOT / "Marvalpay_Reports",
        "prefix": "Marvalpay_Recharge_Report_",
    },
    "mrecharge": {
        "label": "MRecharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_MRecharge_Transactions.py",
        "folder": REPORTS_ROOT / "MRecharge_Reports",
        "prefix": "MRecharge_Recharge_Report_",
    },
    "prorecharge": {
        "label": "ProRecharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_ProRecharge_Transactions.py",
        "folder": REPORTS_ROOT / "ProRecharge_Reports",
        "prefix": "ProRecharge_Recharge_Report_",
    },
    "o2pay": {
        "label": "O2Pay",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_O2Pay_Transactions.py",
        "folder": REPORTS_ROOT / "O2Pay_Reports",
        "prefix": "O2Pay_Transaction_Report_",
    },
    "rdp": {
        "label": "RDP Recharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_RDP_Transactions.py",
        "folder": REPORTS_ROOT / "RDP_Reports",
        "prefix": "RDP_Recharge_Report_",
    },
    "rex": {
        "label": "Recharge Exchange",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_RechargeExchange_Transactions.py",
        "folder": REPORTS_ROOT / "RechargeExchange_Reports",
        "prefix": "RechargeExchange_Purchase_Report_",
    },
    "rpay": {
        "label": "RechargePayAPI",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_RechargePayAPI_Transactions.py",
        "folder": REPORTS_ROOT / "RechargePayAPI_Reports",
        "prefix": "RechargePayAPI_Recharge_Report_",
    },
    "yepe": {
        "label": "YePe",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_YePe_Transactions.py",
        "folder": REPORTS_ROOT / "YePe_Reports",
        "prefix": "YePe_Recharge_Report_",
    },
    "allinone": {
        "label": "All In One Payment",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_AllInOne_Transactions.py",
        "folder": REPORTS_ROOT / "AllInOne_Reports",
        "prefix": "AllInOne_Recharge_Report_",
    },
    "ambika": {
        "label": "Ambika",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_Ambika_Transactions.py",
        "folder": REPORTS_ROOT / "Ambika_Reports",
        "prefix": "Ambika_Recharge_Report_",
    },
    "friends": {
        "label": "Friends Recharge",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_FriendsRecharge_Transactions.py",
        "folder": REPORTS_ROOT / "FriendsRecharge_Reports",
        "prefix": "FriendsRecharge_Transaction_History_",
        "timeout_minutes": 50,  # very slow Search and Export (up to 10 minutes each, plus one retry)
    },
    "brother": {
        "label": "Brother Group",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_BrotherGroup_Transactions.py",
        "folder": REPORTS_ROOT / "BrotherGroup_Reports",
        "prefix": "BrotherGroup_Recharge_Report_",
    },
    "goyalpay": {
        "label": "GoyalPay",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_GoyalPay_Transactions.py",
        "folder": REPORTS_ROOT / "GoyalPay_Reports",
        "prefix": "GoyalPay_Recharge_Report_",
    },
    "sanjogpay": {
        "label": "SanjogPay",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_SanjogPay_Transactions.py",
        "folder": REPORTS_ROOT / "SanjogPay_Reports",
        "prefix": "SanjogPay_Recharge_Report_",
    },
    "ytcpay": {
        "label": "YTCPay",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_YTCPay_Transactions.py",
        "folder": REPORTS_ROOT / "YTCPay_Reports",
        "prefix": "YTCPay_Transaction_History_",
    },
    "jri": {
        "label": "JRI",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "Download_JRI_Transactions.py",
        "folder": REPORTS_ROOT / "JRI_Reports",
        "prefix": "JRI_Transactions_",
    },
}
_provider_stat_lock = threading.Lock()
_provider_download_jobs_lock = threading.Lock()
_provider_download_jobs = {}
PURCHASE_UPDATE_JOBS = {
    "mrobo": {
        "label": "MROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "MROBO" / "MROBO_Update_Purchase.py",
        "summary": REPORTS_ROOT / "MROBO_Purchase_Update_Summary.csv",
    },
    "realrobo": {
        "label": "RealROBO",
        "script": PLAYWRIGHT_HOME / "DailyReport" / "RealRobo" / "RealRobo_Update_Purchase.py",
        "summary": REPORTS_ROOT / "RealRobo_Purchase_Update_Summary.csv",
    },
}
_purchase_update_lock = _provider_stat_lock
_purchase_update_jobs_lock = threading.Lock()

# Running bot scripts by job id, so a run can be stopped from the hub (Stop now / Pause).
_running_scripts = {}
_stopped_jobs = {}


def _kill_tree(proc):
    try:
        if os.name == "nt":  # the script and the Playwright driver it started
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True, check=False)
        else:
            proc.kill()
    except OSError:
        pass


def _run_script(job_id, args, timeout, live_log=None, **options):
    """Like subprocess.run(capture_output=True), but the process can be stopped by stop_script().
    live_log: the script's output goes into this file line by line while it runs,
    so the hub can show what the bot is doing now (see _current_step)."""
    if live_log is None:
        proc = subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, **options)
        _running_scripts[job_id] = proc
        try:
            out, err = proc.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_tree(proc)
            proc.communicate()
            raise
        finally:
            _running_scripts.pop(job_id, None)
        return subprocess.CompletedProcess(args, proc.returncode, out, err)
    for name in ("text", "encoding", "errors"):
        options.pop(name, None)  # the output goes to a file; it is read back as UTF-8 below
    env = dict(options.pop("env", None) or os.environ)
    env["PYTHONUNBUFFERED"] = "1"  # each print() reaches the file at once
    live_log = Path(live_log)
    live_log.parent.mkdir(parents=True, exist_ok=True)
    with live_log.open("wb") as sink:
        proc = subprocess.Popen(args, stdout=sink, stderr=subprocess.STDOUT, env=env, **options)
        _running_scripts[job_id] = proc
        try:
            proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            _kill_tree(proc)
            proc.wait()
            raise
        finally:
            _running_scripts.pop(job_id, None)
    out = live_log.read_bytes().decode("utf-8", errors="replace")
    return subprocess.CompletedProcess(args, proc.returncode, out, "")


_STEP_SKIP = re.compile(r"^(\s|-|=|\\n|Call log|ACCOUNT PROGRESS|Requested:|Accounts:|Saving to:|Date range:)")


def _log_tail(log_file, size_limit=6000):
    try:
        with open(log_file, "rb") as file:
            file.seek(0, os.SEEK_END)
            size = file.tell()
            file.seek(max(0, size - size_limit))
            return file.read().decode("utf-8", errors="replace")
    except OSError:
        return ""


# The ID a multi-ID bot is working on: "PROCESSING: Mr Sahil" (MROBO / RealROBO),
# "ACCOUNT 3/12: Mr Sahil" (Purchase) or "ACCOUNT PROGRESS: 3/12 - Mr Sahil".
_ACCOUNT_NAME = re.compile(r"^\s*(?:PROCESSING:\s*(?P<a>.+)|ACCOUNT\s+\d+\s*/\s*\d+\s*:\s*(?P<b>.+)"
                           r"|ACCOUNT PROGRESS:\s*\d+\s*/\s*\d+\s*-\s*(?P<c>.+))$")
_ACCOUNT_COUNT = re.compile(r"^\s*ACCOUNT(?: PROGRESS:)?\s+(\d+)\s*/\s*(\d+)")


def _current_account(log_file):
    """ "ID 3 of 12 · Mr Sahil" for the live status, or "" when the bot has not named one."""
    name = count = ""
    for line in reversed(_log_tail(log_file, 60000).splitlines()):
        if not name:
            found = _ACCOUNT_NAME.match(line)
            if found:
                name = (found.group("a") or found.group("b") or found.group("c") or "").strip()
        if not count:
            found = _ACCOUNT_COUNT.match(line)
            if found:
                count = f"ID {found.group(1)} of {found.group(2)}"
        if name and count:
            break
    return " · ".join(part for part in (count, name[:60]) if part)


def _current_step(log_file):
    """The last plain line the bot printed (e.g. "Date Range set ...; clicking Search."), for the live status."""
    tail = _log_tail(log_file)
    for line in reversed(tail.splitlines()):
        text = line.strip()
        if text and not _STEP_SKIP.match(line) and not set(text) <= set("=-"):
            return text[:160]
    return ""


def stop_script(job_id, who="someone"):
    proc = _running_scripts.get(job_id)
    if not proc:
        return False
    _stopped_jobs[job_id] = who
    _kill_tree(proc)
    return True
_purchase_update_jobs = {}
DEFAULT_FRONTEND = (
    BASE if (BASE / "index.html").is_file() else BASE / "RupeeBiz Hub Frontend"
)
FRONTEND = Path(os.environ.get("RUPEEBIZ_FRONTEND", DEFAULT_FRONTEND))


class ProviderCredentialAccountUpdate(BaseModel):
    account_id: str
    username: str = ""
    password: str = ""


class ProviderCredentialUpdateRequest(BaseModel):
    accounts: list[ProviderCredentialAccountUpdate]


class ProviderCredentialUnlockRequest(BaseModel):
    password: str


class ApiAccountRenameRequest(BaseModel):
    name: str


class ApiAccountAddRequest(BaseModel):
    group: str
    name: str
    username: str = ""
    password: str = ""


def _api_download_key(env_prefix: str) -> str:
    """'ALLBILLS' -> 'allbills', the key the APIs page buttons use."""
    return "rr" if env_prefix == "RRRECHARGE" else env_prefix.lower()


@app.middleware("http")
async def local_upload_guard(request: Request, call_next):
    if request.method == "POST":
        if (
            request.headers.get("origin")
            != f"{request.url.scheme}://{request.headers.get('host')}"
        ):
            return JSONResponse(
                {"detail": "Open the Hub from the local server before uploading."},
                status_code=403,
            )
        if (
            request.url.path.startswith(PROVIDER_STAT_PATH + "/")
            or request.url.path.startswith(PURCHASE_UPDATE_PATH + "/")
            or request.url.path.startswith(PURCHASE_REPORT_EXPORT_PATH + "/")
        ):
            return await call_next(request)
        size = request.headers.get("content-length", "")
        is_review = request.url.path in {PURCHASE_REVIEW, PURCHASE_MONTH}
        limit = 2 * MAX_BYTES + 4 * BANK_LIMIT if is_review else 3 * MAX_BYTES
        if request.url.path == REPORT_INFOGRAPHIC:
            limit = INFOGRAPHIC_LIMIT
        if request.url.path == "/api/reports/daily-stock":
            limit = 2 * MAX_BYTES + 2 * BANK_TODAY_MAX_BYTES
        if not size.isdigit() or int(size) > limit + 64 * 1024:
            detail = (
                "Choose provider files up to 25 MB and bank files up to 75 MB each."
                if is_review
                else "Choose files no larger than 25 MB each."
            )
            if request.url.path == REPORT_INFOGRAPHIC:
                detail = "This workbook exceeds the 256 MB infographic preview limit."
            if request.url.path == "/api/reports/daily-stock":
                detail = "Choose provider files up to 25 MB and bank and previous-day workbooks up to 75 MB each."
            return JSONResponse({"detail": detail}, status_code=413)
    return await call_next(request)


def require_provider_credentials_access(password: str | None) -> None:
    if not PROVIDER_CREDENTIALS_ACCESS_PASSWORD:
        raise HTTPException(
            503, "Provider credentials access password is not configured."
        )
    if not password or not hmac.compare_digest(
        password.encode("utf-8"),
        PROVIDER_CREDENTIALS_ACCESS_PASSWORD.encode("utf-8"),
    ):
        raise HTTPException(401, "The provider credentials password is incorrect.")


def require_apis_access(password: str | None) -> None:
    if not APIS_PAGE_LOCKED:
        return
    if not APIS_PAGE_PASSWORD:
        raise HTTPException(503, "The APIs page password is not set. Add RUPEEBIZ_APIS_PASSWORD to .env.")
    if not password or not hmac.compare_digest(password.encode("utf-8"), APIS_PAGE_PASSWORD.encode("utf-8")):
        raise HTTPException(401, "The APIs password is incorrect.")


_SINGLE_ID_PREFIX = {"mrobo": "MROBOTICS", "realrobo": "ACCOUNT"}


@app.get("/api/providers/{provider}/ids")
def list_provider_ids(provider: str):
    """MROBO / RealROBO IDs for the single-ID download: slot and ID name only, never passwords."""
    prefix = _SINGLE_ID_PREFIX.get(provider)
    if prefix is None:
        raise HTTPException(404, "Unknown provider.")
    try:
        values = dotenv_values(PROVIDER_ENV_FILE) if PROVIDER_ENV_FILE.is_file() else {}
    except OSError:
        values = {}
    ids = []
    for number in range(1, 31):
        slot = f"{number:02d}"
        username = str(values.get(f"{prefix}_{slot}_USERNAME") or "").strip()
        if username and str(values.get(f"{prefix}_{slot}_PASSWORD") or "").strip():
            ids.append({"account": slot, "name": username})
    return JSONResponse({"ids": ids}, headers={"Cache-Control": "no-store"})


@app.post("/api/providers/apis/unlock")
def unlock_apis_page(payload: ProviderCredentialUnlockRequest):
    require_apis_access(payload.password)
    return JSONResponse({"unlocked": True}, headers={"Cache-Control": "no-store"})


@app.get("/api/providers/apis/added-ids")
def list_added_api_ids(
    password: str | None = Header(default=None, alias="X-Apis-Password"),
):
    """IDs added in Settings, so the APIs page can give each one its own button.
    Names and ID numbers only, never logins."""
    require_apis_access(password)
    try:
        values = dotenv_values(PROVIDER_ENV_FILE) if PROVIDER_ENV_FILE.is_file() else {}
    except OSError:
        values = {}
    slots = api_portal_slots(values)
    added, hidden, inactive, renamed = [], [], [], []
    for row, (name, slot) in sorted(slots.items()):
        prefix, number = slot.rsplit("_", 1)
        provider = _api_download_key(prefix)
        if provider not in PROVIDER_TRANSACTION_JOBS:
            continue
        state = api_row_state(values, row)
        if state == "inactive":
            inactive.append({"provider": provider, "account": number})
        elif state != "active":
            # Archived or deleted: no button on the APIs page.
            if row in _API_PORTAL_SLOTS:
                hidden.append({"provider": provider, "account": number})
            continue
        if row not in _API_PORTAL_SLOTS:
            added.append({"name": name, "provider": provider, "account": number})
        elif name != _API_PORTAL_SLOTS[row][0]:
            renamed.append({"name": name, "provider": provider, "account": number})
    return JSONResponse({"added": added, "hidden": hidden, "inactive": inactive, "renamed": renamed},
                        headers={"Cache-Control": "no-store"})


@app.post("/api/providers/apis/ids/{provider}/{account}/{action}")
def set_api_id_active(
    provider: str,
    account: str,
    action: str,
    password: str | None = Header(default=None, alias="X-Apis-Password"),
):
    """APIs page switch: only Active IDs are downloaded."""
    require_apis_access(password)
    if action not in ("activate", "deactivate") or not re.fullmatch(r"\d{2}", account):
        raise HTTPException(404, "Unknown action.")
    prefix = next((key.rsplit("_", 1)[0] for _, key in api_portal_slots().values()
                   if _api_download_key(key.rsplit("_", 1)[0]) == provider), "")
    if not prefix:
        raise HTTPException(404, "Unknown API.")
    try:
        name = set_api_slot_active(PROVIDER_ENV_FILE, f"{prefix}_{account}", action == "activate")
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not change an API ID's Active setting.")
        raise HTTPException(500, "Could not update the provider .env file.") from None
    detail = f"{name} is Active." if action == "activate" else f"{name} is Inactive and will not be downloaded."
    return JSONResponse({"detail": detail}, headers={"Cache-Control": "no-store"})


@app.post("/api/settings/provider-credentials/apis/accounts")
def add_api_id(
    payload: ApiAccountAddRequest,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    require_provider_credentials_access(password)
    try:
        added = add_api_account(
            PROVIDER_ENV_FILE, payload.group, payload.name, payload.username, payload.password
        )
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not add an API ID.")
        raise HTTPException(500, "Could not save the new ID to the provider .env file.") from None
    return JSONResponse(
        {"detail": f"{added['name']} added. It downloads with the next run.", "account_id": added["account_id"]},
        headers={"Cache-Control": "no-store"},
    )


@app.put("/api/settings/provider-credentials/apis/accounts/{account_id}")
def rename_api_id(
    account_id: str,
    payload: ApiAccountRenameRequest,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    """Edit button in Settings: rename one APIs ID."""
    require_provider_credentials_access(password)
    try:
        renamed = rename_api_account(PROVIDER_ENV_FILE, account_id, payload.name)
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not rename an API ID.")
        raise HTTPException(500, "Could not update the provider .env file.") from None
    detail = (f"{renamed['old_name']} renamed to {renamed['name']}."
              if renamed["old_name"] != renamed["name"] else "Name unchanged.")
    return JSONResponse({"detail": detail, "name": renamed["name"]},
                        headers={"Cache-Control": "no-store"})


@app.post("/api/settings/provider-credentials/apis/accounts/{account_id}/{action}")
def archive_or_restore_api_id(
    account_id: str,
    action: str,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    require_provider_credentials_access(password)
    if action not in ("archive", "restore"):
        raise HTTPException(404, "Unknown action.")
    try:
        name = set_api_account_archived(PROVIDER_ENV_FILE, account_id, action == "archive")
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not archive or restore an API ID.")
        raise HTTPException(500, "Could not update the provider .env file.") from None
    detail = (f"{name} moved to the Archive. It is not downloaded until you restore it."
              if action == "archive" else f"{name} restored. It downloads with the next run.")
    return JSONResponse({"detail": detail}, headers={"Cache-Control": "no-store"})


@app.get("/api/settings/provider-credentials/{provider}/{account_id}/password")
def show_provider_password(
    provider: str,
    account_id: str,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    """The eye button: one saved password, only after the page password."""
    require_provider_credentials_access(password)
    try:
        saved = reveal_provider_password(PROVIDER_ENV_FILE, provider, account_id)
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    return JSONResponse({"password": saved}, headers={"Cache-Control": "no-store"})


@app.post("/api/settings/provider-credentials/unlock")
def unlock_provider_credentials(payload: ProviderCredentialUnlockRequest):
    require_provider_credentials_access(payload.password)
    return JSONResponse({"unlocked": True}, headers={"Cache-Control": "no-store"})


@app.get("/api/settings/provider-credentials")
def get_provider_credentials(
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    require_provider_credentials_access(password)
    try:
        credentials = read_provider_credentials(PROVIDER_ENV_FILE)
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    return JSONResponse(credentials, headers={"Cache-Control": "no-store"})


@app.post("/api/settings/provider-credentials/{provider}")
def update_provider_credentials(
    provider: str,
    payload: ProviderCredentialUpdateRequest,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    require_provider_credentials_access(password)
    try:
        save_provider_credentials(
            PROVIDER_ENV_FILE,
            provider,
            [account.model_dump() for account in payload.accounts],
        )
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not save provider credentials.")
        raise HTTPException(
            500, "Could not save credentials to the provider .env file."
        ) from None

    return JSONResponse(
        {"detail": "Credentials saved. Changes apply to the next provider run."},
        headers={"Cache-Control": "no-store"},
    )


@app.delete("/api/settings/provider-credentials/{provider}/{account_id}")
def remove_provider_account(
    provider: str,
    account_id: str,
    password: str | None = Header(
        default=None, alias="X-Provider-Credentials-Password"
    ),
):
    require_provider_credentials_access(password)
    try:
        delete_provider_account(PROVIDER_ENV_FILE, provider, account_id)
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    except FileNotFoundError:
        raise HTTPException(
            503, "Provider credentials are unavailable. Check the provider .env file."
        ) from None
    except OSError:
        logger.exception("Could not delete provider account credentials.")
        raise HTTPException(
            500, "Could not delete credentials from the provider .env file."
        ) from None

    return JSONResponse(
        {"detail": "Account deleted. Changes apply to the next provider run."},
        headers={"Cache-Control": "no-store"},
    )


def _shown_folder(folder: Path) -> str:
    """Desktop\\... for this user's folders, the full path for any other folder."""
    return str(folder.relative_to(Path.home()) if folder.is_relative_to(Path.home()) else folder)


def _only_this_pc(request: Request):
    if (request.client.host if request.client else "") not in ("127.0.0.1", "::1", "localhost"):
        raise HTTPException(403, "Use this on the PC that runs the hub.")


@app.get("/api/reports/daily-stock/folder")
def daily_stock_folder_now():
    return {"folder": str(daily_stock_folder()), "file": next((p.name for p in working_files()), "")}


@app.post("/api/reports/daily-stock/folder")
def daily_stock_folder_change(request: Request, folder: str = Form(""), password: str = Form("")):
    _only_this_pc(request)
    require_provider_credentials_access(password)  # the admin password, as on Formula Rules
    try:
        set_daily_stock_folder(folder)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    return daily_stock_folder_now()


@app.post("/api/reports/daily-stock/folder/open")
def daily_stock_folder_open(request: Request):
    _only_this_pc(request)
    folder = daily_stock_folder()
    if folder == default_stock_folder():
        folder.mkdir(parents=True, exist_ok=True)
    if not folder.is_dir():
        raise HTTPException(400, f"The folder {folder} was not found.")
    os.startfile(str(folder))  # noqa: S606 - a folder, never a file
    return {"opened": True}


@app.get("/api/reports/daily-stock/previous")
def daily_stock_previous(business_date: date, cutoff_time: datetime_time):
    """Which saved report is used when no previous report is uploaded."""
    found = find_previous(business_date, cutoff_time)
    close = next((p.name for p in working_files() if is_locked(p)), "")
    if not found:
        return {"found": False, "close": close}
    return {"found": True, "close": close, "name": found["name"], "source": found["source"], "open": found["open"],
            "when": found["when"].isoformat()}


@app.post("/api/reports/daily-stock")
def daily_stock(
    business_date: date = Form(...),
    cutoff_time: datetime_time = Form(...),
    mrobo: UploadFile = File(...),
    realrobo: UploadFile = File(...),
    payments: UploadFile = File(...),
    previous_report: UploadFile | None = File(None),
):
    # 10 AM is the morning report; any later time of the day can be a cutoff.
    cutoff_time = cutoff_time.replace(second=0, microsecond=0, tzinfo=None)
    if cutoff_time < datetime_time(10, 0):
        raise HTTPException(400, "Choose a report cutoff after 10:00 AM.")
    uploads = {}
    filenames = {}
    run_id = None
    for key, file in (
        ("mrobo", mrobo),
        ("realrobo", realrobo),
        ("payments", payments),
        ("previous_report", previous_report),
    ):
        if file is None:
            continue
        if Path(file.filename or "").suffix.lower() not in EXCEL_EXTENSIONS:
            raise HTTPException(
                400,
                "Choose an Excel workbook or template: .xls, .xlsx, .xlsm, .xlsb, .xlt, .xltx, or .xltm.",
            )
        limit = (
            BANK_TODAY_MAX_BYTES
            if key in {"payments", "previous_report"}
            else MAX_BYTES
        )
        content = file.file.read(limit + 1)
        if not content or len(content) > limit:
            raise HTTPException(
                400,
                f"The {key} workbook must be nonempty and at most {limit // (1024 * 1024)} MB.",
            )
        uploads[key] = content
        filenames[key] = Path(file.filename or f"{key}.xlsx").name
    stock_folder = daily_stock_folder()
    if stock_folder != default_stock_folder() and not stock_folder.is_dir():
        raise HTTPException(400, f"The Daily Stock folder {stock_folder} was not found. Check the folder in step 3.")
    close = next((p.name for p in working_files() if is_locked(p)), "")
    if close:  # it is about to be replaced: unsaved changes in it would be lost
        raise HTTPException(400, f"{close} is open in Excel. Save and close it, then click Generate Report again.")
    previous_used = ""
    if "previous_report" not in uploads and cutoff_time != datetime_time(10, 0):
        # Nobody uploaded one: build on the last saved report of the same day.
        found = find_previous(business_date, cutoff_time)
        if not found:
            raise HTTPException(
                400, f"No earlier report of {business_date.strftime('%d-%m-%Y')} is saved on this PC. "
                     "Save the team's 10 AM file in the DAILY STOCK REPORT folder first.")
        try:
            uploads["previous_report"] = found["path"].read_bytes()
        except OSError:
            raise HTTPException(
                400, f"{found['name']} could not be read. Save and close it in Excel, then try again.") from None
        filenames["previous_report"] = AUTO_PREFIX + found["name"]
        previous_used = found["name"]
    try:
        run_id = create_report_run(business_date, cutoff_time)
        run_dir = save_input_files(run_id, uploads, filenames)
        if cutoff_time != datetime_time(10, 0) and "previous_report" in uploads:
            # 12 PM to 6 PM: refresh the previous cutoff's full workbook with
            # the new provider and bank data, keeping every formula and typed
            # value, and return the complete .xlsm.
            workbook, stats = generate_cutoff_report(business_date, uploads, cutoff_time)
            # "4 PM", or "2-30 PM" for a custom time (file names cannot hold a colon).
            label = cutoff_time.strftime("%I-%M %p" if cutoff_time.minute else "%I %p").lstrip("0")
            saved_to = save_daily_stock(run_id, label, workbook, business_date)
            # Second file with only the Main Report tab, for sharing. The Daily stock report is the
            # one the team edits and the next report starts from.
            main_only, main_note, main_saved = stats.get("main_only"), stats.get("main_only_reason") or "", None
            if main_only:
                try:
                    main_saved = save_main_only(run_id, label, main_only, business_date)
                except Exception as exc:  # the full report is saved already
                    main_note = f"it could not be saved ({type(exc).__name__})"
            issue_count = save_main_report_rows(run_id, workbook)
            save_report_cells(run_id, workbook)
            formula_fixes = save_formula_fixes(run_id, stats.get("formula_fixes", []))
            finish_report_run(run_id, issue_count)
            return Response(
                workbook,
                media_type=XLSM,
                headers={
                    "X-Report-Scope": "full",
                    "X-Report-Filename": saved_to.name,
                    "X-Report-Run-Id": str(run_id),
                    "X-Report-Cutoff": cutoff_time.strftime("%H:%M"),
                    "X-Report-Issues": str(issue_count),
                    "X-Report-Rows": f"{stats['mrobo_rows']},{stats['realrobo_rows']},{stats['bank_rows']}",
                    "X-Formula-Rules": str(stats.get("formula_rules", 0)),
                    "X-Formula-Fixes": str(formula_fixes),
                    "X-Previous-Used": quote(previous_used),
                    "X-Main-Only": quote(main_saved.name if main_saved else ""),
                    "X-Main-Only-Saved-To": quote(_shown_folder(main_saved.parent) if main_saved else ""),
                    "X-Main-Only-Size": str(len(main_only) if main_saved else 0),
                    "X-Main-Only-Note": quote(main_note),
                    "X-Size-Note": quote(stats.get("size_reason") or ""),  # why the report stayed full size
                    "X-Report-Saved-To": quote(_shown_folder(saved_to.parent)),
                    "Cache-Control": "no-store",
                },
            )
        # Keep the uploaded report intact: it provides the template and the
        # carry-forward data for the selected cutoff. Normalize only the new
        # provider and bank input workbooks.
        uploads = {
            key: (
                content
                if key == "previous_report"
                else stock_workbook_bytes(content, key)
            )
            for key, content in uploads.items()
        }
        workbook, headers = generate_main_report(
            business_date, uploads, raw_bank_only=True, cutoff_time=cutoff_time
        )
        scope = headers.get("X-Report-Scope", "full")
        output_name = (
            f"Main Report {business_date.isoformat()} {cutoff_time.strftime('%H%M')}"
        )
        if scope != "full":
            output_name += f" - {scope}"
        output_name += ".xlsx"
        save_report_output(run_id, output_name, workbook, run_dir, business_date)
        issue_count = save_main_report_rows(run_id, workbook)
        finish_report_run(run_id, issue_count)
    except ValueError as exc:
        fail_report_run(run_id, str(exc))
        raise HTTPException(400, str(exc)) from None
    except Exception as exc:
        logger.exception("Daily Stock Report run %s failed", run_id)
        fail_report_run(run_id, f"{type(exc).__name__}: {exc}")
        run_note = (
            f" Report run {run_id} was marked failed." if run_id is not None else ""
        )
        raise HTTPException(
            500,
            "Could not generate or save the Main Report. "
            f"{type(exc).__name__}: {str(exc).splitlines()[0][:300] if str(exc) else 'no details'}."
            + run_note,
        ) from None
    return Response(
        workbook,
        media_type=XLSX,
        headers={
            **headers,
            "X-Report-Run-Id": str(run_id),
            "X-Report-Cutoff": cutoff_time.strftime("%H:%M"),
            "X-Report-Issues": str(issue_count),
            "Cache-Control": "no-store",
        },
    )


@app.post("/api/reports/purchase-tracker/provider-inputs")
def purchase_provider_inputs(
    mrobo: UploadFile = File(...), realrobo: UploadFile = File(...)
):
    uploads = []
    for file, label in ((mrobo, "MROBO"), (realrobo, "RealROBO")):
        if Path(file.filename or "").suffix.lower() not in UPLOAD_EXTENSIONS:
            raise HTTPException(400, f"Choose a {label} Excel workbook or CSV export.")
        content = file.file.read(MAX_BYTES + 1)
        if not content or len(content) > MAX_BYTES:
            raise HTTPException(
                400, f"The {label} file must be nonempty and no larger than 25 MB."
            )
        uploads.append(content)
    try:
        workbook = provider_inputs(*uploads)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    except Exception:
        raise HTTPException(
            400, "Could not read both Statistics reports as Excel or CSV."
        ) from None
    return Response(workbook, media_type=XLSX, headers={"Cache-Control": "no-store"})


@app.post(PROVIDER_STAT_PATH + "/{provider}")
def fetch_provider_statistics(provider: str, business_date: date = Form(...)):
    job = PROVIDER_STAT_JOBS.get(provider)
    if job is None:
        raise HTTPException(404, "Unknown provider.")
    if not _provider_stat_lock.acquire(blocking=False):
        raise HTTPException(
            409, "Another provider fetch is already running. Wait for it to finish."
        )
    try:
        if not PLAYWRIGHT_PYTHON.is_file():
            raise HTTPException(
                503, f"Playwright Python was not found at {PLAYWRIGHT_PYTHON}."
            )
        if not job["script"].is_file():
            raise HTTPException(
                503,
                f"The {job['label']} Playwright script was not found at {job['script']}.",
            )
        started_ns = time.time_ns()
        script_env = os.environ.copy()
        script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
        script_env["PYTHONUTF8"] = "1"
        script_env["RUPEEBIZ_REPORT_DATE"] = business_date.isoformat()
        try:
            result = subprocess.run(
                [str(PLAYWRIGHT_PYTHON), str(job["script"])],
                cwd=str(job["script"].parent),
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=script_env,
                timeout=30 * 60,
                check=False,
            )
        except subprocess.TimeoutExpired:
            raise HTTPException(
                504, f"{job['label']} fetch exceeded 30 minutes and was stopped."
            ) from None
        if result.returncode != 0:
            detail = (
                result.stderr
                or result.stdout
                or "The Playwright script exited with an error."
            ).strip()[-1200:]
            raise HTTPException(502, f"{job['label']} fetch failed. {detail}")
        standard_report = job["report"].parent / centralized_name(job["label"] + " Statistics", business_date)
        report_candidates = [standard_report]
        report_candidates.extend(
            standard_report.parent.glob(
                f"{standard_report.stem}_*{standard_report.suffix}"
            )
        )
        new_reports = [
            path
            for path in report_candidates
            if path.is_file() and path.stat().st_mtime_ns > started_ns
        ]
        if not new_reports:
            raise HTTPException(
                502,
                f"{job['label']} did not create a new consolidated Statistics workbook. Check its account results and browser connection.",
            )
        report = max(new_reports, key=lambda path: path.stat().st_mtime_ns)
        return FileResponse(
            report,
            filename=report.name,
            media_type=XLSX,
            headers={"Cache-Control": "no-store"},
        )
    finally:
        _provider_stat_lock.release()


@app.post("/api/providers/export/{provider}")
def export_provider_data(provider: str, business_date: date = Form(...)):
    job = PROVIDER_EXPORT_JOBS.get(provider)
    if job is None:
        raise HTTPException(404, "Unknown provider.")
    if not _provider_stat_lock.locked():
        ensure_bot_chrome()
    if not _provider_stat_lock.acquire(blocking=False):
        raise HTTPException(
            409, "Another provider fetch is already running. Wait for it to finish."
        )
    try:
        if not PLAYWRIGHT_PYTHON.is_file():
            raise HTTPException(
                503, f"Playwright Python was not found at {PLAYWRIGHT_PYTHON}."
            )
        if not job["script"].is_file():
            raise HTTPException(
                503,
                f"The {job['label']} export script was not found at {job['script']}.",
            )
        started_ns = time.time_ns()
        script_env = os.environ.copy()
        script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
        script_env["PYTHONUTF8"] = "1"
        script_env["RUPEEBIZ_REPORT_DATE"] = business_date.isoformat()
        try:
            result = subprocess.run(
                [str(PLAYWRIGHT_PYTHON), str(job["script"])],
                cwd=str(job["script"].parent),
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=script_env,
                timeout=45 * 60,
                check=False,
            )
        except subprocess.TimeoutExpired:
            raise HTTPException(
                504, f"{job['label']} export exceeded 45 minutes and was stopped."
            ) from None
        if result.returncode != 0:
            detail = (
                result.stderr
                or result.stdout
                or "The export script exited with an error."
            ).strip()[-1600:]
            raise HTTPException(502, f"{job['label']} export failed. {detail}")
        report_candidates = list(
            job["folder"].glob(Path(centralized_name(job["label"] + " Export", business_date)).stem + "*.xlsx")
        )
        new_reports = [
            path
            for path in report_candidates
            if path.is_file() and path.stat().st_mtime_ns > started_ns
        ]
        if not new_reports:
            detail = (result.stdout or "").strip()[-1200:]
            suffix = f" Script output: {detail}" if detail else ""
            raise HTTPException(
                502,
                f"{job['label']} did not create a new centralized export workbook for {business_date}.{suffix}",
            )
        report = max(new_reports, key=lambda path: path.stat().st_mtime_ns)
        return FileResponse(
            report,
            filename=report.name,
            media_type=XLSX,
            headers={"Cache-Control": "no-store"},
        )
    finally:
        _provider_stat_lock.release()


@app.post(PURCHASE_REPORT_EXPORT_PATH + "/{provider}")
def export_purchase_report(provider: str, date_from: date = Form(...), date_to: date = Form(...)):
    if date_from > date_to:
        raise HTTPException(400, "From date must be on or before To date.")
    if provider == "realrobo":
        label = "RealRobo"
        script_name = "RealRobo/Download_Purchase_RealRobo.py"
        output_folder = REPORTS_ROOT / "RealRobo_Reports"
    elif provider == "mrobo":
        label = "MROBO"
        script_name = "MROBO/Download_Purchase_MROBO.py"
        output_folder = REPORTS_ROOT / "MRobotics_Reports"
    else:
        raise HTTPException(404, "Unknown provider.")

    script = PLAYWRIGHT_HOME / "DailyReport" / script_name
    if not PLAYWRIGHT_PYTHON.is_file():
        raise HTTPException(503, f"Playwright Python was not found at {PLAYWRIGHT_PYTHON}.")
    if not script.is_file():
        raise HTTPException(503, f"{label} Purchase downloader was not found at {script}.")
    if not _provider_stat_lock.acquire(blocking=False):
        raise HTTPException(409, "Another provider automation is already running. Wait for it to finish.")
    try:
        started_ns = time.time_ns()
        script_env = os.environ.copy()
        script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
        script_env["PYTHONUTF8"] = "1"
        script_env["RUPEEBIZ_REPORT_DATE_FROM"] = date_from.isoformat()
        script_env["RUPEEBIZ_REPORT_DATE_TO"] = date_to.isoformat()
        try:
            result = subprocess.run(
                [str(PLAYWRIGHT_PYTHON), str(script)],
                cwd=str(script.parent),
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=script_env,
                timeout=60 * 60,
                check=False,
            )
        except subprocess.TimeoutExpired:
            raise HTTPException(504, f"{label} Purchase export exceeded 60 minutes and was stopped.") from None
        if result.returncode != 0:
            detail = (result.stderr or result.stdout or "The downloader exited with an error.").strip()[-1800:]
            raise HTTPException(502, f"{label} Purchase export failed. {detail}")
        provider_name = "RealROBO" if provider == "realrobo" else "MROBO"
        output_name = Path(centralized_name(provider_name + " Purchase", date_from, date_to)).stem
        candidates = [p for p in output_folder.glob(output_name + "*.xlsx") if p.is_file() and p.stat().st_mtime_ns > started_ns]
        if not candidates:
            detail = (result.stdout or "").strip()[-1200:]
            suffix = f" Script output: {detail}" if detail else ""
            raise HTTPException(502, f"{label} did not create the centralized Purchase Report for this date range.{suffix}")
        report = max(candidates, key=lambda p: p.stat().st_mtime_ns)
        return FileResponse(report, filename=report.name, media_type=XLSX, headers={"Cache-Control": "no-store"})
    finally:
        _provider_stat_lock.release()


def _provider_download_config(provider: str, operation: str):
    configs = {
        "stat": PROVIDER_STAT_JOBS,
        "export": PROVIDER_EXPORT_JOBS,
        "purchase": PROVIDER_PURCHASE_REPORT_JOBS,
        "transactions": PROVIDER_TRANSACTION_JOBS,
        "ocpm": PROVIDER_TRANSACTION_JOBS,  # same API scripts, only the balance page (Balance <date>.xlsx)
    }
    if operation not in configs:
        raise HTTPException(404, "Unknown provider download operation.")
    job = configs[operation].get(provider)
    if job is None:
        raise HTTPException(404, "Unknown provider.")
    return job


def _file_stamp(path):
    try:
        stat = path.stat()
        return (stat.st_mtime_ns, stat.st_size)
    except OSError:
        return None


def _provider_report_snapshot(job, operation, business_date=None, date_from=None, date_to=None):
    """Time and size of every possible report file before a run starts."""
    try:
        candidates = _provider_report_candidates(job, operation, business_date, date_from, date_to)
    except Exception:
        return None  # unknown: fall back to the clock test only
    return {path: _file_stamp(path) for path in candidates if path.is_file()}


def _find_provider_download_report(job, operation, started_ns, business_date=None, date_from=None, date_to=None,
                                   before=None):
    """The report this run wrote: a file newer than the start, or (when `before` is
    given) one that changed since the start. The second test does not depend on
    clocks, so a network drive (Z:) whose clock is behind this PC still counts."""
    candidates = _provider_report_candidates(job, operation, business_date, date_from, date_to)
    new_reports = [
        path
        for path in candidates
        if path.is_file() and (path.stat().st_mtime_ns > started_ns
                               or (before is not None and _file_stamp(path) != before.get(path)))
    ]
    return max(new_reports, key=lambda path: path.stat().st_mtime_ns) if new_reports else None


def _provider_report_candidates(job, operation, business_date=None, date_from=None, date_to=None):
    # MROBO / RealROBO centralized files live on Z:, in the folder of the report's date:
    # Z:\1. Reports\<year>\<MM.Month>\<mrobo|REALROBO>\<d-m-yyyy>
    provider = "mrobo" if job.get("label") == "MROBO" else "realrobo"
    if operation == "stat":
        standard_report = (provider_date_path(provider, business_date or date.today())
                           / centralized_name(job["label"] + " Statistics", business_date))
        candidates = [standard_report]
        candidates.extend(
            standard_report.parent.glob(
                f"*{standard_report.stem}*{standard_report.suffix}"  # also "<ID name> ..." single-ID files
            )
        )
    elif operation == "export":
        folder = provider_date_path(provider, business_date or date.today())
        candidates = list(
            folder.glob("*" + Path(centralized_name(job["label"] + " Export", business_date)).stem + "*.xlsx")
        ) if folder.is_dir() else []
    elif operation == "ocpm":
        # Opening / Purchase / Margin / Closing of every API: its own workbook,
        # Z:\1. Reports\<year>\<MM.Month>\API\Balance <date>.xlsx
        api_folder = month_folder(date_from or business_date or date.today()) / "API"
        candidates = list(api_folder.glob("Balance *.xlsx")) if api_folder.is_dir() else []
    elif operation == "transactions":
        # Every API goes into the day's workbook on Z:, one sheet per API ID:
        # Z:\1. Reports\<year>\<MM.Month>\API\API <date>.xlsx (month of the From date).
        api_folder = month_folder(date_from or business_date or date.today()) / "API"
        candidates = [path for path in api_folder.glob("API *.xlsx")
                      if not path.name.startswith(".")] if api_folder.is_dir() else []
    else:
        output_name = Path(centralized_name(job["label"] + " Purchase", date_from, date_to)).stem
        folder = provider_date_path(provider, date_from or business_date or date.today())
        candidates = list(folder.glob("*" + output_name + "*.xlsx")) if folder.is_dir() else []
    return candidates


def _alert_file(progress_file):
    return progress_file.with_suffix(".alerts")


def _read_alerts(progress_file):
    """Alerts a run reported so far, each shown as its own pop-up in the hub."""
    try:
        lines = _alert_file(progress_file).read_text(encoding="utf-8").splitlines()
    except OSError:
        return []
    alerts = []
    for line in lines:
        level, _, rest = line.partition("\t")
        title, _, message = rest.partition("\t")
        if title or message:
            alerts.append({"level": level or "error", "title": title, "message": message})
    return alerts


def _short_failure(label, operation, result, progress_file):
    """One short line for a failed run: the key reason only, not the console output."""
    errors = [alert for alert in _read_alerts(progress_file) if alert["level"] == "error"]
    if errors:
        first = errors[0]
        more = f" (+{len(errors) - 1} more)" if len(errors) > 1 else ""
        return f"{first['title']}: {first['message']}{more}"
    output = (result.stdout or "") + "\n" + (result.stderr or "")
    reasons = re.findall(r"^Reason: (.+)$", output, re.M)
    if reasons:
        more = f" (+{len(reasons) - 1} more)" if len(reasons) > 1 else ""
        return f"{label}: {key_error(reasons[0])}{more}"
    return f"{label}: {key_error(output)}"


def _run_provider_download_job(job_id, job, operation, business_date, date_from, date_to, progress_file, account="",
                               single_mode="", defer=False):
    timeout = {"stat": 30 * 60, "export": 45 * 60, "purchase": 60 * 60, "transactions": 20 * 60, "ocpm": 30 * 60}[operation]
    if job.get("timeout_minutes"):
        timeout = max(timeout, int(job["timeout_minutes"]) * 60)  # slow portals get longer
    started_ns = time.time_ns()
    before = _provider_report_snapshot(job, operation, business_date=business_date,
                                       date_from=date_from, date_to=date_to)
    script_env = os.environ.copy()
    script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
    script_env["PYTHONUTF8"] = "1"
    script_env["RUPEEBIZ_PROGRESS_FILE"] = str(progress_file)
    script_env["RUPEEBIZ_ALERT_FILE"] = str(_alert_file(progress_file))
    for name in ("RUPEEBIZ_API_ACCOUNT", "RUPEEBIZ_ONLY_ACCOUNT", "RUPEEBIZ_SINGLE_MODE"):
        script_env.pop(name, None)
    script_env.pop("RUPEEBIZ_DEFER_MASTER", None)
    if defer:
        script_env["RUPEEBIZ_DEFER_MASTER"] = "1"  # sheet waits; /api/providers/downloads/flush writes the file
    if operation == "ocpm":
        script_env["RUPEEBIZ_API_MODE"] = "ocpm"  # only read the balance page, no transaction download
    if account and operation in ("transactions", "ocpm"):
        script_env["RUPEEBIZ_API_ACCOUNT"] = account  # download only this ID
    elif account:
        # MROBO / RealROBO single ID: add to the centralized workbook or keep it separate.
        script_env["RUPEEBIZ_ONLY_ACCOUNT"] = account
        script_env["RUPEEBIZ_SINGLE_MODE"] = single_mode or "merge"
    if operation in ("purchase", "transactions", "ocpm"):
        script_env["RUPEEBIZ_REPORT_DATE_FROM"] = date_from.isoformat()
        script_env["RUPEEBIZ_REPORT_DATE_TO"] = date_to.isoformat()
    else:
        script_env["RUPEEBIZ_REPORT_DATE"] = business_date.isoformat()

    try:
        result = _run_script(
            job_id,
            [str(PLAYWRIGHT_PYTHON), str(job["script"])],
            timeout,
            live_log=progress_file.with_suffix(".log"),  # written as the bot goes: the live step line
            cwd=str(job["script"].parent),
            stdin=subprocess.DEVNULL,
            env=script_env,
        )
        if job_id in _stopped_jobs:
            who = _stopped_jobs.pop(job_id)
            if who.startswith("skip:"):  # Skip button on the APIs bulk summary
                with _provider_download_jobs_lock:
                    _provider_download_jobs[job_id].update(
                        {"status": "skipped", "detail": f"Skipped by {who[5:]}.", "finished_at": _now_text()})
                return
            if who.startswith("stop:"):  # Stop button on the live summary
                from datetime import datetime as _datetime
                at = _datetime.now().strftime("%I:%M %p").lstrip("0").lower()
                done = _progress_successes(progress_file)
                with _provider_download_jobs_lock:
                    _provider_download_jobs[job_id].update(
                        {"status": "stopped", "finished_at": _now_text(),
                         "detail": f"Stopped by {who[5:]} at {at}. {done} ID(s) already done stay saved."})
                return
            raise RuntimeError(f"Stopped by {who}.")
        if result.returncode != 0:
            raise RuntimeError(_short_failure(job["label"], operation, result, progress_file))
        if defer:
            ready = _progress_successes(progress_file)
            if not ready:
                raise RuntimeError(f"{job['label']}: no ID was downloaded, so there is nothing to save. "
                                   "Check its account results.")
            with _provider_download_jobs_lock:
                _provider_download_jobs[job_id].update(
                    {"status": "completed", "report": None, "deferred": True,
                     "detail": f"{ready} ID(s) downloaded; saved into the day's workbook at the end of the bulk run.",
                     "finished_at": _now_text()})
            return

        report = _find_provider_download_report(
            job,
            operation,
            started_ns,
            business_date=business_date,
            date_from=date_from,
            date_to=date_to,
            before=before,
        )
        if report is None:
            done = _progress_successes(progress_file)
            raise RuntimeError(
                f"{job['label']} finished ({done} ID(s) downloaded), but no new or changed {operation} file "
                "was found in its report folder. Open the folder to check; if the file is not there, run it again."
                if done else
                f"{job['label']} finished without downloading any ID. Check the account results above, then run it again."
            )
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {"status": "completed", "report": report, "detail": "", "finished_at": _now_text()}
            )
    except subprocess.TimeoutExpired:
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {
                    "status": "failed",
                    "finished_at": _now_text(),
                    "detail": (
                        f"{job['label']} {operation} exceeded "
                        f"{timeout // 60} minutes and was stopped."
                    ),
                }
            )
    except Exception as exc:
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {"status": "failed", "detail": str(exc), "finished_at": _now_text()}
            )
    finally:
        _provider_stat_lock.release()
        with _provider_download_jobs_lock:
            finished = dict(_provider_download_jobs.get(job_id) or {})
        if finished:
            download_log.record(job_id, finished, provider=finished.get("provider", ""), operation=operation,
                                account=account, date_from=date_from, date_to=date_to,
                                business_date=business_date)


# ---------- Bot Chrome (remote debugging on port 9222): checked before every bot run ----------
BOT_CHROME_URL = "http://127.0.0.1:9222/json/version"


def bot_chrome_ready(timeout=2):
    import urllib.request
    try:
        with urllib.request.urlopen(BOT_CHROME_URL, timeout=timeout) as response:
            return response.status == 200
    except Exception:
        return False


def _open_bot_chrome():
    """Start the bot Chrome exactly as run.bat does (minimized, its own profile)."""
    if os.name != "nt":
        return
    profile = Path(os.environ.get("LOCALAPPDATA", "")) / "RupeeBiz" / "PlaywrightChrome"
    subprocess.Popen(["cmd", "/c", "start", "", "/min", "chrome.exe", "--start-minimized",
                      "--disable-features=HttpsUpgrades,HttpsFirstBalancedModeAutoEnable",
                      "--disable-background-timer-throttling", "--disable-backgrounding-occluded-windows",
                      "--disable-renderer-backgrounding", "--remote-debugging-port=9222",
                      f"--user-data-dir={profile}"], stdin=subprocess.DEVNULL,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def ensure_bot_chrome():
    """A closed bot Chrome makes every ID fail one after another: open it first.
    Returns a note for the page when it had to be opened again."""
    if bot_chrome_ready():
        return ""
    try:
        _open_bot_chrome()
    except OSError:
        logger.exception("Could not start the bot Chrome.")
    for _ in range(20):
        time.sleep(1)
        if bot_chrome_ready():
            return ("The bot Chrome was closed, so it was opened again (minimized). "
                    "Keep it open while downloads run.")
    raise HTTPException(409, "The bot Chrome is not open and could not be started. Close the Hub, "
                             "start run.bat again, and keep the minimized Chrome open.")


@app.get("/api/chrome")
def bot_chrome_status():
    return JSONResponse({"ready": bot_chrome_ready()}, headers={"Cache-Control": "no-store"})


@app.post("/api/chrome/open")
def bot_chrome_open():
    note = ensure_bot_chrome()
    return {"ready": True, "detail": note or "The bot Chrome is already open."}


@app.post("/api/providers/downloads/{provider}/{operation}")
def start_provider_download(
    provider: str,
    operation: str,
    business_date: date | None = Form(None),
    date_from: date | None = Form(None),
    date_to: date | None = Form(None),
    account: str | None = Form(None),
    single_mode: str | None = Form(None),
    apis_password: str | None = Header(default=None, alias="X-APIs-Password"),
    request: Request = None,
    defer_save: str | None = Form(None),
):
    job = _provider_download_config(provider, operation)
    # APIs bulk run: the day's workbook is written once at the end (flush), not after every API.
    defer = isinstance(defer_save, str) and defer_save.strip() == "1" and operation == "transactions"
    session = (getattr(request.state, "hub_session", None) or {}) if request is not None else {}
    started_by = (session.get("display_name") or session.get("username") or "Hub") if request is not None \
        else "Scheduler"
    if operation in ("transactions", "ocpm"):
        require_apis_access(apis_password)  # APIs page is password protected
    # One ID of a multi-ID API (its slot number, e.g. "02"); empty = every ID.
    account = (account or "").strip()
    if account and (not re.fullmatch(r"\d{2}", account)
                    or (operation not in ("transactions", "ocpm") and provider not in _SINGLE_ID_PREFIX)):
        raise HTTPException(400, "Invalid account slot.")
    single_mode = (single_mode or "merge").strip().lower()
    if single_mode not in ("merge", "separate"):
        raise HTTPException(400, "Choose merge or separate.")
    if not PLAYWRIGHT_PYTHON.is_file():
        raise HTTPException(
            503, f"Playwright Python was not found at {PLAYWRIGHT_PYTHON}."
        )
    if not job["script"].is_file():
        raise HTTPException(
            503, f"The {job['label']} {operation} script was not found at {job['script']}."
        )

    if operation in ("purchase", "transactions", "ocpm"):
        if date_from is None or date_to is None:
            raise HTTPException(422, "Choose both From and To dates.")
        if date_from > date_to:
            raise HTTPException(400, "From date must be on or before To date.")
    elif business_date is None:
        raise HTTPException(422, "Choose a Business date.")

    chrome_note = "" if _provider_stat_lock.locked() else ensure_bot_chrome()
    if not _provider_stat_lock.acquire(blocking=False):
        raise HTTPException(
            409, "Another provider automation is already running. Wait for it to finish."
        )

    job_id = uuid.uuid4().hex
    progress_file = BASE / ".runtime" / "provider-progress" / f"{job_id}.csv"
    try:
        progress_file.parent.mkdir(parents=True, exist_ok=True)
        with progress_file.open("w", newline="", encoding="utf-8-sig") as file:
            csv.writer(file).writerow(PROVIDER_PROGRESS_FIELDS)
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id] = {
                "provider": provider,
                "operation": operation,
                "label": job["label"],
                "status": "running",
                "progress_file": progress_file,
                "report": None,
                "detail": "",
                "started_at": _now_text(),
                "started_by": started_by,
                "finished_at": None,
            }
        if not account:  # "about N min left" on the live summary
            expected, expected_ids = _expected_run(provider, operation)
            with _provider_download_jobs_lock:
                _provider_download_jobs[job_id].update({"expected": expected, "expected_ids": expected_ids})
        worker = threading.Thread(
            target=_run_provider_download_job,
            args=(
                job_id,
                job,
                operation,
                business_date,
                date_from,
                date_to,
                progress_file,
                account,
                single_mode if account else "",
                defer,
            ),
            daemon=True,
        )
        worker.start()
    except Exception as exc:
        with _provider_download_jobs_lock:
            _provider_download_jobs.pop(job_id, None)
        _provider_stat_lock.release()
        raise HTTPException(
            500, f"Could not start the {job['label']} {operation} job: {exc}"
        ) from exc

    return {"job_id": job_id, "status": "running", "label": job["label"], "chrome_note": chrome_note}


def _progress_successes(progress_file):
    try:
        with Path(progress_file).open("r", newline="", encoding="utf-8-sig") as file:
            return sum(1 for row in csv.DictReader(file) if (row.get("status") or "").strip().upper() == "SUCCESS")
    except (OSError, csv.Error):
        return 0


@app.post("/api/providers/downloads/flush")
def flush_api_workbook(
    date_from: date = Form(...),
    date_to: date | None = Form(None),
    apis_password: str | None = Header(default=None, alias="X-APIs-Password"),
):
    """End of an APIs bulk run: write every waiting sheet into API <date>.xlsx in ONE save."""
    require_apis_access(apis_password)
    date_to = date_to or date_from
    script = PLAYWRIGHT_HOME / "DailyReport" / "APIs" / "api_transactions.py"
    if not _provider_stat_lock.acquire(timeout=120):
        raise HTTPException(409, "Another provider automation is still running. Try again when it finishes.")
    try:
        env = os.environ.copy()
        env.update({"PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1",
                    "RUPEEBIZ_REPORT_DATE_FROM": date_from.isoformat(), "RUPEEBIZ_REPORT_DATE_TO": date_to.isoformat()})
        env.pop("RUPEEBIZ_DEFER_MASTER", None)
        result = subprocess.run([str(PLAYWRIGHT_PYTHON), str(script), "--flush-api-workbook"],
                                cwd=str(script.parent), stdin=subprocess.DEVNULL, capture_output=True, text=True,
                                encoding="utf-8", errors="replace", env=env, timeout=15 * 60)
    except subprocess.TimeoutExpired:
        raise HTTPException(504, "Saving the day's workbook took more than 15 minutes and was stopped.") from None
    finally:
        _provider_stat_lock.release()
    output = (result.stdout or "") + "\n" + (result.stderr or "")
    if result.returncode != 0:
        lines = [line for line in output.strip().splitlines() if line.strip()]
        excel = [line for line in lines if "is open in Excel" in line]
        reason = excel[0] if excel else (lines[-1] if lines else "The day's workbook could not be saved.")
        raise HTTPException(500, key_error(reason))
    saved = re.findall(r"^Saved: (.+)$", output, re.M)
    path = Path(saved[-1].strip()) if saved else None
    if path is not None:  # one line on the Today page for the whole bulk save
        threading.Thread(target=download_log.record, daemon=True, args=(
            "flush-" + uuid.uuid4().hex[:8],
            {"status": "completed", "report": path, "label": "API workbook (bulk save)", "started_at": _now_text()}),
            kwargs={"provider": "apis", "operation": "workbook", "date_from": date_from, "date_to": date_to}).start()
    return {"saved": True, "file": path.name if path else "", "path": str(path) if path else "",
            "detail": output.strip().splitlines()[-1] if output.strip() else ""}


# ---------- Open a saved report on this PC (Open file / Open folder buttons) ----------

def _allowed_report_roots():
    roots = []
    for root in (REPORTS_ROOT, files_root()):
        try:
            roots.append(Path(root).resolve())
        except OSError:
            pass
    return roots


def _report_path_allowed(path: Path) -> bool:
    """Only files inside the report folders (Desktop reports or Z:\\1. Reports) may be opened."""
    try:
        target = path.resolve()
    except OSError:
        return False
    return any(target == root or root in target.parents for root in _allowed_report_roots())


@app.post("/api/files/open")
def open_report_file(request: Request, path: str = Form(...), what: str = Form("file")):
    """Open a saved report in Excel, or its folder in File Explorer, on the PC that runs the hub."""
    client = request.client.host if request.client else ""
    if client not in ("127.0.0.1", "::1", "localhost"):
        raise HTTPException(403, "Files open on the PC that runs the hub. Open the hub on that PC to use this button.")
    target = Path(path.strip().strip('"'))
    if not target.is_absolute() or not _report_path_allowed(target):
        raise HTTPException(403, "Only files in the report folders can be opened from here.")
    if what == "folder":
        folder = target if target.is_dir() else target.parent
        if not folder.is_dir():
            raise HTTPException(404, f"The folder {folder} was not found. Check that the Z: drive is connected.")
    elif not target.is_file():
        raise HTTPException(404, f"{target.name} was not found. It may have been moved or renamed.")
    if sys.platform != "win32":
        raise HTTPException(501, "Opening files works only on the Windows PC that runs the hub.")
    try:
        if what == "folder" and target.is_file():
            subprocess.Popen(["explorer", "/select,", str(target)])  # folder with the file selected
        else:
            os.startfile(str(target if what != "folder" else folder))  # noqa: S606 - local report file only
    except OSError as exc:
        raise HTTPException(500, f"Could not open it: {exc}") from exc
    return {"opened": True}


# ---------- "OTP needed" check before a run ----------
# These portals can ask for a login OTP on a new device. After one sign-in the bot keeps
# the portal's cookies (api_transactions.SESSION_STORE), so later runs usually need none.
OTP_PORTALS = {"rpee": "Rechargepee", "yepe": "YePe", "goyalpay": "GoyalPay", "sanjogpay": "SanjogPay"}
PORTAL_SESSION_STORE = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "RupeeBiz" / "portal-sessions"
REMEMBERED_SIGN_IN_DAYS = 25  # an older saved sign-in may have expired on the portal


@app.get("/api/providers/otp-check")
def otp_check(providers: str = ""):
    """For each OTP portal asked about: does this PC have a recent saved sign-in?"""
    result = {}
    cutoff = time.time() - REMEMBERED_SIGN_IN_DAYS * 86400
    for key in {p.strip().lower() for p in providers.split(",") if p.strip()}:
        if key not in OTP_PORTALS:
            continue
        try:
            files = [f for f in PORTAL_SESSION_STORE.glob(f"{key}_*.json") if f.stat().st_mtime >= cutoff]
        except OSError:
            files = []
        result[key] = {"label": OTP_PORTALS[key], "remembered": bool(files)}
    return {"portals": result}


# ---------- Today page: what ran today, what failed, which files were saved ----------

@app.get("/api/today")
def today_overview():
    from datetime import datetime
    from report_database import connect_db
    midnight = datetime.now().astimezone().replace(hour=0, minute=0, second=0, microsecond=0)
    rows = []
    warning = ""
    try:
        download_log.ensure_schema()
        with connect_db() as conn:
            cursor = conn.execute(
                "SELECT job_id, provider, label, operation, account, date_from, date_to, started_by, started_at, "
                "finished_at, status, detail, file_path, file_name, row_count FROM app.hub_downloads "
                "WHERE finished_at >= %s ORDER BY finished_at DESC LIMIT 500", (midnight,))
            names = [column.name for column in cursor.description]
            for record in cursor.fetchall():
                row = dict(zip(names, record))
                for key in ("date_from", "date_to", "started_at", "finished_at"):
                    row[key] = row[key].isoformat() if row[key] else None
                row["file_exists"] = bool(row["file_path"]) and Path(row["file_path"]).is_file()
                rows.append(row)
    except Exception as exc:  # the local copy below still lists today's runs
        logger.warning("Today's runs could not be read from the database: %s", exc)
        warning = f"The database could not be reached ({key_error(exc)}); showing this PC's own run list."
    rows = hub_runs.merge(rows, midnight, limit=500)
    with _provider_download_jobs_lock:
        running = [{"label": job.get("label", ""), "operation": job.get("operation", ""),
                    "started_at": job.get("started_at"), "started_by": job.get("started_by")}
                   for job in _provider_download_jobs.values() if job.get("status") == "running"]
    return {"date": midnight.date().isoformat(), "runs": rows, "running": running, "warning": warning}


@app.get("/api/history")
def processing_history(days: int = 30):
    """Processing History page: every download and fetch of the last `days` days,
    from app.hub_downloads, so the list is still there after run.bat restarts."""
    from datetime import datetime, timedelta
    from report_database import connect_db
    days = max(1, min(days, 365))
    since = datetime.now().astimezone() - timedelta(days=days)
    rows = []
    warning = ""
    try:
        download_log.ensure_schema()
        with connect_db() as conn:
            cursor = conn.execute(
                "SELECT job_id, label, provider, operation, account, date_from, date_to, started_by, started_at, "
                "finished_at, status, detail, file_path, file_name, row_count FROM app.hub_downloads "
                "WHERE finished_at >= %s ORDER BY finished_at DESC LIMIT 1000", (since,))
            names = [column.name for column in cursor.description]
            for record in cursor.fetchall():
                row = dict(zip(names, record))
                for key in ("date_from", "date_to", "started_at", "finished_at"):
                    row[key] = row[key].isoformat() if row[key] else None
                rows.append(row)
    except Exception as exc:  # the local copy below still lists the runs
        logger.warning("Processing history could not be read from the database: %s", exc)
        warning = f"The database could not be reached ({key_error(exc)}); showing this PC's own run list."
    rows = hub_runs.merge(rows, since)
    for row in rows:  # each run's IDs (from its live progress file), for the expandable rows
        row["file_exists"] = bool(row.get("file_path")) and Path(row["file_path"]).is_file()
        row["accounts"] = hub_runs.accounts(row.get("job_id"))
    return JSONResponse({"days": days, "runs": rows, "warning": warning}, headers={"Cache-Control": "no-store"})


@app.get("/api/providers/downloads/jobs/{job_id}")
def provider_download_status(job_id: str):
    with _provider_download_jobs_lock:
        job = _provider_download_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Provider download job was not found.")
        job_status = dict(job)

    try:
        with job_status["progress_file"].open(
            "r", newline="", encoding="utf-8-sig"
        ) as file:
            reader = csv.DictReader(file)
            accounts = [
                {
                    field: row.get(field, "")
                    for field in ("account", "status", "rows", "filename", "error", "details", "started_at", "finished_at")
                }
                for row in reader
            ]
    except OSError as exc:
        raise HTTPException(500, f"Could not read live account results: {exc}") from exc
    except csv.Error as exc:
        raise HTTPException(500, f"Live account results are invalid: {exc}") from exc

    return {
        "job_id": job_id,
        "label": job_status["label"],
        "operation": job_status["operation"],
        "status": job_status["status"],
        "detail": job_status["detail"],
        "accounts": accounts,
        "completed_accounts": len(accounts),
        "started_at": job_status.get("started_at"),
        "finished_at": job_status.get("finished_at"),
        "expected": job_status.get("expected", 0),  # seconds this download usually takes ("about N min left")
        "expected_ids": job_status.get("expected_ids", 0),
        "alerts": _read_alerts(job_status["progress_file"]),
        "step": _current_step(job_status["progress_file"].with_suffix(".log"))
        if job_status["status"] == "running" else "",
        "step_account": _current_account(job_status["progress_file"].with_suffix(".log"))
        if job_status["status"] == "running" else "",
        # Full path of the saved report, for the Open file / Open folder buttons.
        "report_file": str(job_status["report"])
        if job_status["status"] == "completed" and job_status.get("report") else "",
    }


@app.post("/api/providers/downloads/jobs/{job_id}/stop")
def provider_download_stop(job_id: str, request: Request):
    """Stop button: end this run now. IDs that already finished keep their files."""
    with _provider_download_jobs_lock:
        job = _provider_download_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Provider download job was not found.")
        if job.get("status") != "running":
            return {"job_id": job_id, "stopped": False, "status": job.get("status")}
    session = getattr(request.state, "hub_session", None) or {}
    who = session.get("display_name") or session.get("username") or "you"
    return {"job_id": job_id, "stopped": stop_script(job_id, "stop:" + who), "status": "running"}


def _expected_run(provider, operation):
    """How long this download usually takes and for how many IDs: the last 5 full runs that finished."""
    from datetime import datetime, timedelta
    rows = []
    try:
        from report_database import connect_db
        with connect_db() as conn:
            cursor = conn.execute(
                "SELECT job_id, started_at, finished_at, status, account FROM app.hub_downloads "
                "WHERE provider = %s AND operation = %s AND status = 'completed' AND account IS NULL "
                "ORDER BY finished_at DESC LIMIT 5", (provider, operation))
            rows = [{"job_id": r[0], "started_at": r[1].isoformat() if r[1] else None,
                     "finished_at": r[2].isoformat() if r[2] else None, "status": r[3], "account": r[4],
                     "provider": provider, "operation": operation} for r in cursor.fetchall()]
    except Exception:
        pass
    since = datetime.now().astimezone() - timedelta(days=60)
    runs = [r for r in hub_runs.merge(rows, since)
            if r.get("provider") == provider and r.get("operation") == operation
            and r.get("status") == "completed" and not r.get("account") and r.get("started_at")][:5]
    seconds, ids = [], 0
    for run in runs:
        try:
            start = datetime.fromisoformat(run["started_at"])
            end = datetime.fromisoformat(run["finished_at"])
            if start.tzinfo is None:
                start = start.astimezone()
            if end.tzinfo is None:
                end = end.astimezone()
            seconds.append((end - start).total_seconds())
        except (TypeError, ValueError, KeyError):
            continue
        try:
            with (hub_runs.PROGRESS_DIR / f"{run['job_id']}.csv").open(encoding="utf-8-sig") as file:
                ids = max(ids, sum(1 for _ in csv.DictReader(file)))
        except (OSError, csv.Error, TypeError):
            pass
    seconds = [value for value in seconds if value > 0]
    return (int(sorted(seconds)[len(seconds) // 2]) if seconds else 0), ids


@app.post("/api/providers/downloads/jobs/{job_id}/skip")
def provider_download_skip(job_id: str, request: Request):
    """Stop this one API's run (Skip on the APIs bulk summary); the bulk run goes on with the next API."""
    with _provider_download_jobs_lock:
        job = _provider_download_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Provider download job was not found.")
        if job.get("status") != "running":
            return {"job_id": job_id, "skipped": False, "status": job.get("status")}
    session = getattr(request.state, "hub_session", None) or {}
    who = session.get("display_name") or session.get("username") or "someone"
    return {"job_id": job_id, "skipped": stop_script(job_id, "skip:" + who), "status": "running"}


@app.get("/api/providers/downloads/jobs/{job_id}/file")
def provider_download_file(job_id: str):
    with _provider_download_jobs_lock:
        job = _provider_download_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Provider download job was not found.")
        job_status = dict(job)
    if job_status["status"] == "completed" and job_status.get("deferred"):
        return JSONResponse({"deferred": True, "detail": job_status.get("detail", "")})
    if job_status["status"] != "completed" or not job_status["report"]:
        raise HTTPException(409, "The provider workbook is not ready to download.")
    report = job_status["report"]
    if not report.is_file():
        raise HTTPException(404, "The completed provider workbook is no longer available.")
    return FileResponse(
        report,
        filename=report.name,
        media_type=XLSX,
        headers={"Cache-Control": "no-store"},
    )


def _run_purchase_update_job(job_id: str, job: dict, progress_file: Path):
    script_env = os.environ.copy()
    script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
    script_env["PYTHONUTF8"] = "1"
    script_env["RUPEEBIZ_PROGRESS_FILE"] = str(progress_file)
    try:
        result = _run_script(
            job_id,
            [str(PLAYWRIGHT_PYTHON), str(job["script"])],
            45 * 60,
            live_log=progress_file.with_suffix(".log"),  # the live step line while it runs
            cwd=str(job["script"].parent),
            stdin=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=script_env,
        )
        if job_id in _stopped_jobs:
            who = _stopped_jobs.pop(job_id)
            if who.startswith("stop:"):  # Stop button on the live summary
                from datetime import datetime as _datetime
                at = _datetime.now().strftime("%I:%M %p").lstrip("0").lower()
                done = _progress_successes(progress_file)
                with _purchase_update_jobs_lock:
                    _purchase_update_jobs[job_id].update(
                        {"status": "stopped", "finished_at": _now_text(),
                         "detail": f"Stopped by {who[5:]} at {at}. {done} ID(s) already done stay updated."})
                return
            raise RuntimeError(f"Stopped by {who}.")
        output = (result.stdout or "") + ("\n" + result.stderr if result.stderr else "")
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id].update(
                {
                    "status": "completed" if result.returncode == 0 else "failed",
                    "finished_at": _now_text(),
                    "returncode": result.returncode,
                    "output": output[-6000:],
                    "detail": (
                        ""
                        if result.returncode == 0
                        else (
                            output.strip()[-1800:]
                            or "The updater exited with an error."
                        )
                    ),
                }
            )
    except subprocess.TimeoutExpired:
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id].update(
                {
                    "status": "failed",
                    "finished_at": _now_text(),
                    "detail": f"{job['label']} purchase update exceeded 45 minutes and was stopped.",
                }
            )
    except Exception as exc:
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id].update(
                {
                    "status": "failed",
                    "finished_at": _now_text(),
                    "detail": (str(exc) if str(exc).startswith("Stopped by")
                               else f"Could not run {job['label']} purchase updater: {exc}"),
                }
            )
    finally:
        _purchase_update_lock.release()
        with _purchase_update_jobs_lock:
            finished = dict(_purchase_update_jobs.get(job_id) or {})
        if finished:  # Today and Processing History list Purchase Updates too
            finished["report"] = None
            finished.pop("output", None)
            download_log.record(job_id, finished, provider=finished.get("provider", ""), operation="update",
                                business_date=date.today())


@app.post(PURCHASE_UPDATE_PATH + "/jobs/{job_id}/stop")
def purchase_update_stop(job_id: str, request: Request):
    """Stop button: end this Purchase Update now. IDs that already finished stay updated."""
    with _purchase_update_jobs_lock:
        job = _purchase_update_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Purchase update job was not found.")
        if job.get("status") != "running":
            return {"job_id": job_id, "stopped": False, "status": job.get("status")}
    session = getattr(request.state, "hub_session", None) or {}
    who = session.get("display_name") or session.get("username") or "you"
    return {"job_id": job_id, "stopped": stop_script(job_id, "stop:" + who), "status": "running"}


@app.post(PURCHASE_UPDATE_PATH + "/{provider}")
def start_purchase_update(provider: str, request: Request = None):
    job = PURCHASE_UPDATE_JOBS.get(provider)
    if job is None:
        raise HTTPException(404, "Unknown provider.")
    if not PLAYWRIGHT_PYTHON.is_file():
        raise HTTPException(
            503, f"Playwright Python was not found at {PLAYWRIGHT_PYTHON}."
        )
    if not job["script"].is_file():
        raise HTTPException(
            503,
            f"The {job['label']} purchase updater was not found at {job['script']}.",
        )
    chrome_note = "" if _purchase_update_lock.locked() else ensure_bot_chrome()
    if not _purchase_update_lock.acquire(blocking=False):
        raise HTTPException(
            409, "Another MROBO or RealROBO purchase update is already running."
        )
    expected, expected_ids = _expected_run(provider, "update")  # "about N min left"

    job_id = uuid.uuid4().hex
    progress_file = BASE / ".runtime" / "provider-progress" / f"{job_id}.csv"
    try:
        progress_file.parent.mkdir(parents=True, exist_ok=True)
        with progress_file.open("w", newline="", encoding="utf-8-sig") as file:
            csv.writer(file).writerow(PROVIDER_PROGRESS_FIELDS)
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id] = {
                "provider": provider,
                "label": job["label"],
                "status": "running",
                "summary": str(job["summary"]),
                "progress_file": progress_file,
                "output": "",
                "detail": "",
                "started_at": _now_text(),
                "started_by": ((getattr(request.state, "hub_session", None) or {}).get("display_name")
                               or (getattr(request.state, "hub_session", None) or {}).get("username") or "Hub")
                if request is not None else "Scheduler",  # Processing History: Manual or Timer page
                "finished_at": None,
                "expected": expected,
                "expected_ids": expected_ids,
            }
        threading.Thread(
            target=_run_purchase_update_job,
            args=(job_id, job, progress_file),
            daemon=True,
        ).start()
    except Exception as exc:
        with _purchase_update_jobs_lock:
            _purchase_update_jobs.pop(job_id, None)
        _purchase_update_lock.release()
        raise HTTPException(
            500, f"Could not start the {job['label']} purchase updater: {exc}"
        ) from exc
    return {"job_id": job_id, "status": "running", "label": job["label"], "chrome_note": chrome_note}


@app.get(PURCHASE_UPDATE_PATH + "/jobs/{job_id}")
def purchase_update_status(job_id: str):
    with _purchase_update_jobs_lock:
        job = _purchase_update_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Purchase update job was not found.")
        job_status = dict(job)

    progress_file = job_status.pop("progress_file")
    try:
        with progress_file.open("r", newline="", encoding="utf-8-sig") as file:
            reader = csv.DictReader(file)
            accounts = [
                {
                    field: row.get(field, "")
                    for field in ("account", "status", "details", "error", "started_at", "finished_at")
                }
                for row in reader
            ]
    except OSError as exc:
        raise HTTPException(
            500, f"Could not read live purchase update results: {exc}"
        ) from exc
    except csv.Error as exc:
        raise HTTPException(
            500, f"Live purchase update results are invalid: {exc}"
        ) from exc

    job_status["accounts"] = accounts
    job_status["completed_accounts"] = len(accounts)
    job_status["job_id"] = job_id
    running = job_status.get("status") == "running"
    job_status["step"] = _current_step(progress_file.with_suffix(".log")) if running else ""
    job_status["step_account"] = _current_account(progress_file.with_suffix(".log")) if running else ""
    return job_status


@app.post(PURCHASE_REVIEW)
@app.post(PURCHASE_MONTH)
def purchase_daily_review(
    request: Request,
    business_date: date = Form(...),
    mrobo: UploadFile = File(...),
    realrobo: UploadFile = File(...),
    icici: UploadFile = File(...),
    icici_second: UploadFile = File(...),
    hdfc: UploadFile = File(...),
    idfc: UploadFile = File(...),
):
    banks = {"ICICI": icici, "ICICI (2)": icici_second, "HDFC": hdfc, "IDFC": idfc}
    for label, file, limit in (
        ("MROBO", mrobo, MAX_BYTES),
        ("RealROBO", realrobo, MAX_BYTES),
        *((label, file, BANK_LIMIT) for label, file in banks.items()),
    ):
        if Path(file.filename or "").suffix.lower() not in UPLOAD_EXTENSIONS:
            raise HTTPException(400, f"Choose a {label} Excel workbook or CSV export.")
        file.file.seek(0, os.SEEK_END)
        size = file.file.tell()
        file.file.seek(0)
        if not 0 < size <= limit:
            raise HTTPException(
                400,
                f"{label} must be nonempty and no larger than {limit // (1024 * 1024)} MB.",
            )
    try:
        if request.url.path == PURCHASE_MONTH:
            folder = Path(mkdtemp(prefix="rupeebiz-purchase-"))
            try:
                output = monthly_tracker(
                    business_date,
                    mrobo.file.read(),
                    realrobo.file.read(),
                    {label: file.file for label, file in banks.items()},
                    folder,
                )
            except Exception:
                shutil.rmtree(folder, ignore_errors=True)
                raise
            media = (
                "application/vnd.ms-excel.sheet.binary.macroEnabled.12"
                if output.suffix == ".xlsb"
                else XLSX
            )
            return FileResponse(
                output,
                filename=output.name,
                media_type=media,
                headers={"Cache-Control": "no-store"},
                background=BackgroundTask(shutil.rmtree, folder, ignore_errors=True),
            )
        workbook = daily_input_review(
            business_date,
            mrobo.file.read(),
            realrobo.file.read(),
            {label: file.file for label, file in banks.items()},
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    except Exception:
        detail = (
            "Unable to create the monthly workbook. Check that Excel can open the local Tracker template."
            if request.url.path == PURCHASE_MONTH
            else "Could not read the worksheets. Check that each upload is a readable Excel or CSV file."
        )
        raise HTTPException(400, detail) from None
    return Response(workbook, media_type=XLSX, headers={"Cache-Control": "no-store"})


@app.post(REPORT_INFOGRAPHIC)
def generated_report_infographic(workbook: UploadFile = File(...)):
    if Path(workbook.filename or "").suffix.lower() not in {
        ".xls",
        ".xlsx",
        ".xlsm",
        ".xlsb",
    }:
        raise HTTPException(400, "Choose a readable Excel workbook.")
    try:
        result = infographic(workbook.file)
    except Exception:
        raise HTTPException(
            400, "The Hub could not read this workbook for an infographic."
        ) from None
    return JSONResponse(result, headers={"Cache-Control": "no-store"})


# =========================================================
# Sign-in: password, then a 6-digit code from an authenticator app
# =========================================================
class LoginBody(BaseModel):
    username: str
    password: str


class CodeBody(BaseModel):
    code: str


def _client(request: Request):
    return (request.client.host if request.client else ""), request.headers.get("user-agent", "")


def _set_session_cookie(response, token, hours):
    response.set_cookie(hub_auth.SESSION_COOKIE, token, max_age=int(hours * 3600), httponly=True,
                        samesite="strict", path="/")


def _session(request: Request):
    return (getattr(request.state, "hub_session", None)
            or hub_auth.get_session(request.cookies.get(hub_auth.SESSION_COOKIE)))


@app.get("/api/auth/me")
def auth_me(request: Request):
    session = _session(request)
    if not session:
        return JSONResponse({"signed_in": False}, headers={"Cache-Control": "no-store"})
    return JSONResponse({"signed_in": session["stage"] == "full", "stage": session["stage"],
                         "username": session["username"], "display_name": session["display_name"],
                         "role": session["role"], "two_step_ready": session["totp_enabled"]},
                        headers={"Cache-Control": "no-store"})


@app.post("/api/auth/login")
def auth_login(body: LoginBody, request: Request):
    ip, agent = _client(request)
    try:
        user = hub_auth.check_password_login(body.username, body.password)
    except hub_auth.AuthError as error:
        hub_auth.log_activity("Sign-in failed (password)", username=body.username[:64], method="POST",
                              path="/api/auth/login", status=401, ip=ip, user_agent=agent,
                              details={"reason": str(error)})
        raise HTTPException(401, str(error)) from None
    if not hub_auth.two_step_required():
        # Password-only sign-in (2-step is switched off: RUPEEBIZ_HUB_TWO_STEP is not "on").
        token = hub_auth.create_session(user["id"], "full", ip, agent)
        hub_auth.mark_signed_in(user["id"])
        session = {"user_id": user["id"], "username": user["username"], "role": user["role"]}
        hub_auth.log_activity("Signed in", session=session, method="POST", path="/api/auth/login",
                              status=200, ip=ip, user_agent=agent)
        response = JSONResponse({"next": "done", "signed_in": True, "role": user["role"],
                                 "username": user["username"], "display_name": user["display_name"]})
        _set_session_cookie(response, token, hub_auth.SESSION_COOKIE_DAYS * 24)
        return response
    who = {"user_id": user["id"], "username": user["username"], "role": user["role"]}
    if hub_auth.two_step_mode() == "email" and not (user.get("email") or "").strip():
        hub_auth.log_activity("Sign-in stopped: no email address for the code", session=who, method="POST",
                              path="/api/auth/login", status=403, ip=ip, user_agent=agent)
        raise HTTPException(403, "No email address is set for this account. Ask the admin to add one in manage_users.bat.")
    token = hub_auth.create_session(user["id"], "password", ip, agent)
    hub_auth.log_activity("Password accepted, waiting for 2-step code", session=who, method="POST",
                          path="/api/auth/login", status=200, ip=ip, user_agent=agent)
    if hub_auth.two_step_mode() == "email":
        try:
            sent_to = hub_auth.send_email_code(token, user)
        except hub_auth.AuthError as error:
            hub_auth.revoke_session(token)
            hub_auth.log_activity("Sign-in code email failed", session=who, method="POST", path="/api/auth/login",
                                  status=502, ip=ip, user_agent=agent, details={"reason": str(error)})
            raise HTTPException(502, str(error)) from None
        hub_auth.log_activity("Sign-in code emailed", session=who, method="POST", path="/api/auth/login",
                              status=200, ip=ip, user_agent=agent, details={"to": sent_to})
        response = JSONResponse({"next": "email", "sent_to": sent_to})
    else:
        response = JSONResponse({"next": "code" if user["totp_enabled"] else "setup"})
    _set_session_cookie(response, token, hub_auth.PASSWORD_STAGE_MINUTES / 60)
    return response


class SignupBody(BaseModel):
    username: str
    display_name: str | None = None
    email: str
    password: str


_signups_by_ip = {}


@app.post("/api/auth/signup")
def auth_signup(body: SignupBody, request: Request):
    """Create account from the sign-in page. The account starts turned off: the admin turns it on
    in manage_users.bat (option 6) before it can sign in."""
    ip, agent = _client(request)
    now = time.time()
    recent = [t for t in _signups_by_ip.get(ip, []) if now - t < 3600]
    if len(recent) >= 5:
        raise HTTPException(429, "Too many new accounts from this computer. Try again later.")
    if "@" not in (body.email or ""):
        raise HTTPException(400, "Enter a valid email address.")
    try:
        hub_auth.create_user(body.username, body.password, "employee", (body.display_name or "").strip()[:80] or None,
                             body.email, active=False)
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    _signups_by_ip[ip] = recent + [now]
    hub_auth.log_activity("Account created, waiting for admin to turn it on", username=body.username.strip()[:64],
                          method="POST", path="/api/auth/signup", status=200, ip=ip, user_agent=agent)
    return {"ok": True}


@app.post("/api/auth/email/resend")
def auth_email_resend(request: Request):
    ip, agent = _client(request)
    session = _session(request)
    if not session or session["stage"] != "password":
        raise HTTPException(401, "Sign in with your password first.")
    try:
        sent_to = hub_auth.send_email_code(request.cookies.get(hub_auth.SESSION_COOKIE),
                                           hub_auth.get_user_by_id(session["user_id"]))
    except hub_auth.AuthError as error:
        raise HTTPException(429 if "Wait" in str(error) else 502, str(error)) from None
    hub_auth.log_activity("Sign-in code emailed again", session=session, method="POST",
                          path="/api/auth/email/resend", status=200, ip=ip, user_agent=agent, details={"to": sent_to})
    return {"sent_to": sent_to}


@app.post("/api/auth/email/verify")
def auth_email_verify(body: CodeBody, request: Request):
    ip, agent = _client(request)
    old_token = request.cookies.get(hub_auth.SESSION_COOKIE)
    session = _session(request)
    if not session or session["stage"] != "password":
        raise HTTPException(401, "Sign in with your password first.")
    try:
        hub_auth.check_email_code(old_token, session["user_id"], body.code)
    except hub_auth.AuthError as error:
        hub_auth.log_activity("Sign-in failed (email code)", session=session, method="POST",
                              path="/api/auth/email/verify", status=401, ip=ip, user_agent=agent,
                              details={"reason": str(error)})
        raise HTTPException(401, str(error)) from None
    hub_auth.revoke_session(old_token)
    token = hub_auth.create_session(session["user_id"], "full", ip, agent)
    hub_auth.log_activity("Signed in (email code)", session=session, method="POST",
                          path="/api/auth/email/verify", status=200, ip=ip, user_agent=agent)
    response = JSONResponse({"signed_in": True, "role": session["role"], "username": session["username"],
                             "display_name": session["display_name"]})
    _set_session_cookie(response, token, hub_auth.SESSION_COOKIE_DAYS * 24)
    return response


@app.get("/api/auth/totp/setup")
def auth_totp_setup(request: Request):
    session = _session(request)
    if not session or session["stage"] != "password":
        raise HTTPException(401, "Sign in with your password first.")
    if session["totp_enabled"]:
        raise HTTPException(409, "2-step verification is already set up. Enter the code from your app.")
    secret = hub_auth.start_two_step_setup(session["user_id"])
    return JSONResponse({"secret": " ".join(secret[i:i + 4] for i in range(0, len(secret), 4)),
                         "uri": hub_auth.otpauth_uri(session["username"], secret),
                         "issuer": hub_auth.ISSUER, "account": session["username"]},
                        headers={"Cache-Control": "no-store"})


@app.post("/api/auth/totp/verify")
def auth_totp_verify(body: CodeBody, request: Request):
    ip, agent = _client(request)
    old_token = request.cookies.get(hub_auth.SESSION_COOKIE)
    session = _session(request)
    if not session or session["stage"] != "password":
        raise HTTPException(401, "Sign in with your password first.")
    first_time = not session["totp_enabled"]
    try:
        hub_auth.check_code(session["user_id"], body.code)
    except hub_auth.AuthError as error:
        hub_auth.log_activity("Sign-in failed (2-step code)", session=session, method="POST",
                              path="/api/auth/totp/verify", status=401, ip=ip, user_agent=agent)
        raise HTTPException(401, str(error)) from None
    hub_auth.revoke_session(old_token)
    token = hub_auth.create_session(session["user_id"], "full", ip, agent)
    hub_auth.log_activity("Signed in" + (" (2-step set up)" if first_time else ""), session=session,
                          method="POST", path="/api/auth/totp/verify", status=200, ip=ip, user_agent=agent)
    response = JSONResponse({"signed_in": True, "role": session["role"], "username": session["username"],
                             "display_name": session["display_name"]})
    _set_session_cookie(response, token, hub_auth.SESSION_COOKIE_DAYS * 24)
    return response


@app.post("/api/auth/logout")
def auth_logout(request: Request):
    ip, agent = _client(request)
    session = _session(request)
    hub_auth.revoke_session(request.cookies.get(hub_auth.SESSION_COOKIE), "Signed out")
    if session:
        hub_auth.log_activity("Signed out", session=session, method="POST", path="/api/auth/logout",
                              status=200, ip=ip, user_agent=agent)
    response = JSONResponse({"signed_in": False})
    response.delete_cookie(hub_auth.SESSION_COOKIE, path="/")
    return response


class PageViewBody(BaseModel):
    page: str
    title: str = ""


@app.post("/api/activity/page")
def activity_page(body: PageViewBody, request: Request):
    """The browser tells the hub which page was opened, so page visits are in the activity log too."""
    session = _session(request)
    if not session or session.get("stage") != "full":
        raise HTTPException(401, "Please sign in.")
    ip, agent = _client(request)
    title = (body.title or body.page)[:80]
    hub_auth.log_activity(f"Opened page: {title}", session=session, method="PAGE", path=f"#{body.page[:60]}",
                          status=200, ip=ip, user_agent=agent)
    return {"ok": True}


class AuditBody(BaseModel):
    event: str
    details: str = ""


@app.post("/api/activity/audit")
def activity_audit(body: AuditBody, request: Request):
    """One Audit History line (download fetched, report made...), kept so it is still there after sign-out."""
    session = _session(request)
    if not session or session.get("stage") != "full":
        raise HTTPException(401, "Please sign in.")
    ip, agent = _client(request)
    hub_auth.log_activity(f"Audit: {body.event[:80]}", session=session, method="AUDIT", path="#audit",
                          status=200, ip=ip, user_agent=agent, details={"text": body.details[:500]})
    return {"ok": True}


@app.get("/api/activity/mine")
def activity_mine(request: Request, limit: int = 200):
    """The signed-in person's own Audit History, newest first."""
    session = _session(request)
    if not session or session.get("stage") != "full":
        raise HTTPException(401, "Please sign in.")
    if not session.get("user_id"):  # sign-in paused: no personal history
        return JSONResponse({"rows": []}, headers={"Cache-Control": "no-store"})
    return JSONResponse({"rows": hub_auth.my_audit_history(session["user_id"], limit, session.get("username"))},
                        headers={"Cache-Control": "no-store"})


# ---------------------------------------------------------------- users (Admin Dashboard)
def _require_admin(request: Request):
    session = _session(request)
    if not session or session.get("stage") != "full" or session["role"] != "admin":
        raise HTTPException(403, "Only admins can manage users.")
    return session


@app.get("/api/admin/users")
def admin_users(request: Request):
    _require_admin(request)
    rows = hub_auth.list_users()
    users = [{"username": u, "display_name": name or "", "role": role, "active": bool(active),
              "two_step": bool(totp), "last_login": last.isoformat() if last else None,
              "locked": bool(locked and locked.timestamp() > time.time()), "email": email or "",
              # Created from "Create account" and never turned on yet.
              "waiting": not active and not last}
             for u, name, role, active, totp, last, locked, email in rows]
    users.sort(key=lambda user: (not user["waiting"], user["username"].lower()))
    return JSONResponse({"users": users}, headers={"Cache-Control": "no-store"})


class AdminUserChange(BaseModel):
    active: bool | None = None
    role: str | None = None
    email: str | None = None
    password: str | None = None
    reset_two_step: bool = False


@app.post("/api/admin/users/{username}")
def admin_user_change(username: str, body: AdminUserChange, request: Request):
    """Turn on/off, role, email or a new password for one user (what manage_users.bat does)."""
    session = _require_admin(request)
    me = username.strip().lower() == session["username"].lower()
    if me and (body.active is False or (body.role and body.role != "admin")):
        raise HTTPException(400, "You can't turn off or demote your own account.")
    done = []
    try:
        if body.active is not None:
            hub_auth.set_active(username, body.active)
            done.append("turned on" if body.active else "turned off")
        if body.role:
            hub_auth.set_role(username, body.role)
            done.append(f"role {body.role}")
        if body.email is not None:
            hub_auth.set_email(username, body.email)
            done.append("email set")
        if body.password:
            hub_auth.reset_password(username, body.password, reset_two_step=body.reset_two_step)
            done.append("password reset" + (" and 2-step reset" if body.reset_two_step else ""))
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    if not done:
        raise HTTPException(400, "Nothing to change.")
    ip, agent = _client(request)
    hub_auth.log_activity(f"User {username}: " + ", ".join(done), session=session, method="POST",
                          path="/api/admin/users", status=200, ip=ip, user_agent=agent,
                          details={"user": username, "changes": done})
    return {"ok": True, "done": done}


@app.get("/api/admin/activity")
def admin_activity(request: Request, limit: int = 200, user: str | None = None):
    session = _session(request)
    if not session or session["role"] != "admin":
        raise HTTPException(403, "Only admins can see the activity log.")
    return JSONResponse({"rows": hub_auth.recent_activity(limit, user)}, headers={"Cache-Control": "no-store"})


# ---------- Scheduled downloads (Schedule page) ----------

def _scheduled_step(provider, operation, report_date, account=""):
    """Start one step for the scheduler, exactly like pressing its button."""
    try:
        if operation == "update":
            return "update", start_purchase_update(provider)["job_id"]
        dates = ({"business_date": report_date, "date_from": None, "date_to": None}
                 if operation in ("stat", "export")
                 else {"business_date": None, "date_from": report_date, "date_to": report_date})
        started = start_provider_download(provider, operation, account=account, single_mode=None,
                                          apis_password=APIS_PAGE_PASSWORD, **dates)
    except HTTPException as error:
        if error.status_code == 409:
            raise hub_scheduler.Scheduler.BusyError() from None
        raise RuntimeError(error.detail) from None
    return "download", started["job_id"]


def _scheduled_wait(handle):
    kind, job_id = handle
    jobs, lock = ((_purchase_update_jobs, _purchase_update_jobs_lock) if kind == "update"
                  else (_provider_download_jobs, _provider_download_jobs_lock))
    while True:
        with lock:
            job = dict(jobs.get(job_id) or {})
        if not job:
            return "failed", "The job was lost."
        if job.get("status") != "running":
            return job.get("status", "failed"), job.get("detail") or ""
        time.sleep(5)


def _scheduled_api_providers():
    """APIs with at least one Active ID, in the APIs page order."""
    try:
        values = dotenv_values(PROVIDER_ENV_FILE) if PROVIDER_ENV_FILE.is_file() else {}
    except OSError:
        values = {}
    active = set()
    for row, (_, slot) in api_portal_slots(values).items():
        provider = _api_download_key(slot.rsplit("_", 1)[0])
        if provider in PROVIDER_TRANSACTION_JOBS and api_row_state(values, row) == "active":
            active.add(provider)
    return [provider for provider in PROVIDER_TRANSACTION_JOBS if provider in active]


def _scheduler_log(action, details):
    hub_auth.log_activity(action, username="scheduler", method="SCHEDULE", path="/schedule", details=details)


hub_scheduler.JOBS.update({f"apis:{key}": f"{job['label']} (all its active IDs)"
                           for key, job in PROVIDER_TRANSACTION_JOBS.items()})
def _scheduled_stop(handle, who):
    return stop_script(handle[1], who) if handle else False


_scheduler = hub_scheduler.Scheduler(_scheduled_step, _scheduled_wait, _scheduled_api_providers, _scheduler_log,
                                     stop_step=_scheduled_stop)


@app.on_event("startup")
def _start_scheduler():
    _scheduler.start()  # database down: the watcher keeps retrying every 30 seconds
    try:
        download_log.ensure_schema()  # app.hub_downloads shows in pgAdmin before the first download
    except Exception as error:
        logging.getLogger(__name__).warning("Download history table not ready: %s", error)


class ScheduleBody(BaseModel):
    job: str
    time: str
    days: list[str]
    date_rule: str = "yesterday"


# Who may set timers. For now everyone signed in; later e.g. ("admin",) to limit it.
SCHEDULE_EDIT_ROLES = ("admin", "employee")


def _schedule_admin(request: Request):
    session = _session(request)
    if not session or session["role"] not in SCHEDULE_EDIT_ROLES:
        raise HTTPException(403, "Your account cannot change timers.")
    return session


@app.get("/api/schedules")
def schedules_list(request: Request):
    session = _session(request)
    try:
        data = hub_scheduler.list_all()
    except Exception as error:
        raise HTTPException(503, f"Schedules need the database: {error.__class__.__name__}") from None
    data["can_edit"] = bool(session and session["role"] in SCHEDULE_EDIT_ROLES)
    return JSONResponse(data, headers={"Cache-Control": "no-store"})


@app.post("/api/schedules")
def schedules_create(body: ScheduleBody, request: Request):
    session = _schedule_admin(request)
    try:
        schedule_id = hub_scheduler.create(body.job, body.time, body.days, body.date_rule, session["username"])
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    return {"id": schedule_id}


@app.get("/api/schedules/live")
def schedules_live():
    """The timer run that is going on now: its steps, and the job id of the step that is running."""
    return JSONResponse({"current": _scheduler.live()}, headers={"Cache-Control": "no-store"})


@app.post("/api/schedules/stop")
def schedules_stop(request: Request):
    session = _schedule_admin(request)
    if not _scheduler.stop(session["username"]):
        raise HTTPException(404, "No timer run is going on now.")
    return {"ok": True}


class FlowTimerBody(BaseModel):
    time: str
    steps: list[dict]


@app.post("/api/schedules/flow/{provider}")
def schedules_flow(provider: str, body: FlowTimerBody, request: Request):
    """The one daily timer on the MROBO / RealROBO page: its steps run one after another."""
    session = _schedule_admin(request)
    try:
        schedule_id = hub_scheduler.set_flow(provider, body.time, body.steps, session["username"])
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    return {"id": schedule_id}


class CardTimerBody(BaseModel):
    job: str
    time: str
    date_rule: str = "yesterday"


@app.post("/api/schedules/card")
def schedules_card(body: CardTimerBody, request: Request):
    """Timer box on a download card: set (or change) that card's daily time."""
    session = _schedule_admin(request)
    try:
        schedule_id = hub_scheduler.set_for_job(body.job, body.time, body.date_rule, session["username"])
    except ValueError as error:
        raise HTTPException(400, str(error)) from None
    return {"id": schedule_id}


@app.post("/api/schedules/{schedule_id}/{action}")
def schedules_action(schedule_id: int, action: str, request: Request):
    _schedule_admin(request)
    if action in ("on", "off"):
        found = hub_scheduler.set_enabled(schedule_id, action == "on")
        if action == "off":  # Pause also stops this timer's run if it is going on now
            _scheduler.stop(_session(request)["username"], schedule_id)
    elif action == "run-now":
        found = _scheduler.run_now(schedule_id)
    else:
        raise HTTPException(404, "Unknown action.")
    if not found:
        raise HTTPException(404, "Schedule not found.")
    return {"ok": True}


@app.delete("/api/schedules/{schedule_id}")
def schedules_delete(schedule_id: int, request: Request):
    _schedule_admin(request)
    if not hub_scheduler.delete(schedule_id):
        raise HTTPException(404, "Schedule not found.")
    return {"ok": True}


# Formula Rules page (Admin): locked with the Provider Credentials password.
app.include_router(build_formula_rules_router(
    require_provider_credentials_access,
    lambda request: (_session(request) or {}).get("display_name") or (_session(request) or {}).get("username") or "Hub",
))


# Outermost: every /api/ call needs a signed-in browser, and each action is logged.
app.add_middleware(hub_auth.HubSecurityMiddleware)


@app.get("/")
def index():
    return FileResponse(FRONTEND / "index.html", headers={"Cache-Control": "no-store"})


@app.get("/favicon.ico")
def favicon():
    """The browser tab icon: the RupeeBiz mark."""
    return FileResponse(FRONTEND / "rupeebiz-mark.png", media_type="image/png")


@app.get("/{asset}")
def frontend_asset(asset: str):
    if asset not in {
        "index.html",
        "script.js",
        "style.css",
        "rupeebiz-mark.png",
        "mrobo-logo.png",
        "realrobo-logo.png",
        "qrcode.js",
        "formula_rules_page.js",
    }:
        raise HTTPException(404)
    return FileResponse(FRONTEND / asset, headers={"Cache-Control": "no-store"})


if __name__ == "__main__":
    import uvicorn

    # 0.0.0.0: other computers on the office network can open the hub (everyone must sign in).
    # Set RUPEEBIZ_HUB_BIND=127.0.0.1 in .env to allow only this PC.
    uvicorn.run(app, host=os.environ.get("RUPEEBIZ_HUB_BIND", "0.0.0.0").strip() or "0.0.0.0",
                port=8770, access_log=False)
