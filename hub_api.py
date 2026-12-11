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
from provider_folders import month_folder  # Z:\1. Reports\<year>\<MM.Month> (API day workbooks)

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
    reveal_provider_password,
    set_api_account_archived,
    set_api_slot_active,
    save_provider_credentials,
)
from report_database import (
    create_report_run,
    fail_report_run,
    finish_report_run,
    save_input_files,
    save_main_report_rows,
    save_report_output,
)
from cutoff_report import generate_cutoff_report
from report_formulas import save_report_cells
from stock_upload_formats import EXCEL_EXTENSIONS, stock_workbook_bytes
from purchase_tracker import UPLOAD_EXTENSIONS, daily_input_review, provider_inputs
from purchase_month import monthly_tracker
from report_infographic import infographic

logger = logging.getLogger(__name__)

app = FastAPI(title="RupeeBiz Central Data Hub", docs_url=None, redoc_url=None)
app.add_middleware(TrustedHostMiddleware, allowed_hosts=["127.0.0.1", "localhost"])
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLSM = "application/vnd.ms-excel.sheet.macroEnabled.12"
PROVIDER_PROGRESS_FIELDS = ("account", "status", "rows", "filename", "error", "details")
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
    added, hidden, inactive = [], [], []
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
    return JSONResponse({"added": added, "hidden": hidden, "inactive": inactive},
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


@app.post("/api/reports/daily-stock")
def daily_stock(
    business_date: date = Form(...),
    cutoff_time: datetime_time = Form(...),
    mrobo: UploadFile = File(...),
    realrobo: UploadFile = File(...),
    payments: UploadFile = File(...),
    previous_report: UploadFile | None = File(None),
):
    if cutoff_time not in {
        datetime_time(10, 0),
        datetime_time(12, 0),
        datetime_time(14, 0),
        datetime_time(16, 0),
        datetime_time(18, 0),
    }:
        raise HTTPException(
            400, "Choose a report cutoff of 10 AM, 12 PM, 2 PM, 4 PM, or 6 PM."
        )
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
    try:
        run_id = create_report_run(business_date, cutoff_time)
        run_dir = save_input_files(run_id, uploads, filenames)
        if cutoff_time != datetime_time(10, 0) and "previous_report" in uploads:
            # 12 PM to 6 PM: refresh the previous cutoff's full workbook with
            # the new provider and bank data, keeping every formula and typed
            # value, and return the complete .xlsm.
            workbook, stats = generate_cutoff_report(business_date, uploads, cutoff_time)
            label = cutoff_time.strftime("%I %p").lstrip("0")
            output_name = (
                f"Daily stock report New {business_date.strftime('%d-%m-%Y')}_{label}.xlsm"
            )
            save_report_output(run_id, output_name, workbook, run_dir)
            issue_count = save_main_report_rows(run_id, workbook)
            save_report_cells(run_id, workbook)
            finish_report_run(run_id, issue_count)
            return Response(
                workbook,
                media_type=XLSM,
                headers={
                    "X-Report-Scope": "full",
                    "X-Report-Filename": output_name,
                    "X-Report-Run-Id": str(run_id),
                    "X-Report-Cutoff": cutoff_time.strftime("%H:%M"),
                    "X-Report-Issues": str(issue_count),
                    "X-Report-Rows": f"{stats['mrobo_rows']},{stats['realrobo_rows']},{stats['bank_rows']}",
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
        save_report_output(run_id, output_name, workbook, run_dir)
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
    }
    if operation not in configs:
        raise HTTPException(404, "Unknown provider download operation.")
    job = configs[operation].get(provider)
    if job is None:
        raise HTTPException(404, "Unknown provider.")
    return job


def _find_provider_download_report(job, operation, started_ns, business_date=None, date_from=None, date_to=None):
    if operation == "stat":
        standard_report = job["report"].parent / centralized_name(job["label"] + " Statistics", business_date)
        candidates = [standard_report]
        candidates.extend(
            standard_report.parent.glob(
                f"*{standard_report.stem}*{standard_report.suffix}"  # also "<ID name> ..." single-ID files
            )
        )
    elif operation == "export":
        candidates = list(
            job["folder"].glob("*" + Path(centralized_name(job["label"] + " Export", business_date)).stem + "*.xlsx")
        )
    elif operation == "transactions":
        # Every API goes into the day's workbook on Z:, one sheet per API ID:
        # Z:\1. Reports\<year>\<MM.Month>\API\API <date>.xlsx (month of the From date).
        api_folder = month_folder(date_from or business_date or date.today()) / "API"
        candidates = [path for path in api_folder.glob("API *.xlsx")
                      if not path.name.startswith(".")] if api_folder.is_dir() else []
    else:
        output_name = Path(centralized_name(job["label"] + " Purchase", date_from, date_to)).stem
        candidates = list(job["folder"].glob("*" + output_name + "*.xlsx"))

    new_reports = [
        path
        for path in candidates
        if path.is_file() and path.stat().st_mtime_ns > started_ns
    ]
    return max(new_reports, key=lambda path: path.stat().st_mtime_ns) if new_reports else None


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
                               single_mode=""):
    timeout = {"stat": 30 * 60, "export": 45 * 60, "purchase": 60 * 60, "transactions": 20 * 60}[operation]
    started_ns = time.time_ns()
    script_env = os.environ.copy()
    script_env["PYTHONIOENCODING"] = "utf-8"  # portal text (e.g. zero-width spaces) must not crash print()
    script_env["PYTHONUTF8"] = "1"
    script_env["RUPEEBIZ_PROGRESS_FILE"] = str(progress_file)
    script_env["RUPEEBIZ_ALERT_FILE"] = str(_alert_file(progress_file))
    for name in ("RUPEEBIZ_API_ACCOUNT", "RUPEEBIZ_ONLY_ACCOUNT", "RUPEEBIZ_SINGLE_MODE"):
        script_env.pop(name, None)
    if account and operation == "transactions":
        script_env["RUPEEBIZ_API_ACCOUNT"] = account  # download only this ID
    elif account:
        # MROBO / RealROBO single ID: add to the centralized workbook or keep it separate.
        script_env["RUPEEBIZ_ONLY_ACCOUNT"] = account
        script_env["RUPEEBIZ_SINGLE_MODE"] = single_mode or "merge"
    if operation in ("purchase", "transactions"):
        script_env["RUPEEBIZ_REPORT_DATE_FROM"] = date_from.isoformat()
        script_env["RUPEEBIZ_REPORT_DATE_TO"] = date_to.isoformat()
    else:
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
            timeout=timeout,
            check=False,
        )
        log_file = progress_file.with_suffix(".log")
        try:
            log_file.write_text((result.stdout or "") + "\n" + (result.stderr or ""), encoding="utf-8")
        except OSError:
            pass
        if result.returncode != 0:
            raise RuntimeError(_short_failure(job["label"], operation, result, progress_file))

        report = _find_provider_download_report(
            job,
            operation,
            started_ns,
            business_date=business_date,
            date_from=date_from,
            date_to=date_to,
        )
        if report is None:
            raise RuntimeError(
                f"{job['label']} did not create a new {operation} workbook. "
                "Check its account results and browser connection."
            )
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {"status": "completed", "report": report, "detail": ""}
            )
    except subprocess.TimeoutExpired:
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {
                    "status": "failed",
                    "detail": (
                        f"{job['label']} {operation} exceeded "
                        f"{timeout // 60} minutes and was stopped."
                    ),
                }
            )
    except Exception as exc:
        with _provider_download_jobs_lock:
            _provider_download_jobs[job_id].update(
                {"status": "failed", "detail": str(exc)}
            )
    finally:
        _provider_stat_lock.release()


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
):
    job = _provider_download_config(provider, operation)
    if operation == "transactions":
        require_apis_access(apis_password)  # APIs page is password protected
    # One ID of a multi-ID API (its slot number, e.g. "02"); empty = every ID.
    account = (account or "").strip()
    if account and (not re.fullmatch(r"\d{2}", account)
                    or (operation != "transactions" and provider not in _SINGLE_ID_PREFIX)):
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

    if operation in ("purchase", "transactions"):
        if date_from is None or date_to is None:
            raise HTTPException(422, "Choose both From and To dates.")
        if date_from > date_to:
            raise HTTPException(400, "From date must be on or before To date.")
    elif business_date is None:
        raise HTTPException(422, "Choose a Business date.")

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
            }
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

    return {"job_id": job_id, "status": "running", "label": job["label"]}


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
                    for field in ("account", "status", "rows", "filename", "error")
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
        "alerts": _read_alerts(job_status["progress_file"]),
    }


@app.get("/api/providers/downloads/jobs/{job_id}/file")
def provider_download_file(job_id: str):
    with _provider_download_jobs_lock:
        job = _provider_download_jobs.get(job_id)
        if job is None:
            raise HTTPException(404, "Provider download job was not found.")
        job_status = dict(job)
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
        output = (result.stdout or "") + ("\n" + result.stderr if result.stderr else "")
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id].update(
                {
                    "status": "completed" if result.returncode == 0 else "failed",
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
                    "detail": f"{job['label']} purchase update exceeded 45 minutes and was stopped.",
                }
            )
    except Exception as exc:
        with _purchase_update_jobs_lock:
            _purchase_update_jobs[job_id].update(
                {
                    "status": "failed",
                    "detail": f"Could not run {job['label']} purchase updater: {exc}",
                }
            )
    finally:
        _purchase_update_lock.release()


@app.post(PURCHASE_UPDATE_PATH + "/{provider}")
def start_purchase_update(provider: str):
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
    if not _purchase_update_lock.acquire(blocking=False):
        raise HTTPException(
            409, "Another MROBO or RealROBO purchase update is already running."
        )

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
    return {"job_id": job_id, "status": "running", "label": job["label"]}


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
                    for field in ("account", "status", "details", "error")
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


@app.get("/")
def index():
    return FileResponse(FRONTEND / "index.html", headers={"Cache-Control": "no-store"})


@app.get("/{asset}")
def frontend_asset(asset: str):
    if asset not in {
        "index.html",
        "script.js",
        "style.css",
        "rupeebiz-mark.png",
        "mrobo-logo.png",
        "realrobo-logo.png",
    }:
        raise HTTPException(404)
    return FileResponse(FRONTEND / asset, headers={"Cache-Control": "no-store"})


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8770, access_log=False)
