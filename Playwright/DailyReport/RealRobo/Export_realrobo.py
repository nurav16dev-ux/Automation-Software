import argparse
import csv
import os
import re
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))  # shared .env and provider_progress.py live in DailyReport/
from provider_progress import save_provider_progress
from retry_failed import retry_failed_once  # failed IDs run once more after the loop
import single_id  # one ID from the hub: add to the centralized workbook or keep it separate
from report_paths import REPORTS_ROOT  # dynamic save folder (this PC's Desktop)
from excel_dates import fix_date_columns  # portal date text -> real Excel dates (Date filter groups them by year/month)
from report_paths import centralized_name, date_label, id_folder_name  # file names: ID name, Centralized <Report> <date>
from provider_folders import check_files_root, provider_date_path  # Z:\1. Reports\<year>\<MM.Month>\REALROBO\<d-m-yyyy>
try:
    from chrome_window import minimize_window, show_window
except ImportError:  # pragma: no cover - allows importing from tests
    def minimize_window(page):
        return None

    def show_window(page):
        return None


# =========================================================
# Configuration
# =========================================================
BASE_URL = "https://control.realrobo.in"
LOGIN_URL = f"{BASE_URL}/auth/login"
CHROME_CDP = "http://127.0.0.1:9222"

LATITUDE = 19.1579
LONGITUDE = 72.9935
LOCATION_ACCURACY = 50
MAX_ACCOUNT_SLOTS = 30

BASE_FOLDER = REPORTS_ROOT / "RealRobo_Reports"
# Only the centralized workbook stays in RealRobo_Reports: per-ID downloads and the
# summary are working files in a temp folder removed after the run.
import atexit as _atexit, shutil as _shutil, tempfile as _tempfile  # noqa: E401
WORK_FOLDER = Path(_tempfile.mkdtemp(prefix="realrobo-export-"))
_atexit.register(_shutil.rmtree, WORK_FOLDER, True)
DEBUG_FOLDER = Path(__file__).resolve().parents[3] / ".runtime" / "debug" / "RealROBO Export"
BASE_FOLDER.mkdir(parents=True, exist_ok=True)
DEBUG_FOLDER.mkdir(parents=True, exist_ok=True)

SUMMARY_FILE = WORK_FOLDER / "realrobo_export_summary.csv"  # working file only

# Keep the date passed by the portal before loading .env, because the portal's
# date should take precedence over any date stored in that file.
REQUESTED_DATE_FROM_HUB = os.getenv("RUPEEBIZ_REPORT_DATE")
ENV_FILE = Path(__file__).resolve().parents[1] / ".env"
if not ENV_FILE.exists():
    raise FileNotFoundError(f".env file not found: {ENV_FILE}")
load_dotenv(ENV_FILE, override=True)

REPORT_DATE = datetime.strptime(
    REQUESTED_DATE_FROM_HUB
    or os.getenv("RUPEEBIZ_REPORT_DATE")
    or datetime.now().strftime("%Y-%m-%d"),
    "%Y-%m-%d",
).date()
EXPECTED_DATE = REPORT_DATE.strftime("%Y-%m-%d")
DISPLAY_DATE = REPORT_DATE.strftime("%d %b %Y")
CONSOLIDATED_FILE = provider_date_path("realrobo", REPORT_DATE) / centralized_name("RealROBO Export", REPORT_DATE)  # Centralized RealROBO Export 06-12-2026.xlsx


def required_env(key):
    value = os.getenv(key)
    if value is None or not value.strip():
        raise RuntimeError(f"Missing {key} in the .env file.")
    return value.strip()


def validate_pin(pin, variable_name):
    if not re.fullmatch(r"[0-9]{6}", pin):
        raise RuntimeError(f"{variable_name} must contain exactly six digits.")


def load_accounts():
    accounts = []
    skipped = []
    shared_pin = (os.getenv("MROBOTICS_PASSKEY") or "").strip()
    account_15_pin = (os.getenv("ACCOUNT_15_PASSKEY") or "").strip()
    account_15_pin = account_15_pin or shared_pin  # Account 15 uses the shared PIN unless ACCOUNT_15_PASSKEY is set
    for number in range(1, MAX_ACCOUNT_SLOTS + 1):
        account_id = f"{number:02d}"
        username = (os.getenv(f"ACCOUNT_{account_id}_USERNAME") or "").strip()
        password = (os.getenv(f"ACCOUNT_{account_id}_PASSWORD") or "").strip()
        if not username and not password:
            skipped.append(account_id)
            continue
        if not username or not password:
            raise RuntimeError(
                f"Account_{account_id} needs both a username and password."
            )
        pin = account_15_pin if number == 15 else shared_pin
        pin_name = "ACCOUNT_15_PASSKEY" if number == 15 and os.getenv("ACCOUNT_15_PASSKEY") else "MROBOTICS_PASSKEY"
        if not pin:
            raise RuntimeError(f"Missing {pin_name} for configured Account_{account_id}.")
        validate_pin(pin, pin_name)
        accounts.append({
            "name": f"Account_{account_id}",
            "username": username,
            "password": password,
            "pin": pin,
        })
    if not accounts:
        raise RuntimeError("No RealRobo accounts are configured. Keep username and password entries for at least one account in .env.")
    if skipped:
        print("Skipped accounts with missing credentials:", ", ".join(skipped))
    return accounts


ACCOUNTS = load_accounts()
ACCOUNTS = single_id.pick(ACCOUNTS)  # only the chosen ID when the hub asks for one
STANDARD_FILE = CONSOLIDATED_FILE
CONSOLIDATED_FILE = single_id.output_path(STANDARD_FILE)  # single ID: separate file, or merged below
print("Total accounts loaded:", len(ACCOUNTS))


# =========================================================
# Browser and diagnostics helpers
# =========================================================
def wait(page, milliseconds=800):
    page.wait_for_timeout(milliseconds)


def body_text(page):
    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def account_folder(account_name):
    folder = WORK_FOLDER / id_folder_name(ACCOUNTS, account_name)  # temporary: removed after the run
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def save_debug(page, account_name, suffix):
    folder = DEBUG_FOLDER / account_name
    folder.mkdir(parents=True, exist_ok=True)
    try:
        (folder / f"{suffix}.txt").write_text(
            f"URL: {page.url}\n\n{body_text(page)[:15000]}",
            encoding="utf-8",
        )
        (folder / f"{suffix}.html").write_text(page.content(), encoding="utf-8")
        print("Diagnostic files saved:", folder)
    except Exception as error:
        print("Could not save diagnostics:", error)


def configure_location(context):
    context.grant_permissions(["geolocation"], origin=BASE_URL)
    context.set_geolocation({
        "latitude": LATITUDE,
        "longitude": LONGITUDE,
        "accuracy": LOCATION_ACCURACY,
    })


def login_state(page):
    if page.is_closed():
        return "unknown"
    url = page.url.lower()
    text = body_text(page)
    if re.search(r"enter your pin", text, re.I):
        return "pin"
    if re.search(
        r"invalid username|invalid password|incorrect password|invalid credentials|"
        r"account locked|too many attempts|incorrect pin|invalid pin",
        text,
        re.I,
    ):
        return "error"
    if "/auth/login" in url:
        return "login"
    if "/user/" in url and "enter your pin" not in text.lower():
        return "dashboard"
    indicators = sum(
        term in text.lower() for term in ("dashboard", "reports", "live graph", "settings")
    )
    return "dashboard" if indicators >= 2 else "unknown"


def wait_for_state(page, wanted, timeout_seconds=30):
    for _ in range(timeout_seconds * 2):
        state = login_state(page)
        if state in wanted:
            return state
        wait(page, 500)
    return login_state(page)


def wait_authenticated(page, timeout_seconds=60):
    for second in range(timeout_seconds):
        state = login_state(page)
        if state == "dashboard":
            return True
        if state == "error":
            return False
        if second % 5 == 0:
            print(f"Waiting for authentication: {second}/{timeout_seconds} seconds")
        wait(page, 1000)
    return False


def login_realrobo(page, account):
    print("\nOpening RealRobo login for", account["name"])
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)

    username = page.locator('input[placeholder="Enter your username"]').first
    password = page.locator('input[placeholder="Enter your password"]').first
    username.wait_for(state="visible", timeout=20000)
    password.wait_for(state="visible", timeout=20000)
    username.fill(account["username"])
    password.fill(account["password"])

    sign_in = page.get_by_role("button", name="Sign In", exact=True)
    sign_in.wait_for(state="visible", timeout=15000)
    if sign_in.count() != 1:
        raise RuntimeError("Normal Sign In button was not unique.")
    sign_in.click()

    state = wait_for_state(page, {"dashboard", "pin", "error"}, 35)
    if state == "dashboard":
        print("Dashboard opened successfully.")
        return
    if state == "error":
        raise RuntimeError("RealRobo displayed a login error.")
    if state != "pin":
        save_debug(page, account["name"], "login_state_unknown")
        raise RuntimeError("Could not identify the RealRobo authentication screen.")

    print("Six-digit PIN screen detected.")
    page.keyboard.press("Escape")
    wait(page, 300)
    page.keyboard.type(account["pin"], delay=300)
    page.keyboard.press("Enter")
    print("PIN submitted.")

    if wait_authenticated(page, 60):
        print("PIN verification successful.")
        return

    state = login_state(page)
    if state == "error":
        save_debug(page, account["name"], "pin_error")
        raise RuntimeError("RealRobo rejected the PIN.")

    save_debug(page, account["name"], "pin_verification_timeout")
    print("Complete any remaining verification in the browser.")
    input("After the authenticated page opens, press ENTER here: ")
    if wait_authenticated(page, 15):
        return
    raise RuntimeError("RealRobo authentication was not confirmed.")


# =========================================================
# Reports > Export Report, select Day/date, download
# =========================================================
def open_export_report(page, account_name):
    print("Opening Reports > Export Report...")
    reports = page.get_by_text("Reports", exact=True).first
    reports.wait_for(state="visible", timeout=15000)
    reports.click()

    option = page.get_by_text("Export Report", exact=True).first
    try:
        option.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeoutError as error:
        save_debug(page, account_name, "export_report_menu_not_found")
        raise RuntimeError("Export Report was not visible in the Reports menu.") from error
    option.click()

    page.get_by_text("Export Recharges", exact=True).wait_for(
        state="visible", timeout=30000
    )
    print("Export Report page opened:", page.url)


def choose_day_period(page):
    day_button = page.get_by_role("button", name="Day", exact=True)
    if day_button.count() and day_button.first.is_visible():
        # Selecting Day is safe even when it is already the active period.
        day_button.first.click()
        return
    day_text = page.get_by_text("Day", exact=True)
    if day_text.count() and day_text.first.is_visible():
        day_text.first.click()


def parse_display_date(value):
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%m/%d/%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


MONTH_NUMBERS = {
    "january": 1, "february": 2, "march": 3, "april": 4,
    "may": 5, "june": 6, "july": 7, "august": 8,
    "september": 9, "october": 10, "november": 11, "december": 12,
}
MONTH_LABEL = re.compile(
    r"^(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})$",
    re.I,
)


def visible_calendar_month(page):
    labels = page.get_by_text(MONTH_LABEL)
    for index in range(labels.count()):
        item = labels.nth(index)
        try:
            if item.is_visible():
                match = MONTH_LABEL.fullmatch(item.inner_text().strip())
                if match:
                    return MONTH_NUMBERS[match.group(1).lower()], int(match.group(2)), item
        except Exception:
            pass
    return None


def click_calendar_navigation(page, direction):
    pattern = re.compile(r"previous|prev|next", re.I)
    buttons = page.locator("button:visible")
    for index in range(buttons.count()):
        button = buttons.nth(index)
        try:
            label = " ".join(filter(None, [
                button.get_attribute("aria-label"),
                button.get_attribute("title"),
                button.get_attribute("class"),
                button.locator("svg").get_attribute("class") if button.locator("svg").count() else "",
            ]))
            if direction == "previous" and re.search(r"previous|prev|chevron-left|arrow-left", label, re.I):
                button.click()
                return True
            if direction == "next" and re.search(r"next|chevron-right|arrow-right", label, re.I):
                button.click()
                return True
        except Exception:
            continue
    return False


def choose_calendar_day(page, requested_date, account_name):
    calendar = visible_calendar_month(page)
    if not calendar:
        save_debug(page, account_name, "date_picker_calendar_not_found")
        raise RuntimeError("RealRobo date picker opened, but its month view was not detected.")

    month, year, heading = calendar
    for _ in range(24):
        if (year, month) == (requested_date.year, requested_date.month):
            break
        direction = "previous" if (year, month) > (requested_date.year, requested_date.month) else "next"
        if not click_calendar_navigation(page, direction):
            save_debug(page, account_name, "date_picker_month_navigation_failed")
            raise RuntimeError(f"Could not navigate the date picker to {requested_date.strftime('%B %Y')}.")
        wait(page, 150)
        calendar = visible_calendar_month(page)
        if not calendar:
            raise RuntimeError("The date picker month heading disappeared during navigation.")
        month, year, heading = calendar
    else:
        raise RuntimeError("The requested month is more than 24 months away in the date picker.")

    # Find the calendar grid near its month heading, then choose the day number
    # in the displayed month. Exclude adjacent-month and disabled day buttons.
    container = heading
    for _ in range(7):
        container = container.locator("xpath=..")
        count = container.locator("button:visible").count()
        if 14 <= count <= 60:
            break

    day_buttons = container.locator("button:visible")
    day_text = str(requested_date.day)
    for index in range(day_buttons.count()):
        button = day_buttons.nth(index)
        try:
            if button.inner_text().strip() != day_text or not button.is_enabled():
                continue
            classes = (button.get_attribute("class") or "").lower()
            outside = button.get_attribute("data-outside") == "true" or "outside" in classes
            if outside:
                continue
            button.click()
            wait(page, 250)
            return
        except Exception:
            continue

    save_debug(page, account_name, "requested_calendar_day_not_found")
    raise RuntimeError(f"Date {requested_date.isoformat()} was not selectable in the calendar.")


def select_export_date(page, account_name):
    print("Selecting RealRobo export date:", EXPECTED_DATE)
    choose_day_period(page)

    # The actual RealRobo control is a button inside the DATE label, not an
    # input element. Keep a native-input fallback in case the portal changes.
    date_label = page.get_by_text("Date", exact=True).first
    date_button = date_label.locator("xpath=..").get_by_role("button")
    native = page.locator('input[type="date"]:visible')
    date_control = date_button.first if date_button.count() else native.first if native.count() else None
    if date_control is None:
        save_debug(page, account_name, "export_date_control_not_found")
        raise RuntimeError("Could not identify the RealRobo DATE control.")

    try:
        if date_control.evaluate("el => el.tagName.toLowerCase()") == "input":
            input_type = (date_control.get_attribute("type") or "").lower()
            value = EXPECTED_DATE if input_type == "date" else DISPLAY_DATE
            date_control.fill(value)
            date_control.dispatch_event("input")
            date_control.dispatch_event("change")
        else:
            observed = parse_display_date(date_control.inner_text())
            if observed != REPORT_DATE:
                date_control.click()
                choose_calendar_day(page, REPORT_DATE, account_name)
                page.keyboard.press("Escape")

        wait(page, 250)
        observed_text = date_control.input_value() if date_control.evaluate("el => el.tagName.toLowerCase()") == "input" else date_control.inner_text()
        if parse_display_date(observed_text) != REPORT_DATE:
            raise RuntimeError(f"Date field did not retain the requested date; value is {observed_text!r}.")
    except Exception as error:
        save_debug(page, account_name, "export_date_selection_failed")
        raise RuntimeError(f"Could not select requested date {EXPECTED_DATE}: {error}") from error

    print("Requested export date confirmed:", observed_text)


def download_export(page, account_name):
    # The export panel appears before archived-download buttons in the page;
    # use the first exact Download button to avoid downloading an archive.
    buttons = page.get_by_role("button", name="Download", exact=True)
    visible = []
    for index in range(buttons.count()):
        item = buttons.nth(index)
        try:
            if item.is_visible() and item.is_enabled():
                visible.append(item)
        except Exception:
            continue
    if not visible:
        save_debug(page, account_name, "export_download_button_not_found")
        raise RuntimeError("The Export Recharges Download button was not found.")

    print("Clicking Download for the selected day...")
    with page.expect_download(timeout=120000) as info:
        visible[0].click()
    download = info.value
    failure = download.failure()
    if failure:
        raise RuntimeError(f"Browser reported a download failure: {failure}")

    filename = Path(download.suggested_filename or "RealRobo_Export.csv").name
    folder = account_folder(account_name)
    # <ID name> Export 06-12-2026.csv
    destination = folder / f"{folder.name} Export {date_label(REPORT_DATE)}{Path(filename).suffix or '.csv'}"
    if destination.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        destination = destination.with_name(f"{destination.stem}_{stamp}{destination.suffix}")
    download.save_as(str(destination))
    if not destination.exists() or destination.stat().st_size == 0:
        raise RuntimeError("Downloaded export file is missing or empty.")
    print("Export downloaded:", destination)
    return destination


def process_account(browser, account):
    name = account["name"]
    context = None
    page = None
    try:
        context = browser.new_context(accept_downloads=True)
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)
        configure_location(context)
        page = context.new_page()
        page.bring_to_front()
        minimize_window(page)  # headed Chrome, kept minimized
        login_realrobo(page, account)
        open_export_report(page, name)
        select_export_date(page, name)
        file_path = download_export(page, name)
        return {
            "account": name,
            "status": "SUCCESS",
            "filename": file_path.name,
            "file_path": str(file_path),
            "error": "",
        }
    except Exception as error:
        print(f"\nFAILED: {name}\nReason: {error}")
        if page is not None and not page.is_closed():
            save_debug(page, name, "automation_error")
        return {
            "account": name,
            "status": "FAILED",
            "filename": "",
            "file_path": "",
            "error": str(error),
        }
    finally:
        if context is not None:
            try:
                context.close()
                print("Isolated account context closed; Chrome profile remains open.")
            except Exception as error:
                print("Context cleanup warning:", error)


# =========================================================
# Summary and centralized workbook
# =========================================================
def save_summary(results):
    global SUMMARY_FILE

    def write(path):
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(
                file, fieldnames=["account", "status", "filename", "file_path", "error"]
            )
            writer.writeheader()
            writer.writerows(results)

    try:
        write(SUMMARY_FILE)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        SUMMARY_FILE = SUMMARY_FILE.with_name(
            f"{SUMMARY_FILE.stem}_{stamp}{SUMMARY_FILE.suffix}"
        )
        write(SUMMARY_FILE)
        print("Standard summary is locked; wrote a timestamped copy instead.")
    print("Summary saved:", SUMMARY_FILE)


def parse_number(value):
    text = str(value or "").strip()
    if not text:
        return None
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1].strip()
    text = re.sub(r"(?i)\b(?:INR|RS\.?)\b", "", text)
    text = text.replace("₹", "").replace("\u00a0", "").replace(" ", "").replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
        return None
    try:
        result = float(text) if any(char in text.lower() for char in (".", "e")) else int(text)
        return -result if negative else result
    except (ValueError, OverflowError):
        return None


def export_headers(file_path):
    """Read only the header row and return its row number and column names."""
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        with open(file_path, "r", newline="", encoding="utf-8-sig") as file:
            for row_number, row in enumerate(csv.reader(file), start=1):
                if any(str(value).strip() for value in row):
                    headers = [str(value).strip() for value in row]
                    while headers and not headers[-1]:
                        headers.pop()
                    if headers:
                        return row_number, headers
        raise ValueError("CSV export is empty or has no header row.")

    if suffix in {".xlsx", ".xlsm"}:
        book = load_workbook(file_path, read_only=True, data_only=True)
        try:
            sheet = book.active
            for row_number, row in enumerate(
                sheet.iter_rows(max_row=min(sheet.max_row or 1, 20), values_only=True),
                start=1,
            ):
                if any(value is not None and str(value).strip() for value in row):
                    headers = [str(value).strip() if value is not None else "" for value in row]
                    while headers and not headers[-1]:
                        headers.pop()
                    if headers:
                        return row_number, headers
        finally:
            book.close()
        raise ValueError("Excel export is empty or has no header row.")

    raise ValueError(f"Unsupported export format: {file_path.suffix or 'no extension'}.")


def iter_export_rows(file_path, header_row, headers):
    """Stream rows from CSV/XLSX so large account exports do not fill RAM."""
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        with open(file_path, "r", newline="", encoding="utf-8-sig") as file:
            reader = csv.reader(file)
            for _ in range(header_row):
                next(reader, None)
            for raw_row in reader:
                if any(str(value).strip() for value in raw_row):
                    yield {
                        header: raw_row[index] if index < len(raw_row) else ""
                        for index, header in enumerate(headers)
                    }
        return

    book = load_workbook(file_path, read_only=True, data_only=True)
    try:
        sheet = book.active
        for raw_row in sheet.iter_rows(
            min_row=header_row + 1,
            max_col=len(headers),
            values_only=True,
        ):
            if any(value is not None and str(value).strip() for value in raw_row):
                yield {
                    header: raw_row[index] if index < len(raw_row) else ""
                    for index, header in enumerate(headers)
                }
    finally:
        book.close()


def consolidate(results):
    print("\nConsolidating RealRobo exports...")
    headers = []
    usable_files = []
    for result in results:
        if result["status"] != "SUCCESS":
            continue
        path = Path(result["file_path"])
        try:
            header_row, account_headers = export_headers(path)
            for heading in account_headers:
                if heading not in headers:
                    headers.append(heading)
            usable_files.append((result, path, header_row, account_headers))
        except Exception as error:
            print(f"Could not consolidate {result['account']}: {error}")

    if not headers:
        print("No supported CSV/XLSX export data was available to centralize.")
        return None

    # Streaming output keeps memory usage manageable for large XLSX exports.
    book = Workbook(write_only=True)
    sheet = book.create_sheet("Export Data")
    sheet.title = "Export Data"
    sheet.freeze_panes = "A2"

    # The first output column identifies the login username used for this
    # account. Preserve all original export columns, including Lapu ID.
    remaining_headers = headers
    username_by_account = {
        account["name"]: account["username"] for account in ACCOUNTS
    }
    output_headers = ["ID Name"] + headers
    header_cells = []
    for heading in output_headers:
        cell = WriteOnlyCell(sheet, value=heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        header_cells.append(cell)
    sheet.append(header_cells)

    numeric_identifier_headers = {
        heading for heading in remaining_headers
        if re.search(r"\b(request\s*id|number|txid|txn\s*id|transaction\s*id)\b", heading, re.I)
    }
    # Keep phone/mobile, account and unrelated reference fields as text. For
    # requested numeric IDs, Excel can represent only 15 significant digits;
    # longer identifiers must stay text to avoid irreversible digit changes.
    protected_headers = {
        heading for heading in remaining_headers
        if heading not in numeric_identifier_headers
        and re.search(r"\b(mobile|phone|account|reference|order\s*id)\b", heading, re.I)
    }
    column_widths = [len("ID Name")] + [len(header) for header in remaining_headers]
    total_rows = 1
    skipped_precision = 0
    for result, path, header_row, file_headers in usable_files:
        row_count = 0
        for row in iter_export_rows(path, header_row, file_headers):
            values = [username_by_account.get(result["account"], result["account"])]
            for column_index, heading in enumerate(remaining_headers, start=2):
                value = row.get(heading, "")
                if isinstance(value, str):
                    candidate = parse_number(value)
                    if candidate is not None:
                        digits = re.sub(r"\D", "", value)
                        significant_digits = len(digits.lstrip("0")) or 1
                        # Every numeric ID becomes a number, as asked, including
                        # 19-digit Request IDs: Excel keeps 15 significant digits,
                        # so their last digits show as 0.
                        if heading in numeric_identifier_headers or heading not in protected_headers:
                            value = candidate
                            if significant_digits > 15:
                                skipped_precision += 1  # counted, still converted
                values.append(value)

            cells = []
            for column_index, value in enumerate(values, start=1):
                cell = WriteOnlyCell(sheet, value=value)
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    cell.number_format = "0.00" if isinstance(value, float) else "0"  # no thousands commas
                cells.append(cell)
                column_widths[column_index - 1] = min(
                    max(column_widths[column_index - 1], len(str(value or ""))), 33
                )
            sheet.append(cells)
            row_count += 1
        total_rows += row_count
        print(f"{result['account']}: {row_count:,} rows collected from {path.name}.")

    sheet.auto_filter.ref = f"A1:{get_column_letter(len(output_headers))}{total_rows}"
    for index, width in enumerate(column_widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = min(max(width + 2, 12), 35)

    output = CONSOLIDATED_FILE
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    temporary = output.parent / f".{output.stem}_{stamp}.tmp.xlsx"
    book.save(temporary)
    book.close()
    fix_date_columns(temporary)
    try:
        os.replace(temporary, output)
    except PermissionError:
        output = output.with_name(f"{output.stem}_{stamp}{output.suffix}")
        os.replace(temporary, output)
        print("Central workbook was locked; saved a timestamped copy:", output)
    print("Centralized workbook:", output)
    print("Consolidated data rows:", f"{total_rows - 1:,}")
    if skipped_precision:
        print(
            "Converted IDs longer than 15 digits (Excel shows their last digits as 0):",
            f"{skipped_precision:,}",
        )
    return output


def existing_export_results():
    """Build results from already-downloaded files without opening Chrome."""
    results = []
    supported = {".csv", ".xlsx", ".xlsm"}
    for account in ACCOUNTS:
        name = account["name"]
        folder = WORK_FOLDER / id_folder_name(ACCOUNTS, name)
        candidates = [
            path for path in folder.glob("*")
            if path.is_file()
            and path.suffix.lower() in supported
            and (EXPECTED_DATE in path.name or date_label(REPORT_DATE) in path.name)
        ] if folder.exists() else []
        if candidates:
            newest = max(candidates, key=lambda path: path.stat().st_mtime)
            results.append({
                "account": name,
                "status": "SUCCESS",
                "filename": newest.name,
                "file_path": str(newest),
                "error": "",
            })
        else:
            results.append({
                "account": name,
                "status": "FAILED",
                "filename": "",
                "file_path": "",
                "error": f"No downloaded export file found for {EXPECTED_DATE}.",
            })
    return results


def main():
    parser = argparse.ArgumentParser(description="Download and centralize RealRobo exports.")
    parser.add_argument(
        "--consolidate-existing",
        action="store_true",
        help="Centralize this date's files already in RealRobo_Reports without re-downloading.",
    )
    args = parser.parse_args()

    print("\n" + "=" * 65)
    print("REALROBO EXPORT AUTOMATION")
    print("=" * 65)
    print("Requested date:", EXPECTED_DATE)
    print("Accounts:", len(ACCOUNTS))
    print("Output folder:", BASE_FOLDER)

    if args.consolidate_existing:
        results = existing_export_results()
        save_summary(results)
        output = consolidate(results)
        print("Centralized workbook:", output or "not created")
        print("Summary:", SUMMARY_FILE)
        return

    check_files_root()  # stop now with a clear message if Z: is missing or read-only
    CONSOLIDATED_FILE.parent.mkdir(parents=True, exist_ok=True)  # Z:\1. Reports\<year>\<MM.Month>\<provider>\<d-m-yyyy>

    with sync_playwright() as playwright:
        try:
            browser = playwright.chromium.connect_over_cdp(CHROME_CDP)
        except Exception as error:
            raise RuntimeError(
                "Could not connect to Chrome. Start Chrome with remote debugging on port 9222."
            ) from error

        print("Connected to Chrome through CDP.")
        results = []
        for index, account in enumerate(ACCOUNTS, start=1):
            print(f"\nACCOUNT PROGRESS: {index}/{len(ACCOUNTS)}")
            result = process_account(browser, account)
            results.append(result)
            save_summary(results)
            save_provider_progress(results)

        # Timeouts / Playwright glitches: run those IDs once more before combining.
        retry_failed_once(ACCOUNTS, results, lambda account: process_account(browser, account),
                          ["SUCCESS"], lambda current: (save_summary(current), save_provider_progress(current)), no_login_retry=True)

        output = consolidate(results)
        output = single_id.finish(output, STANDARD_FILE, results)
        succeeded = sum(row["status"] == "SUCCESS" for row in results)
        print("\nFinished: {}/{} accounts downloaded.".format(succeeded, len(results)))
        print("Summary:", SUMMARY_FILE)
        if output:
            print("Centralized workbook:", output)
        print("Chrome session remains open.")


if __name__ == "__main__":
    main()
