
import os
import re
import csv
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from dotenv import load_dotenv
from playwright.sync_api import (
    sync_playwright,
    TimeoutError as PlaywrightTimeoutError
)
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
# 1. CONFIGURATION
# =========================================================

BASE_URL = "https://control.realrobo.in"
LOGIN_URL = f"{BASE_URL}/auth/login"
CHROME_CDP = "http://127.0.0.1:9222"

# Coordinates and accuracy copied from the user's working script.
LATITUDE = 19.1579
LONGITUDE = 72.9935
LOCATION_ACCURACY = 50

MAX_ACCOUNT_SLOTS = 30
REPORT_NAME = "Statistics"

BASE_FOLDER = REPORTS_ROOT / "RealRobo_Reports"
# Only the centralized Statistics workbook is kept. Each ID's own download and the run
# summary are working files in a temporary folder that is removed when the run ends;
# debug files go to the hub's .runtime folder, not the Desktop.
import atexit as _atexit, shutil as _shutil, tempfile as _tempfile  # noqa: E401
WORK_FOLDER = Path(_tempfile.mkdtemp(prefix="realrobo-stat-"))
_atexit.register(_shutil.rmtree, WORK_FOLDER, True)
DEBUG_BASE_FOLDER = Path(__file__).resolve().parents[3] / ".runtime" / "debug" / "RealROBO Statistics"

BASE_FOLDER.mkdir(parents=True, exist_ok=True)
DEBUG_BASE_FOLDER.mkdir(parents=True, exist_ok=True)

SUMMARY_FILE = WORK_FOLDER / "statistics_download_summary.csv"  # working file only


# =========================================================
# 2. LOAD .ENV FIRST
# =========================================================

ENV_FILE = Path(__file__).resolve().parents[1] / ".env"
REQUESTED_DATE_FROM_HUB = os.getenv("RUPEEBIZ_REPORT_DATE")

if not ENV_FILE.exists():
    raise FileNotFoundError(
        f".env file not found: {ENV_FILE}"
    )

# override=True fixes the old environment variable issue.
load_dotenv(ENV_FILE, override=True)

TODAY = datetime.strptime(
    REQUESTED_DATE_FROM_HUB
    or os.getenv("RUPEEBIZ_REPORT_DATE")
    or datetime.now().strftime("%Y-%m-%d"),
    "%Y-%m-%d",
)
EXPECTED_DATE = TODAY.strftime("%Y-%m-%d")
DISPLAY_DATE = TODAY.strftime("%d %b %Y")
DISPLAY_DATE_ALT = TODAY.strftime("%d/%m/%Y")
DISPLAY_DATE_US = TODAY.strftime("%m/%d/%Y")

print("Environment file loaded:", ENV_FILE)


def get_required_value(key):

    value = os.getenv(key)

    if value is None or not value.strip():
        raise RuntimeError(
            f"Missing {key} in your .env file."
        )

    return value.strip()


def validate_pin(pin, variable_name):

    if not re.fullmatch(r"[0-9]{6}", pin):
        raise RuntimeError(
            f"{variable_name} must contain exactly six digits."
        )


# =========================================================
# 3. LOAD CONFIGURED ACCOUNTS
# =========================================================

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

        account_passkey = account_15_pin if number == 15 else shared_pin
        pin_name = "ACCOUNT_15_PASSKEY" if number == 15 and os.getenv("ACCOUNT_15_PASSKEY") else "MROBOTICS_PASSKEY"
        if not account_passkey:
            raise RuntimeError(f"Missing {pin_name} for configured Account_{account_id}.")
        validate_pin(account_passkey, pin_name)

        accounts.append({
            "name": f"Account_{account_id}",
            "username": username,
            "password": password,
            "passkey": account_passkey
        })

    if not accounts:
        raise RuntimeError("No RealRobo accounts are configured. Keep username and password entries for at least one account in .env.")
    if skipped:
        print("Skipped accounts with missing credentials:", ", ".join(skipped))
    return accounts


ACCOUNTS = load_accounts()
ACCOUNTS = single_id.pick(ACCOUNTS)  # only the chosen ID when the hub asks for one

print("Total accounts loaded:", len(ACCOUNTS))
print("PIN configuration: Account 15 separate; all other accounts share the PIN.")


# =========================================================
# 4. GENERAL HELPERS
# =========================================================

def wait(page, milliseconds=1000):
    page.wait_for_timeout(milliseconds)


def get_page_text(page):

    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def account_folders(account_name):

    download_folder = (
        WORK_FOLDER / id_folder_name(ACCOUNTS, account_name) / "Statistics"  # temporary: removed after the run
    )

    debug_folder = (
        DEBUG_BASE_FOLDER / account_name
    )

    download_folder.mkdir(parents=True, exist_ok=True)
    debug_folder.mkdir(parents=True, exist_ok=True)

    return download_folder, debug_folder


def save_debug_text(page, debug_folder, filename):

    try:
        content = (
            f"URL: {page.url}\n\n"
            + get_page_text(page)[:15000]
        )

        destination = debug_folder / filename
        destination.write_text(content, encoding="utf-8")

        print("Diagnostic text saved:", destination)

    except Exception:
        print("Could not save diagnostic text.")


def save_debug_html(page, debug_folder, filename):

    try:
        destination = debug_folder / filename

        destination.write_text(
            page.content(),
            encoding="utf-8"
        )

        print("Diagnostic HTML saved:", destination)

    except Exception:
        print("Could not save diagnostic HTML.")


def check_realrobo_page(page):

    if page.is_closed():
        raise RuntimeError(
            "RealRobo browser tab was closed."
        )

    if "control.realrobo.in" not in page.url:
        raise RuntimeError(
            "Unexpected website navigation."
        )


# =========================================================
# 5. LOCATION
# =========================================================

def configure_location(context):
    """Apply the same configured location as the user's working script."""
    context.grant_permissions(["geolocation"], origin=BASE_URL)
    context.set_geolocation({
        "latitude": LATITUDE,
        "longitude": LONGITUDE,
        "accuracy": LOCATION_ACCURACY,
    })
    print("Configured location applied to isolated account context.")


def reset_realrobo_session(context, page):
    """
    Clear only RealRobo-origin cookies and web storage between accounts.
    Geolocation permission and data for other websites are retained.
    """
    print("Resetting RealRobo session for account switching...")

    try:
        context.clear_cookies(domain="control.realrobo.in")
    except Exception as error:
        print("RealRobo cookie cleanup warning:", error)

    try:
        if page.url.startswith(BASE_URL):
            page.evaluate(
                """() => {
                    try { localStorage.clear(); } catch (e) {}
                    try { sessionStorage.clear(); } catch (e) {}
                }"""
            )
    except Exception:
        pass

    page.goto(BASE_URL, wait_until="domcontentloaded", timeout=60000)

    try:
        page.evaluate(
            """() => {
                try { localStorage.clear(); } catch (e) {}
                try { sessionStorage.clear(); } catch (e) {}
            }"""
        )
    except Exception:
        pass

    print("RealRobo session reset completed.")


# =========================================================
# 6. LOGIN STATE DETECTION
# =========================================================

def detect_login_state(page):

    if page.is_closed():
        return "unknown"

    url = page.url.lower()
    body = get_page_text(page)
    body_lower = body.lower()

    if re.search(r"enter your pin", body, re.I):
        return "pin"

    if re.search(
        r"invalid username|invalid password|incorrect password|"
        r"invalid credentials|account locked|too many attempts|"
        r"incorrect pin|invalid pin",
        body,
        re.I
    ):
        return "error"

    if "/auth/login" in url:
        return "login"

    if (
        "/user/dashboard" in url
        or "/user/reports/" in url
        or (
            "/user/" in url
            and "enter your pin" not in body_lower
        )
    ):
        return "dashboard"

    indicators = [
        "dashboard",
        "reports",
        "live graph",
        "settings"
    ]

    matched = sum(
        1 for item in indicators
        if item in body_lower
    )

    if matched >= 2:
        return "dashboard"

    return "unknown"


def wait_for_login_state(page, timeout_seconds=30):

    for _ in range(timeout_seconds * 2):

        state = detect_login_state(page)

        if state in ("dashboard", "pin", "error"):
            return state

        wait(page, 500)

    return detect_login_state(page)


def wait_for_authenticated_page(page, timeout_seconds=60):

    for attempt in range(timeout_seconds):

        state = detect_login_state(page)

        if state == "dashboard":
            print("Authenticated page detected:", page.url)
            return True

        if state == "error":
            return False

        if attempt % 5 == 0:
            print(
                f"Waiting for authentication: "
                f"{attempt}/{timeout_seconds} seconds"
            )

        wait(page, 1000)

    return False


# =========================================================
# 7. LOGIN AND PIN
# =========================================================

def login_realrobo(page, account, debug_folder):

    print("\nOpening RealRobo login...")
    print("Account:", account["name"])

    page.goto(
        LOGIN_URL,
        wait_until="domcontentloaded",
        timeout=60000
    )

    wait(page, 1500)

    username_field = page.locator(
        'input[placeholder="Enter your username"]'
    ).first

    password_field = page.locator(
        'input[placeholder="Enter your password"]'
    ).first

    username_field.wait_for(
        state="visible",
        timeout=15000
    )

    password_field.wait_for(
        state="visible",
        timeout=15000
    )

    username_field.fill(account["username"])
    password_field.fill(account["password"])

    print("Username and password entered.")

    sign_in_button = page.get_by_role(
        "button",
        name="Sign In",
        exact=True
    )

    sign_in_button.wait_for(
        state="visible",
        timeout=15000
    )

    if sign_in_button.count() != 1:
        raise RuntimeError(
            "Normal Sign In button is not unique."
        )

    sign_in_button.click()

    print("Normal Sign In clicked.")

    state = wait_for_login_state(page, 35)

    if state == "dashboard":
        print("Dashboard opened successfully.")
        return

    if state == "error":

        save_debug_text(
            page, debug_folder, "login_error.txt"
        )

        raise RuntimeError(
            "Website displayed a login error."
        )

    if state == "login":
        raise RuntimeError(
            "Login page remained open."
        )

    if state != "pin":

        save_debug_text(
            page, debug_folder, "login_unknown_state.txt"
        )

        save_debug_html(
            page, debug_folder, "login_unknown_state.html"
        )

        raise RuntimeError(
            "Could not identify authentication screen."
        )

    print("Six-digit PIN screen detected.")

    # Use the PIN belonging to the current account.
    selected_pin = account["passkey"]

    page.keyboard.press("Escape")
    wait(page, 300)

    page.keyboard.type(
        selected_pin,
        delay=300
    )

    wait(page, 500)

    print("Six PIN digits entered.")

    page.keyboard.press("Enter")

    print("PIN submitted. Waiting for authentication...")

    if wait_for_authenticated_page(page, 60):
        print("PIN verification successful.")
        return

    state = detect_login_state(page)

    if state == "error":

        save_debug_text(
            page, debug_folder, "pin_error.txt"
        )

        raise RuntimeError(
            "RealRobo rejected the PIN."
        )

    save_debug_text(
        page, debug_folder, "pin_verification_timeout.txt"
    )

    save_debug_html(
        page, debug_folder, "pin_verification_timeout.html"
    )

    print("Complete verification manually in the browser.")

    input(
        "\nAfter the authenticated page opens, "
        "press ENTER here: "
    )

    if wait_for_authenticated_page(page, 15):
        print("Manual authentication verified.")
        return

    raise RuntimeError(
        "Authentication was not confirmed."
    )


# =========================================================
# 8. OPEN REPORTS > STATISTICS
# =========================================================

def is_statistics_page(page):

    if page.is_closed():
        return False

    body = get_page_text(page).lower()

    return (
        "control.realrobo.in" in page.url
        and "statistics" in body
        and "get the detailed statistics of lapus" in body
    )


def open_statistics_page(page, debug_folder):

    print("\nOpening Reports > Statistics...")

    check_realrobo_page(page)

    if is_statistics_page(page):
        print("Statistics page is already open.")
        return

    reports_menu = page.get_by_text(
        "Reports",
        exact=True
    ).first

    reports_menu.wait_for(
        state="visible",
        timeout=15000
    )

    reports_menu.click()

    wait(page, 1000)

    statistics_options = page.get_by_text(
        "Statistics",
        exact=True
    )

    visible_options = []

    for index in range(statistics_options.count()):

        item = statistics_options.nth(index)

        try:
            if item.is_visible():
                visible_options.append(item)
        except Exception:
            pass

    if not visible_options:

        save_debug_text(
            page,
            debug_folder,
            "statistics_menu_not_found.txt"
        )

        save_debug_html(
            page,
            debug_folder,
            "statistics_menu_not_found.html"
        )

        raise RuntimeError(
            "Statistics option was not found in Reports menu."
        )

    visible_options[-1].click()

    try:

        page.get_by_text(
            "Get the detailed statistics of lapus.",
            exact=True
        ).wait_for(
            state="visible",
            timeout=20000
        )

    except PlaywrightTimeoutError:

        save_debug_text(
            page,
            debug_folder,
            "statistics_navigation_failed.txt"
        )

        save_debug_html(
            page,
            debug_folder,
            "statistics_navigation_failed.html"
        )

        raise RuntimeError(
            "Statistics page did not open successfully."
        )

    wait(page, 1500)

    print("Statistics page opened successfully.")
    print("Current URL:", page.url)


# =========================================================
# 9. SELECT AND VERIFY REQUESTED STATISTICS DATE
# =========================================================

def requested_date_matches(value):
    value = str(value or "").strip()
    accepted = {EXPECTED_DATE, DISPLAY_DATE, DISPLAY_DATE_ALT, DISPLAY_DATE_US}
    if value in accepted:
        return True
    formats = (
        "%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%d/%m/%Y", "%m/%d/%Y",
        "%d-%m-%Y", "%m-%d-%Y", "%Y/%m/%d",
    )
    for date_format in formats:
        try:
            if datetime.strptime(value, date_format).strftime("%Y-%m-%d") == EXPECTED_DATE:
                return True
        except ValueError:
            pass
    return False


def select_statistics_date(page, debug_folder):
    print("\nSelecting Statistics date:", EXPECTED_DATE)
    check_realrobo_page(page)
    if not is_statistics_page(page):
        raise RuntimeError("Statistics page is not open.")

    date_inputs = page.locator('input[type="date"]:visible')
    selected_inputs = [date_inputs.nth(i) for i in range(date_inputs.count())]
    if not selected_inputs:
        visible_inputs = page.locator("input:visible")
        for index in range(visible_inputs.count()):
            item = visible_inputs.nth(index)
            try:
                value = item.input_value()
                placeholder = item.get_attribute("placeholder") or ""
                aria_label = item.get_attribute("aria-label") or ""
                if requested_date_matches(value) or re.search(r"date|from|to", placeholder + " " + aria_label, re.I):
                    selected_inputs.append(item)
            except Exception:
                pass

    if not selected_inputs or len(selected_inputs) > 2:
        save_debug_text(page, debug_folder, "statistics_date_controls_not_found.txt")
        raise RuntimeError(
            "Could not safely identify the Statistics date filter. "
            "The requested date was not exported."
        )

    for item in selected_inputs:
        input_type = (item.get_attribute("type") or "").lower()
        current_value = item.input_value()
        if input_type == "date":
            value_to_fill = EXPECTED_DATE
        elif re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", current_value or ""):
            first, second, _year = map(int, current_value.split("/"))
            value_to_fill = DISPLAY_DATE_ALT if first > 12 else DISPLAY_DATE_US if second > 12 else DISPLAY_DATE_US
        elif current_value and re.search(r"[A-Za-z]", current_value):
            value_to_fill = DISPLAY_DATE
        else:
            value_to_fill = DISPLAY_DATE_US
        item.fill(value_to_fill)

    # Blur the final control so sites that apply filters on change/blur update.
    selected_inputs[-1].press("Tab")
    page.wait_for_timeout(1000)

    apply_buttons = page.get_by_role(
        "button",
        name=re.compile(r"^(apply|apply filter|search|filter)$", re.I),
    )
    for index in range(apply_buttons.count()):
        button = apply_buttons.nth(index)
        try:
            if button.is_visible() and button.is_enabled():
                button.click()
                break
        except Exception:
            pass
    page.wait_for_timeout(1200)
    verify_requested_date(page, debug_folder)


def verify_requested_date(page, debug_folder):
    print("Verifying selected Statistics date...")
    check_realrobo_page(page)
    if not is_statistics_page(page):
        raise RuntimeError("Statistics page is not open.")

    observed_values = []
    date_inputs = page.locator('input[type="date"]:visible')
    for index in range(date_inputs.count()):
        try:
            observed_values.append(date_inputs.nth(index).input_value())
        except Exception:
            pass
    if not observed_values:
        visible_inputs = page.locator("input:visible")
        for index in range(visible_inputs.count()):
            try:
                value = visible_inputs.nth(index).input_value()
                if value and requested_date_matches(value):
                    observed_values.append(value)
            except Exception:
                pass

    if not observed_values or not all(requested_date_matches(value) for value in observed_values):
        save_debug_text(page, debug_folder, "statistics_date_verification_failed.txt")
        save_debug_html(page, debug_folder, "statistics_date_verification_failed.html")
        raise RuntimeError(
            f"Requested Statistics date {EXPECTED_DATE} could not be confirmed. "
            f"Observed date controls: {observed_values!r}. Export was not started."
        )

    print("Requested date verified:", EXPECTED_DATE)
    print("Observed date control(s):", observed_values)


# =========================================================
# 10. EXPORT STATISTICS
# =========================================================

def export_statistics(page, download_folder, debug_folder):

    print("\nExporting Statistics...")

    check_realrobo_page(page)

    if not is_statistics_page(page):
        raise RuntimeError(
            "Cannot export because Statistics page is not open."
        )

    # Verify the date immediately before export.
    verify_requested_date(page, debug_folder)

    export_button = page.get_by_role(
        "button",
        name=re.compile(r"Export", re.I)
    ).first

    export_button.wait_for(
        state="visible",
        timeout=15000
    )

    print("Export button detected.")

    with page.expect_download(timeout=60000) as download_info:
        export_button.click()

    download = download_info.value

    filename = Path(
        download.suggested_filename
    ).name

    if not filename:
        raise RuntimeError(
            "RealRobo did not provide an export filename."
        )

    # <ID name> Statistics 06-12-2026.csv
    destination = download_folder / (
        f"{download_folder.parent.name} Statistics {date_label(TODAY)}{Path(filename).suffix or '.csv'}"
    )

    # Avoid overwriting an existing report.
    if destination.exists():

        timestamp = datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )

        destination = download_folder / (
            f"{destination.stem}_{timestamp}{destination.suffix}"
        )

    download.save_as(str(destination))

    if (
        not destination.exists()
        or destination.stat().st_size == 0
    ):
        raise RuntimeError(
            "Downloaded Statistics report is missing or empty."
        )

    print("\nStatistics export completed successfully.")
    print("Original filename:", filename)
    print("Saved file:", destination)

    print(
        "File size:",
        round(destination.stat().st_size / 1024, 2),
        "KB"
    )


    return destination


def exported_dates(path):
    """The distinct values of the "date" column in RealROBO's exported CSV (empty if no rows)."""
    try:
        with open(path, newline="", encoding="utf-8-sig") as file:
            reader = csv.reader(file)
            header = next(reader, [])
            names = [str(name or "").strip().lower() for name in header]
            if "date" not in names:
                return set()
            column = names.index("date")
            return {row[column].strip() for row in reader if len(row) > column and row[column].strip()}
    except (OSError, UnicodeDecodeError, csv.Error):
        return set()


def wrong_dates(path):
    """Dates in the export that are not the requested date (the portal ignored the filter)."""
    return sorted(value for value in exported_dates(path) if not requested_date_matches(value))


# =========================================================
# 11. PROCESS ONE ACCOUNT
# =========================================================

def process_account(browser, account):

    account_name = account["name"]
    download_folder, debug_folder = account_folders(account_name)

    print("\n")
    print("=" * 65)
    print("PROCESSING:", account_name)
    print("=" * 65)

    context = None
    page = None

    try:
        # Use the working script's isolated context and configured location.
        context = browser.new_context(
            accept_downloads=True,
        )
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)
        configure_location(context)
        page = context.new_page()
        # No bring_to_front(): it would pop the minimized bot Chrome back up.
        minimize_window(page)  # headed Chrome, kept minimized

        login_realrobo(page, account, debug_folder)
        open_statistics_page(page, debug_folder)
        select_statistics_date(page, debug_folder)
        verify_requested_date(page, debug_folder)

        downloaded_file = export_statistics(
            page, download_folder, debug_folder
        )

        # The date box can show the right date while the portal still exports today's
        # data (it had not applied the filter yet). Check the file's own date column,
        # and if it is wrong, set the date again, wait longer and export once more.
        bad = wrong_dates(downloaded_file)
        if bad:
            print(f"Export has {', '.join(bad)} instead of {DISPLAY_DATE}. Setting the date again...")
            downloaded_file.unlink(missing_ok=True)
            try:
                page.reload(wait_until="domcontentloaded", timeout=60000)
            except Exception as reload_error:
                print("Reload did not finish:", reload_error)
            page.wait_for_timeout(3000)
            open_statistics_page(page, debug_folder)
            select_statistics_date(page, debug_folder)
            page.wait_for_timeout(4000)
            downloaded_file = export_statistics(page, download_folder, debug_folder)
            bad = wrong_dates(downloaded_file)
            if bad:
                downloaded_file.unlink(missing_ok=True)
                raise RuntimeError(
                    f"RealROBO exported {', '.join(bad)} data instead of {DISPLAY_DATE}, twice. "
                    "Nothing was saved for this ID."
                )

        print("\nSUCCESS:", account_name)
        return {
            "account": account_name,
            "status": "SUCCESS",
            "filename": downloaded_file.name,
            "file_path": str(downloaded_file),
            "file_size_kb": round(downloaded_file.stat().st_size / 1024, 2),
            "error": ""
        }

    except Exception as error:
        print("\nFAILED:", account_name)
        print("Reason:", str(error))

        try:
            if page is not None and not page.is_closed():
                save_debug_text(page, debug_folder, "automation_error.txt")
                save_debug_html(page, debug_folder, "automation_error.html")
        except Exception as debug_error:
            print("Could not capture account diagnostics:", debug_error)

        return {
            "account": account_name,
            "status": "FAILED",
            "filename": "",
            "file_path": "",
            "file_size_kb": 0,
            "error": str(error)
        }

    finally:
        # Close only this account's isolated context. The user's Chrome stays open.
        try:
            if context is not None:
                context.close()
                print("Isolated account context closed; Chrome profile remains open.")
        except Exception as error:
            print("Could not close isolated account context:", error)


# =========================================================
# 12. SAVE SUMMARY
# =========================================================

def save_summary(results):

    fields = [
        "account",
        "status",
        "filename",
        "file_path",
        "file_size_kb",
        "error"
    ]

    with open(
        SUMMARY_FILE,
        "w",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=fields
        )

        writer.writeheader()
        writer.writerows(results)

    print("\nSummary saved:", SUMMARY_FILE)

# =========================================================
# 13. CONSOLIDATE ALL ACCOUNT CSV REPORTS INTO ONE EXCEL
# =========================================================

CONSOLIDATED_FILE = (
    provider_date_path("realrobo", TODAY) / centralized_name("RealROBO Statistics", TODAY)  # Centralized RealROBO Statistics 06-12-2026.xlsx
)
STANDARD_FILE = CONSOLIDATED_FILE
CONSOLIDATED_FILE = single_id.output_path(STANDARD_FILE)  # single ID: separate file, or merged below


def convert_numeric_text_and_verify(workbook_path):
    """Convert numeric-looking text cells and verify the saved workbook."""
    pattern = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$")
    converted = 0
    skipped_precision = 0

    workbook = load_workbook(workbook_path)
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                value = cell.value.strip()
                if not pattern.fullmatch(value):
                    continue

                digits = re.sub(r"\D", "", value)
                significant_digits = len(digits.lstrip("0")) or 1
                if significant_digits > 15:
                    skipped_precision += 1
                    continue

                try:
                    number = float(value) if any(ch in value.lower() for ch in (".", "e")) else int(value)
                except (ValueError, OverflowError):
                    continue

                cell.value = number
                cell.number_format = "General"
                converted += 1

    workbook.save(workbook_path)
    workbook.close()

    # Reopen the actual saved file and verify numeric-looking text remains.
    check_workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    remaining = []
    for sheet in check_workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and pattern.fullmatch(cell.value.strip()):
                    remaining.append(f"{sheet.title}!{cell.coordinate}")
    check_workbook.close()

    print("Numeric text converted to numbers:", converted)
    if remaining:
        print("Verification warning: numeric-looking text remains in", len(remaining), "cell(s).")
        print("First remaining cells:", ", ".join(remaining[:20]))
    else:
        print("Verification passed: no numeric-looking text remains in the workbook.")
    if skipped_precision:
        print(
            "Left as text to avoid Excel precision loss (more than 15 significant digits):",
            skipped_precision,
        )


def consolidate_reports(results):

    print("\n")
    print("=" * 65)
    print("CONSOLIDATING ALL ACCOUNT STATISTICS CSV REPORTS")
    print("=" * 65)

    all_headers = []
    consolidated_rows = []
    account_summary = []

    # Results are already in Account_01 to Account_15 order.
    for result in results:

        account_name = result["account"]

        if result["status"] != "SUCCESS":
            print(f"Skipping {account_name}: download failed.")

            account_summary.append({
                "account": account_name,
                "status": "DOWNLOAD FAILED",
                "rows": 0,
                "message": result.get("error", "")
            })
            continue

        file_path = Path(result["file_path"])

        if not file_path.exists():
            print(f"Skipping {account_name}: file not found.")

            account_summary.append({
                "account": account_name,
                "status": "FILE MISSING",
                "rows": 0,
                "message": str(file_path)
            })
            continue

        if file_path.suffix.lower() != ".csv":
            print(
                f"Skipping {account_name}: expected a CSV file, "
                f"received {file_path.suffix!r}."
            )

            account_summary.append({
                "account": account_name,
                "status": "UNSUPPORTED FORMAT",
                "rows": 0,
                "message": file_path.name
            })
            continue

        account_rows = []
        account_headers = []

        try:
            print(f"\nReading {account_name}: {file_path}")

            # utf-8-sig handles CSV files with or without a BOM.
            with open(
                file_path,
                "r",
                newline="",
                encoding="utf-8-sig"
            ) as csv_file:

                reader = csv.reader(csv_file)

                header_row = next(reader, None)

                if not header_row:
                    raise ValueError("CSV file is empty.")

                # Remove whitespace around column headings.
                headers = [
                    str(header).strip()
                    for header in header_row
                ]

                # Remove trailing blank header cells.
                while headers and not headers[-1]:
                    headers.pop()

                if not headers:
                    raise ValueError(
                        "No usable column headers were found."
                    )

                account_headers = headers

                for row in reader:

                    # Ignore completely empty rows.
                    if not any(
                        str(value).strip()
                        for value in row
                    ):
                        continue

                    # Match every row to its CSV headers.
                    row_data = {}

                    for index, header in enumerate(headers):

                        row_data[header] = (
                            row[index]
                            if index < len(row)
                            else ""
                        )

                    account_rows.append(row_data)

            # Preserve the first-seen column order.
            for header in account_headers:

                if header not in all_headers:
                    all_headers.append(header)

            # Stack this account's records vertically.
            for row_data in account_rows:

                consolidated_rows.append(
                    (account_name, row_data)
                )

            print(
                f"{account_name}: "
                f"{len(account_rows)} data rows collected."
            )

            account_summary.append({
                "account": account_name,
                "status": "SUCCESS",
                "rows": len(account_rows),
                "message": ""
            })

        except Exception as error:

            print(
                f"Could not consolidate {account_name}: {error}"
            )

            account_summary.append({
                "account": account_name,
                "status": "CONSOLIDATION FAILED",
                "rows": 0,
                "message": str(error)
            })

    if not all_headers:

        print("\nNo valid CSV report data was found.")
        return None

    # =====================================================
    # CREATE ONE CENTRALIZED EXCEL WORKBOOK
    # =====================================================

    output_workbook = Workbook()

    output_sheet = output_workbook.active
    output_sheet.title = "Statistics"

    # First column: the login username (ID Name), same as the Export
    # workbook; the original report columns follow unchanged.
    username_by_account = {
        account["name"]: account["username"] for account in ACCOUNTS
    }
    output_sheet.append(["ID Name"] + all_headers)

    # Append all accounts' records vertically under the original columns.
    for account_name, row_data in consolidated_rows:

        output_sheet.append([username_by_account.get(account_name, account_name)] + [
            row_data.get(header, "")
            for header in all_headers
        ])

    # =====================================================
    # FORMAT EXCEL
    # =====================================================

    for cell in output_sheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    output_sheet.freeze_panes = "A2"
    output_sheet.auto_filter.ref = output_sheet.dimensions

    # Set practical column widths.
    for column_cells in output_sheet.columns:

        column_letter = get_column_letter(
            column_cells[0].column
        )

        max_length = max(
            (
                len(str(cell.value))
                for cell in column_cells
                if cell.value is not None
            ),
            default=12
        )

        output_sheet.column_dimensions[
            column_letter
        ].width = min(
            max(max_length + 2, 12),
            35
        )

    # If the standard workbook is open in Excel, save a timestamped copy.
    output_file = CONSOLIDATED_FILE
    try:
        output_workbook.save(output_file)
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        output_file = CONSOLIDATED_FILE.with_name(
            f"{CONSOLIDATED_FILE.stem}_{timestamp}{CONSOLIDATED_FILE.suffix}"
        )
        output_workbook.save(output_file)
        print("Centralized workbook is locked; saved a new copy instead:", output_file)
    output_workbook.close()

    convert_numeric_text_and_verify(output_file)
    fix_date_columns(output_file)

    # =====================================================
    # DISPLAY CONSOLIDATION SUMMARY
    # =====================================================

    print("\n")
    print("=" * 65)
    print("CENTRALIZED STATISTICS REPORT CREATED")
    print("=" * 65)

    print("Output file:", output_file)

    print(
        "Total consolidated data rows:",
        len(consolidated_rows)
    )

    print("\nACCOUNT-WISE ROW COUNTS")

    for item in account_summary:

        print(
            item["account"],
            "=>",
            item["status"],
            "| Rows:",
            item["rows"]
        )

        if item["message"]:
            print("Message:", item["message"])

    print("\nCentralized Excel file saved successfully.")

    return output_file
# =========================================================
# 14. MAIN
# =========================================================

def main():

    print("\n")
    print("=" * 65)
    print("REALROBO STATISTICS AUTOMATION")
    print("=" * 65)

    print("Report:", REPORT_NAME)
    print("Date:", EXPECTED_DATE)

    check_files_root()  # stop now with a clear message if Z: is missing or read-only
    CONSOLIDATED_FILE.parent.mkdir(parents=True, exist_ok=True)  # Z:\1. Reports\<year>\<MM.Month>\<provider>\<d-m-yyyy>
    print("Total accounts:", len(ACCOUNTS))
    print("Download folder:", BASE_FOLDER)

    print("PIN allocation:")
    print("All configured accounts except Account 15 use the shared PIN.")
    print("Account 15: Separate PIN")

    results = []

    with sync_playwright() as p:

        try:
            browser = p.chromium.connect_over_cdp(
                CHROME_CDP
            )

        except Exception as error:
            raise RuntimeError(
                "Chrome connection failed. Start Chrome with "
                "remote debugging on port 9222."
            ) from error

        print("\nConnected to Chrome through CDP.")

        print("Using isolated contexts with the configured location from your working script.")

        for index, account in enumerate(ACCOUNTS, start=1):
            print(
                f"\nACCOUNT PROGRESS: {index}/{len(ACCOUNTS)}"
            )

            try:
                result = process_account(browser, account)
            except Exception as error:
                # A failure outside the account handler must not stop later accounts.
                print(f"Unexpected failure for {account['name']}: {error}")
                result = {
                    "account": account["name"],
                    "status": "FAILED",
                    "filename": "",
                    "file_path": "",
                    "file_size_kb": 0,
                    "error": str(error),
                }

            results.append(result)

            # Save progress after each account.
            save_summary(results)
            save_provider_progress(results)

        # Timeouts / Playwright glitches: run those IDs once more before combining.
        retry_failed_once(ACCOUNTS, results, lambda account: process_account(browser, account),
                          ["SUCCESS"], lambda current: (save_summary(current), save_provider_progress(current)), no_login_retry=True)

        # Consolidate only after all 15 account attempts are complete.
        consolidated_file = consolidate_reports(results)
        consolidated_file = single_id.finish(consolidated_file, STANDARD_FILE, results)

        print("\n")
        print("=" * 65)
        print("ALL ACCOUNT PROCESSING FINISHED")
        print("=" * 65)

        successful = sum(
            1 for item in results
            if item["status"] == "SUCCESS"
        )

        failed = sum(
            1 for item in results
            if item["status"] == "FAILED"
        )

        print("Total accounts:", len(results))
        print("Successful downloads:", successful)
        print("Failed downloads:", failed)

        print("\nACCOUNT-WISE DOWNLOAD RESULTS")

        for item in results:
            print(
                item["account"],
                "=>",
                item["status"]
            )

            if item["status"] == "FAILED":
                print("Reason:", item["error"])

        print("\nDownload summary:", SUMMARY_FILE)

        if consolidated_file:
            print("Centralized Excel:", consolidated_file)
        else:
            print("Centralized Excel was not created.")

        print("Chrome session remains open.")
        print("=" * 65)


# =========================================================
# 15. RUN
# =========================================================

if __name__ == "__main__":
    main()
