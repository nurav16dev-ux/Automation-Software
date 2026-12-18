

import os

import re

import csv

import io

import zipfile

from pathlib import Path

from datetime import datetime

from html.parser import HTMLParser

from dotenv import load_dotenv

from openpyxl import Workbook, load_workbook

from openpyxl.styles import Font, PatternFill, Alignment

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
from provider_folders import check_files_root, provider_date_path  # Z:\1. Reports\<year>\<MM.Month>\mrobo\<d-m-yyyy>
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

BASE_URL = "https://mrobotics.in/"

CHROME_CDP = "http://127.0.0.1:9222"

# Same configured location used by the working RealRobo script.
LATITUDE = 19.1579
LONGITUDE = 72.9935
LOCATION_ACCURACY = 50

MAX_ACCOUNT_SLOTS = 30

BASE_FOLDER = REPORTS_ROOT / "MRobotics_Reports"

# Only the centralized Statistics workbook is kept. Each ID's own download and the run
# summary are working files in a temporary folder that is removed when the run ends;
# debug screenshots go to the hub's .runtime folder, not the Desktop.
import atexit as _atexit, shutil as _shutil, tempfile as _tempfile  # noqa: E401
WORK_FOLDER = Path(_tempfile.mkdtemp(prefix="mrobo-stat-"))
_atexit.register(_shutil.rmtree, WORK_FOLDER, True)
DEBUG_FOLDER = Path(__file__).resolve().parents[3] / ".runtime" / "debug" / "MROBO Statistics"

BASE_FOLDER.mkdir(parents=True, exist_ok=True)

DEBUG_FOLDER.mkdir(parents=True, exist_ok=True)

CONSOLIDATED_FILE = (

    BASE_FOLDER / "MRobotics_Statistics_Centralized.xlsx"

)

SUMMARY_FILE = WORK_FOLDER / "mrobotics_download_summary.csv"  # working file only

ENV_FILE = Path(__file__).resolve().parents[1] / ".env"

REQUESTED_DATE_FROM_HUB = os.getenv("RUPEEBIZ_REPORT_DATE")

load_dotenv(ENV_FILE, override=True)

REPORT_DATE = datetime.strptime(
    REQUESTED_DATE_FROM_HUB
    or os.getenv("RUPEEBIZ_REPORT_DATE")
    or datetime.now().strftime("%Y-%m-%d"),
    "%Y-%m-%d",
).date()
# Named after the date you asked for: Centralized Statistics 06-12-2026.xlsx
CONSOLIDATED_FILE = provider_date_path("mrobo", REPORT_DATE) / centralized_name("MROBO Statistics", REPORT_DATE)  # on Z:

LOGIN_TIMEOUT = 180000

# =========================================================

# 2. LOAD ACCOUNT CREDENTIALS

# =========================================================

def load_accounts():

    accounts = []

    for number in range(1, MAX_ACCOUNT_SLOTS + 1):

        account_id = f"{number:02d}"

        username = (os.getenv(

            f"MROBOTICS_{account_id}_USERNAME"

        ) or "").strip()

        password = (os.getenv(

            f"MROBOTICS_{account_id}_PASSWORD"

        ) or "").strip()

        if not username and not password:
            continue
        if not username or not password:

            raise RuntimeError(

                f"Account_{account_id} needs both a username and password. "

                "Check your .env file."

            )

        accounts.append({

            "name": f"Account_{account_id}",

            "username": username,

            "password": password

        })

    if not accounts:
        raise RuntimeError("No MROBO accounts are configured in the .env file.")
    return accounts

ACCOUNTS = load_accounts()
ACCOUNTS = single_id.pick(ACCOUNTS)  # only the chosen ID when the hub asks for one
STANDARD_FILE = CONSOLIDATED_FILE
CONSOLIDATED_FILE = single_id.output_path(STANDARD_FILE)  # single ID: separate file, or merged below

# =========================================================

# 3. GENERAL HELPERS

# =========================================================

def is_visible(locator):

    try:

        return (

            locator.count() > 0

            and locator.first.is_visible()

        )

    except Exception:

        return False

def save_debug(page, account_name, filename):

    folder = DEBUG_FOLDER / account_name

    folder.mkdir(parents=True, exist_ok=True)

    try:

        page.screenshot(

            path=str(folder / f"{filename}.png"),

            full_page=True

        )

        (folder / f"{filename}.html").write_text(

            page.content(),

            encoding="utf-8"

        )

        print("Debug files saved:", folder)

    except Exception as error:

        print("Could not save debug files:", error)

def account_download_folder(account_name):

    folder = WORK_FOLDER / id_folder_name(ACCOUNTS, account_name)  # temporary: removed after the run

    folder.mkdir(parents=True, exist_ok=True)

    return folder


def is_total_row(row):

    return any(
        str(value or "").strip().casefold() in {"total", "grand total"}
        for value in row
    )

# =========================================================

# 4. LOCATION PERMISSION

# =========================================================

def configure_location(context, account_name):

    print("\nConfiguring location permission...")

    try:

        context.grant_permissions(

            ["geolocation"],

            origin="https://mrobotics.in"

        )

        context.set_geolocation({
            "latitude": LATITUDE,
            "longitude": LONGITUDE,
            "accuracy": LOCATION_ACCURACY
        })

        print("Location permission granted and configured location applied.")

    except Exception as error:

        raise RuntimeError(
            "Could not configure geolocation for M-Robotics. "
            "Check the Chrome CDP connection and Playwright version."
        ) from error

def handle_location_screen(page, account_name):
    """
    Ask the site's own location helper to complete its normal verification,
    then wait until the page wrapper is unlocked.
    """
    print("Checking M-Robotics location verification...")

    try:
        page.evaluate("""
            async () => {
                if (window.MRBrowserLocation &&
                    typeof window.MRBrowserLocation.ensure === "function") {
                    await window.MRBrowserLocation.ensure();
                }
            }
        """)
    except Exception as error:
        # The site's DOMContentLoaded handler may already be running ensure().
        print("Location helper note:", error)

    try:
        page.wait_for_function("""
            () => {
                const body = document.body;
                if (!body) return false;

                const required =
                    body.dataset.mrLocationRequired === "true";

                const wrapper =
                    document.querySelector("body > .hk-wrapper");

                const wrapperLocked = !!(
                    wrapper &&
                    (
                        wrapper.hasAttribute("inert") ||
                        wrapper.inert ||
                        wrapper.classList.contains("mr-location-locked")
                    )
                );

                return !required && !wrapperLocked;
            }
        """, timeout=45000, polling=500)
    except PlaywrightTimeoutError:
        save_debug(page, account_name, "location_not_unlocked")
        status = page.evaluate("""
            () => ({
                required: document.body?.dataset?.mrLocationRequired ?? null,
                wrapperInert: !!document.querySelector("body > .hk-wrapper")?.inert,
                wrapperClass: document.querySelector("body > .hk-wrapper")?.className ?? "",
                locationText: document.body?.innerText?.slice(0, 1200) ?? ""
            })
        """)
        raise RuntimeError(
            "M-Robotics did not unlock the login page after location "
            f"verification. Browser state: {status}"
        )

    print("M-Robotics location accepted; page is unlocked.")

    # Diagnostic only: use the same low-accuracy setting as the website.
    try:
        result = page.evaluate("""
            () => new Promise(resolve => {
                if (!navigator.geolocation) {
                    resolve({success: false, error: "Geolocation API unavailable"});
                    return;
                }
                navigator.geolocation.getCurrentPosition(
                    position => resolve({
                        success: true,
                        accuracy: position.coords.accuracy
                    }),
                    error => resolve({
                        success: false,
                        code: error.code,
                        error: error.message
                    }),
                    {
                        enableHighAccuracy: false,
                        timeout: 20000,
                        maximumAge: 0
                    }
                );
            })
        """)
        if result.get("success"):
            print("Browser geolocation confirmed.")
        else:
            print("Additional geolocation diagnostic:", result)
    except Exception as error:
        print("Geolocation diagnostic warning:", error)


# =========================================================

# 5. LOGIN FIELD DETECTION

# =========================================================

def get_login_fields(page):
    username_candidates = [
        page.locator('input[name="username"]'),
        page.locator('input[name="email"]'),
        page.locator('input[placeholder*="username" i]'),
        page.locator('input[placeholder*="email" i]'),
        page.locator('input[type="email"]'),
        page.locator('input[type="text"]')
    ]

    password_candidates = [
        page.locator('input[name="password"]'),
        page.locator('input[placeholder*="password" i]'),
        page.locator('input[type="password"]')
    ]

    username_field = None
    password_field = None

    for locator in username_candidates:
        if is_visible(locator):
            username_field = locator.first
            break

    for locator in password_candidates:
        if is_visible(locator):
            password_field = locator.first
            break

    return username_field, password_field


def wait_for_login_fields(page, account_name, timeout=45000):
    """Wait for the real login inputs to exist and become interactable."""
    page.wait_for_function("""
        () => {
            const username =
                document.querySelector('input[name="username"]') ||
                document.querySelector('input[name="email"]') ||
                document.querySelector('input[type="email"]') ||
                document.querySelector('input[type="text"]');

            const password =
                document.querySelector('input[name="password"]') ||
                document.querySelector('input[type="password"]');

            if (!username || !password) return false;

            const isUsable = element => {
                const style = window.getComputedStyle(element);
                const visible =
                    style.visibility !== "hidden" &&
                    style.display !== "none" &&
                    element.getClientRects().length > 0;

                const wrapper =
                    element.closest(".hk-wrapper");

                const inert =
                    element.closest("[inert]") ||
                    (wrapper && (
                        wrapper.inert ||
                        wrapper.hasAttribute("inert") ||
                        wrapper.classList.contains("mr-location-locked")
                    ));

                return visible && !inert &&
                    !element.disabled &&
                    !element.readOnly;
            };

            return isUsable(username) && isUsable(password);
        }
    """, timeout=timeout, polling=500)

    username_field, password_field = get_login_fields(page)

    if not username_field or not password_field:
        save_debug(page, account_name, "login_fields_not_interactable")
        raise RuntimeError(
            "Login fields were not available after location verification."
        )

    return username_field, password_field


# =========================================================

# 6. AUTOMATIC LOGIN - NO ENTER PROMPT

# =========================================================

def login(page, account):
    account_name = account["name"]

    print("\\nOpening M-Robotics...")
    print("Logging in:", account_name)

    page.goto(
        BASE_URL,
        wait_until="domcontentloaded",
        timeout=60000
    )

    # Let the website's DOMContentLoaded location handler initialize.
    page.wait_for_timeout(1000)
    handle_location_screen(page, account_name)

    username_field, password_field = wait_for_login_fields(
        page,
        account_name,
        timeout=45000
    )

    username_field.fill(account["username"])
    password_field.fill(account["password"])
    print("Username and password entered.")

    login_buttons = [
        page.get_by_role(
            "button",
            name=re.compile("login|sign in|submit", re.I)
        ),
        page.locator('button[type="submit"]'),
        page.locator('input[type="submit"]')
    ]

    clicked = False
    for button in login_buttons:
        if is_visible(button):
            button.first.click()
            clicked = True
            break

    if not clicked:
        save_debug(page, account_name, "login_button_not_found")
        raise RuntimeError("Login button not found.")

    print("Login submitted.")
    print("Automatically waiting for dashboard...")

    try:
        page.wait_for_url(
            re.compile(r".*/user/dashboard(?:\\?.*)?$"),
            timeout=LOGIN_TIMEOUT
        )
        page.wait_for_load_state(
            "domcontentloaded",
            timeout=30000
        )
        print("Dashboard detected successfully.")
    except PlaywrightTimeoutError:
        save_debug(
            page,
            account_name,
            "login_verification_timeout"
        )
        raise RuntimeError(
            f"{account_name}: Dashboard not reached within "
            f"{LOGIN_TIMEOUT // 1000} seconds. "
            "The website may require OTP, CAPTCHA, or additional verification."
        )

    print("Login completed:", account_name)
    print("Current URL:", page.url)


# =========================================================

# 7. OPEN REPORTS > STATS

# =========================================================

def open_stats(page, account_name):

    print("\nOpening Reports...")

    reports = page.get_by_text(

        "Reports",

        exact=True

    )

    if not is_visible(reports):

        save_debug(

            page,

            account_name,

            "reports_not_found"

        )

        raise RuntimeError("Reports menu not found.")

    reports.first.click()

    page.wait_for_timeout(1000)

    print("Opening Stats...")

    stats_candidates = [

        page.get_by_text("Stats", exact=True),

        page.get_by_text("Statistics", exact=True),

        page.get_by_role(

            "link",

            name=re.compile(r"stats|statistics", re.I)

        )

    ]

    for locator in stats_candidates:

        if is_visible(locator):

            locator.first.click()

            page.wait_for_timeout(3000)

            print("Stats page opened:", page.url)

            return

    save_debug(

        page,

        account_name,

        "stats_option_not_found"

    )

    raise RuntimeError("Stats option not found.")

# =========================================================

# 8. SELECT FIRST AVAILABLE DATE

# =========================================================

def parse_report_date(value, slash_order=None):
    """Parse a date shown in a MROBO date option without guessing ambiguously."""
    text = str(value or "").strip()
    candidates = re.findall(
        r"\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4}|"
        r"\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}",
        text,
    ) or [text]
    formats = (
        "%Y-%m-%d", "%Y/%m/%d", "%d %b %Y", "%d %B %Y",
        "%b %d %Y", "%b %d, %Y", "%B %d %Y", "%B %d, %Y",
    )
    for candidate in candidates:
        for date_format in formats:
            try:
                return datetime.strptime(candidate, date_format).date()
            except ValueError:
                pass

        numeric = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", candidate)
        if numeric:
            first, second, year = map(int, numeric.groups())
            if first > 12:
                date_format = "%d/%m/%Y" if "/" in candidate else "%d-%m-%Y"
            elif second > 12:
                date_format = "%m/%d/%Y" if "/" in candidate else "%m-%d-%Y"
            elif slash_order == "dmy":
                date_format = "%d/%m/%Y" if "/" in candidate else "%d-%m-%Y"
            elif slash_order == "mdy":
                date_format = "%m/%d/%Y" if "/" in candidate else "%m-%d-%Y"
            else:
                continue
            try:
                return datetime.strptime(candidate, date_format).date()
            except ValueError:
                pass
    return None


def detect_slash_date_order(values):
    for value in values:
        match = re.search(r"(?<!\d)(\d{1,2})[/-](\d{1,2})[/-]\d{4}(?!\d)", str(value or ""))
        if match:
            first, second = map(int, match.groups())
            if first > 12:
                return "dmy"
            if second > 12:
                return "mdy"
    return None


def select_requested_date(page, account_name, requested_date):
    print("\nSelecting requested statistics date:", requested_date.isoformat())
    selects = page.locator("select:visible")
    for index in range(selects.count()):
        select = selects.nth(index)
        try:
            options = select.locator("option")
            available = []
            raw_dates = []
            for option_index in range(options.count()):
                option = options.nth(option_index)
                value = option.get_attribute("value")
                text = option.inner_text().strip()
                if value and text and option.get_attribute("disabled") is None:
                    available.append({"value": value, "text": text})
                    raw_dates.extend((value, text))
            # MROBO's Statistics selector uses DD-MM-YYYY (for example,
            # 04-12-2026). When both first fields are <= 12, infer that known
            # page format instead of treating the date as ambiguous.
            slash_order = detect_slash_date_order(raw_dates) or "dmy"
            for item in available:
                if any(
                    parse_report_date(raw, slash_order) == requested_date
                    for raw in (item["value"], item["text"])
                ):
                    select.select_option(value=item["value"])
                    page.wait_for_timeout(1500)
                    print("Selected requested date:", item["text"])
                    return
        except Exception:
            continue

    dropdown_candidates = [
        page.get_by_text("Date", exact=True),
        page.get_by_text("Date Range", exact=True),
        page.get_by_text("Select Date", exact=True),
    ]
    for locator in dropdown_candidates:
        if not is_visible(locator):
            continue
        try:
            locator.first.click()
            page.wait_for_timeout(500)
        except Exception:
            continue

        option_candidates = [
            page.get_by_role("option"),
            page.locator('[role="option"]:visible'),
            page.locator("li:visible"),
        ]
        visible_options = []
        for options in option_candidates:
            try:
                for index in range(options.count()):
                    option = options.nth(index)
                    if option.is_visible():
                        visible_options.append(option)
            except Exception:
                pass
        labels = [option.inner_text().strip() for option in visible_options]
        slash_order = detect_slash_date_order(labels) or "dmy"
        for option, label in zip(visible_options, labels):
            if label and parse_report_date(label, slash_order) == requested_date:
                option.click()
                page.wait_for_timeout(1500)
                print("Selected requested date:", label)
                return

    save_debug(page, account_name, "requested_date_not_found")
    raise RuntimeError(
        f"MROBO does not show a Statistics date matching {requested_date.isoformat()}. "
        "The requested date was not selected and no report was exported."
    )

# =========================================================

# 9. EXPORT REPORT

# =========================================================

def export_report(page, account_name):

    print("\nLooking for Export button...")

    export_button = page.get_by_role(

        "button",

        name=re.compile(r"export", re.I)

    )

    if not is_visible(export_button):

        export_button = page.get_by_text(

            re.compile(r"^export$", re.I)

        )

    if not is_visible(export_button):

        save_debug(

            page,

            account_name,

            "export_button_not_found"

        )

        raise RuntimeError("Export button not found.")

    print("Export button found.")

    with page.expect_download(timeout=90000) as download_info:

        export_button.first.click()

    download = download_info.value

    original_name = Path(

        download.suggested_filename

    ).name

    if not original_name:

        original_name = "MRobotics_Stats_Report.xls"

    folder = account_download_folder(account_name)

    # <ID name> Statistics 06-12-2026.xls
    destination = folder / f"{folder.name} Statistics {date_label(REPORT_DATE)}{Path(original_name).suffix or '.xls'}"

    if destination.exists():

        timestamp = datetime.now().strftime(

            "%Y%m%d_%H%M%S"

        )

        destination = folder / (

            f"{destination.stem}_{timestamp}{destination.suffix}"

        )

    download.save_as(str(destination))

    if not destination.exists() or destination.stat().st_size == 0:

        raise RuntimeError(

            "Downloaded report is missing or empty."

        )

    print("\nREPORT DOWNLOADED SUCCESSFULLY")

    print("Account:", account_name)

    print("Saved:", destination)


    return destination

# =========================================================

# 10. PROCESS ONE ACCOUNT

# =========================================================

def reset_mrobotics_session(context, page, account_name):
    """
    Clear only M-Robotics site state between accounts. The Chrome context,
    browser profile, and geolocation permission remain open.
    """
    print("Resetting M-Robotics session for the next account...")

    if page and not page.is_closed():
        try:
            if "mrobotics.in" in page.url:
                page.evaluate("""
                    () => {
                        try { localStorage.clear(); } catch (_) {}
                        try { sessionStorage.clear(); } catch (_) {}
                    }
                """)
        except Exception as error:
            print("Site storage cleanup note:", error)

    try:
        # Keep other websites' cookies and all Chrome permissions intact.
        context.clear_cookies(domain="mrobotics.in")
    except TypeError:
        # Compatibility fallback for older Playwright versions.
        print(
            "This Playwright version does not support domain-filtered "
            "cookie cleanup. Please update Playwright before running "
            "multiple accounts: python -m pip install -U playwright"
        )
        raise
    except Exception as error:
        print("M-Robotics cookie cleanup note:", error)


def process_account(context, account):
    account_name = account["name"]

    print("\\n")
    print("=" * 65)
    print("PROCESSING:", account_name)
    print("=" * 65)

    page = None

    try:
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)

        configure_location(context, account_name)

        # Reuse the existing Chrome profile/context connected over CDP.
        page = context.new_page()
        minimize_window(page)  # headed Chrome, kept minimized

        login(page, account)
        open_stats(page, account_name)
        select_requested_date(page, account_name, REPORT_DATE)

        downloaded_file = export_report(
            page,
            account_name
        )

        return {
            "account": account_name,
            "status": "SUCCESS",
            "file_path": str(downloaded_file),
            "filename": downloaded_file.name,
            "error": ""
        }

    except Exception as error:
        print("\\nFAILED:", account_name)
        print("Reason:", error)

        if page and not page.is_closed():
            save_debug(
                page,
                account_name,
                "automation_error"
            )

        return {
            "account": account_name,
            "status": "FAILED",
            "file_path": "",
            "filename": "",
            "error": str(error)
        }

    finally:
        # Clear this site's login state, but do not close the shared context.
        try:
            reset_mrobotics_session(context, page, account_name)
        except Exception as cleanup_error:
            print("Session cleanup warning:", cleanup_error)

        if page and not page.is_closed():
            try:
                page.close()
            except Exception:
                pass


# =========================================================

# 11. SAVE DOWNLOAD SUMMARY

# =========================================================

def save_summary(results):
    global SUMMARY_FILE

    def write_summary(destination):
        with open(destination, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(
                file,
                fieldnames=["account", "status", "file_path", "filename", "error"],
            )
            writer.writeheader()
            writer.writerows(results)

    try:
        write_summary(SUMMARY_FILE)
    except PermissionError:
        # Excel may keep the standard CSV locked. Continue the account loop
        # and write progress to a timestamped summary file instead.
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        SUMMARY_FILE = SUMMARY_FILE.with_name(
            f"{SUMMARY_FILE.stem}_{stamp}{SUMMARY_FILE.suffix}"
        )
        write_summary(SUMMARY_FILE)
        print("Standard summary is open or locked; using a timestamped copy.")

    print("\nDownload summary saved:", SUMMARY_FILE)

# =========================================================

# 12. HTML TABLE PARSER

# =========================================================

class TableParser(HTMLParser):

    def __init__(self):

        super().__init__()

        self.tables = []

        self.current_table = None

        self.current_row = None

        self.current_cell = None

        self.in_cell = False

    def handle_starttag(self, tag, attrs):

        tag = tag.lower()

        if tag == "table":

            if self.current_table is None:

                self.current_table = []

        elif tag == "tr" and self.current_table is not None:

            self.current_row = []

        elif tag in ("td", "th") and self.current_row is not None:

            self.current_cell = []

            self.in_cell = True

    def handle_data(self, data):

        if self.in_cell and self.current_cell is not None:

            self.current_cell.append(data)

    def handle_endtag(self, tag):

        tag = tag.lower()

        if tag in ("td", "th") and self.in_cell:

            value = " ".join(

                "".join(self.current_cell).split()

            )

            self.current_row.append(value)

            self.current_cell = None

            self.in_cell = False

        elif tag == "tr" and self.current_row is not None:

            if any(str(value).strip() for value in self.current_row):

                self.current_table.append(self.current_row)

            self.current_row = None

        elif tag == "table" and self.current_table is not None:

            if self.current_table:

                self.tables.append(self.current_table)

            self.current_table = None

def clean_rows(rows):

    cleaned = []

    for row in rows:

        values = [

            str(value).strip() if value is not None else ""

            for value in row

        ]

        while values and values[-1] == "":

            values.pop()

        if any(values):

            cleaned.append(values)

    return cleaned

def read_html_table(data):

    text = data.decode(

        "utf-8-sig",

        errors="replace"

    )

    parser = TableParser()

    parser.feed(text)

    if not parser.tables:

        text = data.decode(

            "latin-1",

            errors="replace"

        )

        parser = TableParser()

        parser.feed(text)

    if not parser.tables:

        raise ValueError(

            "No HTML table found in downloaded report."

        )

    table = max(

        parser.tables,

        key=lambda item: (

            len(item),

            max(

                (len(row) for row in item),

                default=0

            )

        )

    )

    return clean_rows(table)

# =========================================================

# 13. READ DOWNLOADED REPORTS

# =========================================================

def read_report(file_path):

    data = file_path.read_bytes()

    if not data:

        raise ValueError("File is empty.")

    # XLSX ZIP format.

    if zipfile.is_zipfile(io.BytesIO(data)):

        workbook = load_workbook(

            io.BytesIO(data),

            read_only=True,

            data_only=True

        )

        try:

            sheet = workbook.active

            rows = [

                list(row)

                for row in sheet.iter_rows(values_only=True)

            ]

        finally:

            workbook.close()

        return clean_rows(rows)

    sample = data[:4096].lstrip().lower()

    # HTML file saved with .xls extension.

    if (

        sample.startswith(b"<!doctype html")

        or sample.startswith(b"<html")

        or b"<table" in sample

        or b"<html" in sample

    ):

        return read_html_table(data)

    # CSV or delimited text.

    decoded = data.decode(

        "utf-8-sig",

        errors="replace"

    )

    if b"," in sample or b";" in sample or b"\t" in sample:

        try:

            dialect = csv.Sniffer().sniff(

                decoded[:4096],

                delimiters=",;\t|"

            )

        except csv.Error:

            dialect = csv.excel

        rows = list(

            csv.reader(

                io.StringIO(decoded),

                dialect

            )

        )

        cleaned = clean_rows(rows)

        if cleaned:

            return cleaned

    # Genuine legacy XLS.

    try:

        import xlrd

        book = xlrd.open_workbook(

            file_contents=data

        )

        sheet = book.sheet_by_index(0)

        rows = []

        for row_index in range(sheet.nrows):

            rows.append(

                sheet.row_values(row_index)

            )

        return clean_rows(rows)

    except ImportError as error:

        raise RuntimeError(

            "This is a genuine XLS file. "

            "Install xlrd with: python -m pip install xlrd"

        ) from error

    except Exception as error:

        raise ValueError(

            "Could not identify/read report format. "

            f"File signature: {data[:30]!r}. "

            f"Reader error: {error}"

        ) from error

# =========================================================

# 14. CENTRALIZE ALL REPORTS

# =========================================================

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

    print("CENTRALIZING ALL M-ROBOTICS REPORTS")

    print("=" * 65)

    all_headers = []

    all_rows = []

    account_summary = []

    for result in results:

        account_name = result["account"]

        if result["status"] != "SUCCESS":

            account_summary.append({

                "account": account_name,

                "status": "DOWNLOAD FAILED",

                "rows": 0

            })

            continue

        file_path = Path(result["file_path"])

        if not file_path.exists():

            account_summary.append({

                "account": account_name,

                "status": "FILE MISSING",

                "rows": 0

            })

            continue

        try:

            print("\nReading:", account_name)

            print("File:", file_path)

            rows = read_report(file_path)

            if not rows:

                raise ValueError(

                    "No data found in report."

                )

            headers = [

                str(value).strip() if value is not None else ""

                for value in rows[0]

            ]

            valid_indexes = [

                index

                for index, header in enumerate(headers)

                if header

            ]

            headers = [

                headers[index]

                for index in valid_indexes

            ]

            if not headers:

                raise ValueError(

                    "Could not identify report headers."

                )

            for header in headers:

                if header not in all_headers:

                    all_headers.append(header)

            row_count = 0

            for row in rows[1:]:

                if is_total_row(row):

                    continue

                row_data = {}

                for index, header in zip(valid_indexes, headers):

                    value = (

                        row[index]

                        if index < len(row)

                        else ""

                    )

                    if value is None:

                        value = ""

                    row_data[header] = value

                if not any(

                    str(value).strip()

                    for value in row_data.values()

                ):

                    continue

                all_rows.append(

                    (account_name, row_data)

                )

                row_count += 1

            account_summary.append({

                "account": account_name,

                "status": "SUCCESS",

                "rows": row_count

            })

            print(

                account_name,

                "=>",

                row_count,

                "rows collected"

            )

        except Exception as error:

            print(

                "Could not consolidate",

                account_name,

                ":",

                error

            )

            account_summary.append({

                "account": account_name,

                "status": "CONSOLIDATION FAILED",

                "rows": 0

            })

    if not all_headers:

        print("\nNo valid report data found.")

        print(

            "Check the downloaded files and Debug folder."

        )

        return None

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Statistics"

    # Original report headers follow the ID Name column.

    # First column: the login username (ID Name), same as the Export workbook.
    username_by_account = {
        account["name"]: account["username"] for account in ACCOUNTS
    }
    sheet.append(["ID Name"] + all_headers)

    for account_name, row_data in all_rows:
        sheet.append([username_by_account.get(account_name, account_name)] + [
            row_data.get(header, "")
            for header in all_headers
        ])

    # Header formatting.

    for cell in sheet[1]:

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

    sheet.freeze_panes = "A2"

    sheet.auto_filter.ref = sheet.dimensions

    # Column widths.

    for column_cells in sheet.columns:

        letter = get_column_letter(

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

        sheet.column_dimensions[letter].width = min(

            max(max_length + 2, 12),

            35

        )

    # If the standard workbook is open in Excel, save a timestamped copy.
    output_file = CONSOLIDATED_FILE
    try:
        workbook.save(output_file)
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        output_file = CONSOLIDATED_FILE.with_name(
            f"{CONSOLIDATED_FILE.stem}_{timestamp}{CONSOLIDATED_FILE.suffix}"
        )
        workbook.save(output_file)
        print("Centralized workbook is locked; saved a new copy instead:", output_file)

    workbook.close()

    convert_numeric_text_and_verify(output_file)
    fix_date_columns(output_file)

    print("\n")

    print("=" * 65)

    print("M-ROBOTICS CENTRALIZED EXCEL CREATED")

    print("=" * 65)

    print("Output:", output_file)

    print("Total data rows:", len(all_rows))

    print("\nACCOUNT-WISE ROW COUNTS")

    for item in account_summary:

        print(

            item["account"],

            "=>",

            item["status"],

            "| Rows:",

            item["rows"]

        )

    print("\nCentralized report saved successfully.")

    return output_file

# =========================================================

# 15. MAIN

# =========================================================

def main():

    print("\n")

    print("=" * 65)

    print("M-ROBOTICS AUTOMATION")

    print("=" * 65)

    print("Website:", BASE_URL)

    print("Total accounts:", len(ACCOUNTS))

    print("Requested report date:", REPORT_DATE.isoformat())

    print("Download folder:", BASE_FOLDER)

    check_files_root()  # stop now with a clear message if Z: is missing or read-only
    CONSOLIDATED_FILE.parent.mkdir(parents=True, exist_ok=True)  # Z:\1. Reports\<year>\<MM.Month>\<provider>\<d-m-yyyy>

    results = []

    with sync_playwright() as playwright:

        try:

            browser = playwright.chromium.connect_over_cdp(

                CHROME_CDP

            )

        except Exception as error:

            raise RuntimeError(

                "Could not connect to Chrome. "

                "Start Chrome with remote debugging on port 9222."

            ) from error

        print("\nConnected to Chrome through CDP.")

        # Reuse the existing Chrome profile/context connected over CDP.
        # configure_location applies the configured location to this context.
        contexts = browser.contexts
        if not contexts:
            raise RuntimeError(
                "Chrome CDP connection has no existing browser context. "
                "Close Chrome and restart it with remote debugging enabled."
            )

        context = contexts[0]
        print("Reusing existing Chrome browser context.")
        configure_location(context, "Shared Chrome session")

        for index, account in enumerate(

            ACCOUNTS,

            start=1

        ):

            print(

                f"\nACCOUNT PROGRESS: "

                f"{index}/{len(ACCOUNTS)}"

            )

            try:
                result = process_account(context, account)
            except Exception as error:
                # An unexpected error for one account must not stop the rest.
                print("Unexpected account failure:", account["name"], error)
                result = {
                    "account": account["name"],
                    "status": "FAILED",
                    "file_path": "",
                    "filename": "",
                    "error": str(error),
                }

            results.append(result)

            save_summary(results)
            save_provider_progress(results)

        # Timeouts / Playwright glitches: run those IDs once more before combining.
        retry_failed_once(ACCOUNTS, results, lambda account: process_account(context, account),
                          ["SUCCESS"], lambda current: (save_summary(current), save_provider_progress(current)), no_login_retry=True)

        # Consolidate reports after all accounts.

        consolidated_file = consolidate_reports(results)
        consolidated_file = single_id.finish(consolidated_file, STANDARD_FILE, results)

        print("\n")

        print("=" * 65)

        print("ALL M-ROBOTICS ACCOUNTS PROCESSED")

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

        print("\nDOWNLOAD RESULTS")

        for item in results:

            print(

                item["account"],

                "=>",

                item["status"]

            )

            if item["error"]:

                print("Reason:", item["error"])

        print("\nSummary:", SUMMARY_FILE)

        if consolidated_file:

            print(

                "Centralized Excel:",

                consolidated_file

            )

        else:

            print(

                "Centralized Excel was not created."

            )

        print("Chrome session remains open.")

        print("=" * 65)

if __name__ == "__main__":

    main()
