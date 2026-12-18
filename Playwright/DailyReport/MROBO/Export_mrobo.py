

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

# Only the centralized workbook stays in MRobotics_Reports: per-ID downloads and the
# summary are working files in a temp folder removed after the run.
import atexit as _atexit, shutil as _shutil, tempfile as _tempfile  # noqa: E401
WORK_FOLDER = Path(_tempfile.mkdtemp(prefix="mrobo-export-"))
_atexit.register(_shutil.rmtree, WORK_FOLDER, True)
DEBUG_FOLDER = Path(__file__).resolve().parents[3] / ".runtime" / "debug" / "MROBO Export"

BASE_FOLDER.mkdir(parents=True, exist_ok=True)

DEBUG_FOLDER.mkdir(parents=True, exist_ok=True)

SUMMARY_FILE = WORK_FOLDER / "mrobotics_export_summary.csv"  # working file only

ENV_FILE = Path(__file__).resolve().parents[1] / ".env"

REQUESTED_DATE_FROM_HUB = os.getenv("RUPEEBIZ_REPORT_DATE")

load_dotenv(ENV_FILE, override=True)

REPORT_DATE = datetime.strptime(
    REQUESTED_DATE_FROM_HUB
    or os.getenv("RUPEEBIZ_REPORT_DATE")
    or datetime.now().strftime("%Y-%m-%d"),
    "%Y-%m-%d",
).date()

CONSOLIDATED_FILE = provider_date_path("mrobo", REPORT_DATE) / centralized_name("MROBO Export", REPORT_DATE)  # Centralized MROBO Export 06-12-2026.xlsx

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

# 7. OPEN REPORTS > EXPORT REPORT

# =========================================================

def open_export_report(page, account_name):
    print("\nOpening Reports > Export Report...")
    reports = page.get_by_text("Reports", exact=True)
    if not is_visible(reports):
        save_debug(page, account_name, "reports_not_found")
        raise RuntimeError("Reports menu not found.")
    reports.first.click()
    page.wait_for_timeout(500)

    option = page.get_by_text("Export Report", exact=True)
    try:
        option.first.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeoutError:
        save_debug(page, account_name, "export_report_option_not_found")
        raise RuntimeError("Export Report option was not visible in Reports.")
    option.first.click()
    try:
        page.wait_for_url(re.compile(r".*/user/export/archive(?:\?.*)?$"), timeout=20000)
    except PlaywrightTimeoutError:
        # Some portal versions update the page without changing the URL.
        pass
    page.get_by_text("Export Recharge Data", exact=True).wait_for(state="visible", timeout=30000)
    print("Export Recharge Data page opened:", page.url)


# Fast path: set the date through the page's own calendar widget in one step
# (instead of opening it and clicking month, year and day one by one).
EXPORT_DATE_JS = r"""
([y, m, d]) => {
  const el = document.querySelector('#exportdate') ||
             [...document.querySelectorAll('input')].find(i => i.offsetParent && (i.type === 'date' || i.type === 'text'));
  if (!el) return null;
  const date = new Date(y, m - 1, d);
  const $ = window.jQuery;
  if (el.type === 'date') {
    el.value = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  } else if ($ && $(el).data('daterangepicker')) {
    const picker = $(el).data('daterangepicker');
    picker.setStartDate(date); picker.setEndDate(date);
    if (picker.updateElement) picker.updateElement();
    $(el).trigger('apply.daterangepicker', picker);
    if (picker.hide) picker.hide();
  } else {
    return null;
  }
  ['input', 'change', 'blur'].forEach(t => el.dispatchEvent(new Event(t, {bubbles: true})));
  if ($) $(el).trigger('change');
  return el.value;
}
"""


def select_export_date_fast(page, requested_date):
    """Returns True when the date was set and confirmed without the calendar clicks."""
    try:
        shown = page.evaluate(EXPORT_DATE_JS, [requested_date.year, requested_date.month, requested_date.day])
    except Exception:
        return False
    if not shown:
        return False
    observed = (requested_date if shown == requested_date.isoformat()
                else parse_report_date(shown, slash_order="mdy"))
    if observed != requested_date or page.locator(".daterangepicker:visible").count():
        return False
    print("Requested export date confirmed:", requested_date.isoformat())
    return True


def select_export_date(page, account_name, requested_date):
    print("Selecting export date:", requested_date.isoformat())
    if select_export_date_fast(page, requested_date):
        return
    date_input = page.locator("#exportdate:visible").first
    if page.locator("#exportdate:visible").count() == 0:
        date_input = page.locator('input[type="date"]:visible').first
    if page.locator("#exportdate:visible").count() == 0 and page.locator('input[type="date"]:visible').count() == 0:
        # The page may render the date field as a text input in some browsers.
        labeled = page.get_by_label("Date", exact=True)
        if is_visible(labeled):
            date_input = labeled.first
        else:
            candidates = page.locator('input[type="text"]:visible')
            if candidates.count() == 0:
                save_debug(page, account_name, "export_date_input_not_found")
                raise RuntimeError("Date field was not found on Export Recharge Data.")
            date_input = candidates.first

    try:
        input_type = (date_input.get_attribute("type") or "").lower()
        value = requested_date.isoformat() if input_type == "date" else requested_date.strftime("%m/%d/%Y")
        date_input.fill(value)
        date_input.dispatch_event("input")
        date_input.dispatch_event("change")
        date_input.dispatch_event("blur")
        page.wait_for_timeout(300)

        # Filling the visible text can leave the calendar widget's internal
        # date at today, so set its month/year and click the requested day.
        if input_type != "date":
            date_input.click()
            calendars = page.locator(".daterangepicker:visible")
            if calendars.count():
                picker = calendars.first
                visible_month_panels = picker.locator(".drp-calendar:visible")
                panel = visible_month_panels.first if visible_month_panels.count() else picker
                month_select = panel.locator("select.monthselect")
                year_select = panel.locator("select.yearselect")
                if month_select.count() and year_select.count():
                    month_select.select_option(str(requested_date.month - 1))
                    year_select.select_option(str(requested_date.year))
                    page.wait_for_timeout(150)
                else:
                    raise RuntimeError("The MROBO calendar month/year controls were not found.")

                day_cells = panel.locator("td.available:not(.off)").filter(
                    has_text=re.compile(rf"^\s*{requested_date.day}\s*$"))
                if day_cells.count() == 0:
                    raise RuntimeError("Requested day was not available in the displayed calendar.")
                target_cell = day_cells.first
                target_cell.click()
                page.wait_for_timeout(250)

        observed_value = date_input.input_value()
        observed_date = (
            requested_date
            if input_type == "date" and observed_value == requested_date.isoformat()
            else parse_report_date(observed_value, slash_order="mdy")
        )
        if observed_date != requested_date:
            raise RuntimeError(f"Date field shows {observed_value!r}, not {requested_date.isoformat()}.")

        # Close the widget after its selected date has been confirmed.
        calendar = page.locator(".daterangepicker:visible")
        if calendar.count():
            apply_button = calendar.get_by_role("button", name=re.compile(r"^apply$", re.I))
            if apply_button.count() and apply_button.first.is_visible():
                apply_button.first.click()
            else:
                page.keyboard.press("Escape")

        # Do not continue until the overlay is gone; otherwise it can steal
        # the next click and the export will time out.
        if page.locator(".daterangepicker:visible").count():
            save_debug(page, account_name, "export_date_picker_still_open")
            raise RuntimeError("The date picker stayed open after selecting the date.")
        print("Requested export date confirmed:", requested_date.isoformat())
    except Exception as error:
        save_debug(page, account_name, "export_date_selection_failed")
        raise RuntimeError(
            f"Could not enter requested export date {requested_date.isoformat()}: {error}"
        ) from error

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
            slash_order = detect_slash_date_order(raw_dates)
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
        slash_order = detect_slash_date_order(labels)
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

# 8. EXPORT THE SELECTED DATE

# =========================================================

def export_report(page, account_name):
    print("Clicking Export for the selected date...")
    buttons = page.get_by_role("button", name="Export", exact=True)
    if not is_visible(buttons):
        save_debug(page, account_name, "export_button_not_found")
        raise RuntimeError("Export button was not found on the Export Data panel.")

    with page.expect_download(timeout=120000) as download_info:
        buttons.first.click()
    download = download_info.value
    failure = download.failure()
    if failure:
        raise RuntimeError(f"Browser reported a download failure: {failure}")

    filename = Path(download.suggested_filename or "MRobotics_Export.xls").name
    folder = account_download_folder(account_name)
    # <ID name> Export 06-12-2026.xls
    destination = folder / f"{folder.name} Export {date_label(REPORT_DATE)}{Path(filename).suffix or '.xls'}"
    if destination.exists():
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        destination = folder / f"{destination.stem}_{stamp}{destination.suffix}"
    download.save_as(str(destination))
    if not destination.exists() or destination.stat().st_size == 0:
        raise RuntimeError("Downloaded export is missing or empty.")
    verify_downloaded_report_date(destination, REPORT_DATE)
    print("Export downloaded:", destination)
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
        open_export_report(page, account_name)
        select_export_date(page, account_name, REPORT_DATE)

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

    def write_to(path):
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(
                file,
                fieldnames=["account", "status", "file_path", "filename", "error"],
            )
            writer.writeheader()
            writer.writerows(results)

    try:
        write_to(SUMMARY_FILE)
    except PermissionError:
        # Excel or another process may have the standard summary open.
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        SUMMARY_FILE = SUMMARY_FILE.with_name(
            f"{SUMMARY_FILE.stem}_{stamp}{SUMMARY_FILE.suffix}"
        )
        write_to(SUMMARY_FILE)
        print("Standard summary is locked; saved a timestamped copy instead.")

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


class ReportDateMismatchError(ValueError):
    pass


def verify_report_rows_date(rows, requested_date):
    if not rows:
        raise ReportDateMismatchError("Downloaded export contains no rows to date-check.")
    headers = [str(value or "").strip().casefold() for value in rows[0]]
    date_column = next(
        (index for index, header in enumerate(headers) if header in {"recharge_date", "rechargedate"}),
        None,
    )
    if date_column is None:
        raise ReportDateMismatchError("Downloaded export has no recharge_date column; requested date cannot be verified.")

    observed_dates = set()
    unreadable = 0
    for row in rows[1:]:
        if not any(str(value or "").strip() for value in row):
            continue
        raw_date = row[date_column] if date_column < len(row) else None
        if isinstance(raw_date, datetime):
            parsed_date = raw_date.date()
        elif hasattr(raw_date, "year") and hasattr(raw_date, "month") and hasattr(raw_date, "day"):
            parsed_date = raw_date
        else:
            parsed_date = parse_report_date(raw_date, slash_order="ymd")
        if parsed_date is None:
            unreadable += 1
        else:
            observed_dates.add(parsed_date)

    if unreadable or observed_dates != {requested_date}:
        dates_text = ", ".join(sorted(value.isoformat() for value in observed_dates)) or "none"
        raise ReportDateMismatchError(
            f"Downloaded rows contain date(s) {dates_text} (unreadable rows: {unreadable}); "
            f"expected only {requested_date.isoformat()}."
        )


def verify_downloaded_report_date(file_path, requested_date):
    verify_report_rows_date(read_report(file_path), requested_date)
    print("Downloaded data date verified:", requested_date.isoformat())

# =========================================================

# 14. CENTRALIZE ALL REPORTS

# =========================================================

def convert_numeric_text_and_verify(workbook_path):
    """Convert numeric and currency-formatted text values to Excel numbers."""
    numeric_pattern = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$")

    def parse_number(value):
        text = str(value or "").strip()
        if not text:
            return None

        negative = text.startswith("(") and text.endswith(")")
        if negative:
            text = text[1:-1].strip()

        text = re.sub(r"(?i)\b(?:INR|RS\.?)\b", "", text)
        text = text.replace("₹", "").replace("\u00a0", "").replace(" ", "")
        text = text.replace(",", "")

        if not numeric_pattern.fullmatch(text):
            return None

        try:
            result = float(text) if any(ch in text.lower() for ch in (".", "e")) else int(text)
            return -result if negative else result
        except (ValueError, OverflowError):
            return None

    converted = 0
    skipped_precision = 0
    identifier_columns_by_sheet = {}

    workbook = load_workbook(workbook_path)
    for sheet in workbook.worksheets:
        identifier_columns = set()
        for cell in sheet[1]:
            heading = str(cell.value or "").strip().lower()
            # Keep account labels/usernames as text. Numeric-looking values in
            # Request ID, Recharge ID, Number, TXID and other data columns are
            # converted below when Excel can represent them without loss.
            # Excel only preserves 15 significant digits, so longer IDs stay
            # text to avoid changing their actual identifier.
            if re.search(
                r"\b(id\s*name|username|account)\b",
                heading,
            ):
                identifier_columns.add(cell.column)
        identifier_columns_by_sheet[sheet.title] = identifier_columns
        for row in sheet.iter_rows():
            for column_index, cell in enumerate(row, start=1):
                if cell.value is None or column_index in identifier_columns:
                    continue
                if not isinstance(cell.value, str):
                    continue
                value = cell.value.strip()
                number = parse_number(value)
                if number is None:
                    continue

                # Every numeric ID becomes a number, as asked, including the
                # 19-digit Request IDs: Excel keeps only 15 significant digits,
                # so their last digits show as 0.
                digits = re.sub(r"\D", "", value)
                if (len(digits.lstrip("0")) or 1) > 15:
                    skipped_precision += 1  # counted, still converted

                cell.value = number
                cell.number_format = "0.00" if isinstance(number, float) else "0"  # no thousands commas
                converted += 1

    workbook.save(workbook_path)
    workbook.close()

    # Reopen the actual saved file and verify numeric-looking text remains.
    check_workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    remaining = []
    for sheet in check_workbook.worksheets:
        identifier_columns = identifier_columns_by_sheet.get(sheet.title, set())
        for row in sheet.iter_rows():
            for column_index, cell in enumerate(row, start=1):
                if (
                    column_index not in identifier_columns
                    and isinstance(cell.value, str)
                    and parse_number(cell.value) is not None
                ):
                    remaining.append(f"{sheet.title}!{cell.coordinate}")
    check_workbook.close()

    print("Numeric text converted to numbers:", converted)
    if remaining:
        print("Verification warning: numeric-looking text remains in", len(remaining), "cell(s).")
        print("First remaining cells:", ", ".join(remaining[:20]))
    else:
        print("Verification passed: eligible numeric text values are stored as numbers.")
    if skipped_precision:
        print(
            "Converted IDs longer than 15 digits (Excel shows their last digits as 0):",
            skipped_precision,
        )


def consolidate_reports(results):

    print("\n")

    print("=" * 65)

    print("CENTRALIZING ALL M-ROBOTICS EXPORTS")

    print("=" * 65)

    all_headers = []

    all_rows = []

    account_summary = []

    date_mismatch_accounts = []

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

            verify_report_rows_date(rows, REPORT_DATE)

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

            if isinstance(error, ReportDateMismatchError):

                date_mismatch_accounts.append(account_name)

    if date_mismatch_accounts:

        print(
            "Refusing to create a centralized workbook because downloaded data "
            "did not match the requested date for:",
            ", ".join(date_mismatch_accounts),
        )

        return None

    if not all_headers:

        print("\nNo valid report data found.")

        print(

            "Check the downloaded files and Debug folder."

        )

        return None

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Export Data"

    # Replace the account label with the login username in the first column.
    # All original report columns remain unchanged after it.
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

    print("M-ROBOTICS CENTRALIZED EXPORT WORKBOOK CREATED")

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

    print("M-ROBOTICS EXPORT AUTOMATION")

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

            result = process_account(

                context,

                account

            )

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
