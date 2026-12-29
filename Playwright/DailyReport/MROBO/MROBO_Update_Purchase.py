

import os

import re

import csv

import io

import zipfile

import argparse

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
import retry_failed  # retry_failed.IN_RETRY: no accept / OK clicks while retrying
from report_paths import REPORTS_ROOT, centralized_name  # dynamic save folder (this PC's Desktop)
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

BASE_FOLDER = REPORTS_ROOT

DEBUG_FOLDER = BASE_FOLDER

CONSOLIDATED_FILE = (

    BASE_FOLDER / "MRobotics_Statistics_Centralized.xlsx"

)

SUMMARY_FILE = BASE_FOLDER / "MROBO_Purchase_Update_Summary.csv"

PURCHASE_OPERATORS = ("Airtel", "Vodafone")
# Operators already clicked per ID in this run: a retry never clicks them again.
CLICKED_THIS_RUN = {}

ENV_FILE = Path(__file__).resolve().parents[1] / ".env"

REQUESTED_DATE_FROM_HUB = os.getenv("RUPEEBIZ_REPORT_DATE")

load_dotenv(ENV_FILE, override=True)

REPORT_DATE = datetime.strptime(
    REQUESTED_DATE_FROM_HUB
    or os.getenv("RUPEEBIZ_REPORT_DATE")
    or datetime.now().strftime("%Y-%m-%d"),
    "%Y-%m-%d",
).date()
# MROBO Purchase Update 08-12-2026.xlsx (no "Centralized" in the name).
CONSOLIDATED_FILE = BASE_FOLDER / centralized_name("MROBO Purchase Update", REPORT_DATE)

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
    # Purchase automation records errors in the single summary CSV.
    print(f"Detailed debug files disabled ({account_name}: {filename}); see {SUMMARY_FILE}.")

def account_download_folder(account_name):
    # Keep any legacy export path inside the one portal output folder.
    return BASE_FOLDER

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

# 7. OPEN REPORTS > PURCHASE REPORT

# =========================================================

def open_purchase_report(page, account_name):
    """Open Reports > Purchase Report after the existing dashboard login."""
    print("\nOpening Reports > Purchase Report...")
    reports = page.get_by_text("Reports", exact=True)
    if not is_visible(reports):
        save_debug(page, account_name, "purchase_reports_menu_not_found")
        raise RuntimeError("Reports menu not found.")
    reports.first.click()
    try:  # go on as soon as the menu item shows, not after a fixed wait
        page.get_by_text("Purchase Report", exact=True).first.wait_for(state="visible", timeout=5000)
    except PlaywrightTimeoutError:
        pass

    candidates = [
        page.get_by_text("Purchase Report", exact=True),
        page.get_by_role("link", name=re.compile(r"purchase\s+report", re.I)),
    ]
    for candidate in candidates:
        if is_visible(candidate):
            candidate.first.click()
            page.wait_for_load_state("domcontentloaded", timeout=30000)
            try:  # ready once the Update Purchase button shows
                page.get_by_role("button", name=re.compile(r"update\s+purchase", re.I)).first.wait_for(
                    state="visible", timeout=10000)
            except PlaywrightTimeoutError:
                page.wait_for_timeout(1200)
            print("Purchase Report opened:", page.url)
            return

    save_debug(page, account_name, "purchase_report_menu_item_not_found")
    raise RuntimeError("Purchase Report option was not found under Reports.")


def _click_visible_ok(page, timeout_ms=1200):
    ok_button = page.get_by_role("button", name=re.compile(r"^\s*ok\s*$", re.I))
    try:
        ok_button.first.wait_for(state="visible", timeout=timeout_ms)
        print("Portal OK button is visible; clicking OK now...")
        ok_button.first.click()
        print("Portal OK button was clicked.")
        return True
    except PlaywrightTimeoutError:
        return False


def update_purchase_operator(page, account_name, operator):
    print(f"Clicking Update Purchase for {account_name}...")
    button = page.get_by_role("button", name=re.compile(r"update\s+purchase", re.I))
    if not is_visible(button):
        button = page.get_by_text(re.compile(r"^\s*update\s+purchase\s*$", re.I))
    if not is_visible(button):
        save_debug(page, account_name, "update_purchase_button_not_found")
        raise RuntimeError("Update Purchase button was not found.")
    button.first.click()
    try:  # the operator menu is open as soon as one of its buttons shows
        page.locator("button.update_purchase_btn").first.wait_for(state="visible", timeout=3000)
    except PlaywrightTimeoutError:
        page.wait_for_timeout(500)

    # The Purchase Report page renders each operator as a button with the
    # update_purchase_btn class. Search those actual menu buttons by exact text;
    # generic page text matching can hit hidden navigation copies instead.
    option_buttons = page.locator("button.update_purchase_btn")
    option = None
    available = []
    for index in range(option_buttons.count()):
        item = option_buttons.nth(index)
        try:
            label = item.inner_text().strip()
            if label:
                available.append(label)
            if label.casefold() == operator.casefold() and item.is_visible():
                option = item
                break
        except Exception:
            continue

    if option is None:
        save_debug(page, account_name, f"{operator.lower()}_option_not_found")
        raise RuntimeError(
            f"{operator} was not available in the Update Purchase menu. "
            f"Visible menu choices found: {available or '(none)'}"
        )

    print(f"Update Purchase menu opened. Clicking {operator}...")

    dialog_seen = {"value": False}
    retrying = retry_failed.IN_RETRY
    def accept_portal_dialog(dialog):
        dialog_seen["value"] = True
        print(f"Portal dialog ({dialog.type}): {dialog.message}")
        if retrying:  # retry pass: never accept a portal prompt
            print("Retry: the portal prompt is closed without accepting it.")
            dialog.dismiss()
        else:
            dialog.accept()
    page.once("dialog", accept_portal_dialog)

    option.click()
    print(f"Clicked {operator}.")
    CLICKED_THIS_RUN.setdefault(account_name, set()).add(operator)
    # MROBO can show a blocking OK prompt. Acknowledge it briefly if present;
    # do not wait for any success/completion popup before the next operator.
    # On the retry pass no OK / accept button is clicked.
    if not dialog_seen["value"] and not retrying:
        _click_visible_ok(page, timeout_ms=500)
    print(f"Finished the {operator} click step; proceeding without waiting for final update confirmation.")


def run_purchase_updates(page, account_name):
    open_purchase_report(page, account_name)
    completed = []
    for operator in PURCHASE_OPERATORS:
        if retry_failed.IN_RETRY and operator in CLICKED_THIS_RUN.get(account_name, set()):
            print(f"Retry: {operator} was already clicked for {account_name}; not clicking it again.")
            completed.append(operator)
            continue
        update_purchase_operator(page, account_name, operator)
        completed.append(operator)
    return completed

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

    destination = folder / original_name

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
    print("\n" + "=" * 65)
    print("PROCESSING:", account_name)
    print("=" * 65)

    page = None
    completed = []
    try:
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)
        configure_location(context, account_name)
        page = context.new_page()
        minimize_window(page)  # headed Chrome, kept minimized

        # Keep the existing location, login, and dashboard flow unchanged.
        login(page, account)
        completed = run_purchase_updates(page, account_name)
        return {
            "account": account_name,
            "status": "CLICKED",
            "operators_completed": ", ".join(completed),
            "error": "",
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
            "operators_completed": ", ".join(completed),
            "error": str(error),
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

# 11. SAVE PURCHASE UPDATE SUMMARY

# =========================================================

def save_summary(results):
    fields = ["account", "status", "operators_completed", "error"]
    summary_path = SUMMARY_FILE

    try:
        with summary_path.open("w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(file, fieldnames=fields)
            writer.writeheader()
            writer.writerows(results)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        summary_path = SUMMARY_FILE.with_name(
            f"{SUMMARY_FILE.stem}_{stamp}{SUMMARY_FILE.suffix}"
        )
        with summary_path.open("w", newline="", encoding="utf-8-sig") as file:
            writer = csv.DictWriter(file, fieldnames=fields)
            writer.writeheader()
            writer.writerows(results)
        print("Standard summary is locked; saved a timestamped copy instead.")

    print("\nPurchase update summary saved:", summary_path)
    return summary_path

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

   # Keep original report headers unchanged.

    sheet.append(all_headers)

    for account_name, row_data in all_rows:
        sheet.append([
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
    parser = argparse.ArgumentParser(description="Update MROBO purchase data for configured accounts.")
    parser.add_argument(
        "--start-account",
        type=int,
        default=1,
        help="Resume from this account number (1-30), for example --start-account 2.",
    )
    args = parser.parse_args()
    if not 1 <= args.start_account <= MAX_ACCOUNT_SLOTS:
        raise SystemExit(
            f"--start-account must be between 1 and {MAX_ACCOUNT_SLOTS}."
        )
    accounts_to_process = [
        account for account in ACCOUNTS
        if int(account["name"].rsplit("_", 1)[1]) >= args.start_account
    ]
    if not accounts_to_process:
        raise SystemExit(
            f"No configured MROBO accounts are at or after Account_{args.start_account:02d}."
        )

    print("\n" + "=" * 65)
    print("M-ROBOTICS PURCHASE UPDATE")
    print("=" * 65)
    print("Website:", BASE_URL)
    print("Total accounts:", len(ACCOUNTS))
    print("Operators per account:", ", ".join(PURCHASE_OPERATORS))
    if args.start_account > 1:
        print(f"Resuming from Account_{args.start_account:02d}; earlier accounts will not be repeated.")
    print("Summary:", SUMMARY_FILE)
    results = []
    with sync_playwright() as playwright:
        try:
            browser = playwright.chromium.connect_over_cdp(CHROME_CDP)
        except Exception as error:
            raise RuntimeError("Could not connect to Chrome. Start Chrome with remote debugging on port 9222.") from error
        print("\nConnected to Chrome through CDP.")
        contexts = browser.contexts
        if not contexts:
            raise RuntimeError("Chrome CDP connection has no existing browser context. Close Chrome and restart it with remote debugging enabled.")
        context = contexts[0]
        print("Reusing existing Chrome browser context.")
        configure_location(context, "Shared Chrome session")
        for index, account in enumerate(accounts_to_process, start=1):
            print(f"\nACCOUNT PROGRESS: {index}/{len(accounts_to_process)} - {account['name']}")
            result = process_account(context, account)
            results.append(result)
            save_provider_progress(results)
            summary_path = save_summary(results)
        # Timeouts / Playwright glitches: run those IDs once more.
        retry_failed_once(accounts_to_process, results, lambda account: process_account(context, account),
                          ["CLICKED"], lambda current: (save_provider_progress(current), save_summary(current)), no_login_retry=True)
        if results:
            summary_path = save_summary(results)
        successful = sum(item["status"] == "CLICKED" for item in results)
        print("\n" + "=" * 65)
        print(f"PURCHASE CLICKS FINISHED: {successful}/{len(results)} attempted accounts completed both click steps.")
        print("Summary:", summary_path if results else SUMMARY_FILE)
        print("Chrome session remains open.")
        print("=" * 65)

if __name__ == "__main__":

    main()
