from __future__ import annotations

import csv
import os
import re
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright
import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))  # shared .env and provider_progress.py live in DailyReport/
from provider_progress import save_provider_progress
from retry_failed import retry_failed_once  # failed IDs run once more after the loop
import single_id  # one ID from the hub: add to the centralized workbook or keep it separate
from report_paths import REPORTS_ROOT  # dynamic save folder (this PC's Desktop)
from excel_dates import fix_date_columns  # portal date text -> real Excel dates (Date filter groups them by year/month)
from report_paths import centralized_name, safe_file_name  # file names: ID name, Centralized <Report> <date>
from provider_folders import check_files_root, provider_date_folder  # Z:\1. Reports\<year>\<MM.Month>\REALROBO\<d-m-yyyy>
try:
    from chrome_window import minimize_window, show_window
except ImportError:  # pragma: no cover - allows importing from tests
    def minimize_window(page):
        return None

    def show_window(page):
        return None

BASE_URL = "https://control.realrobo.in"
LOGIN_URL = f"{BASE_URL}/auth/login"
CHROME_CDP = "http://127.0.0.1:9222"
LATITUDE, LONGITUDE, LOCATION_ACCURACY = 19.1579, 72.9935, 50
MAX_ACCOUNT_SLOTS = 30
DESKTOP = REPORTS_ROOT
OUTPUT_DIR = DESKTOP / "RealRobo_Reports"
ENV_FILE = Path(__file__).resolve().parents[1] / ".env"

# Capture dates before dotenv so the portal's requested range wins over any .env value.
PORTAL_FROM = os.getenv("RUPEEBIZ_REPORT_DATE_FROM", "").strip()
PORTAL_TO = os.getenv("RUPEEBIZ_REPORT_DATE_TO", "").strip()
if not ENV_FILE.is_file():
    raise FileNotFoundError(f"RealRobo .env not found: {ENV_FILE}")
load_dotenv(ENV_FILE, override=True)


def parse_date(value: str, fallback: date) -> date:
    return date.fromisoformat(value) if value else fallback


TODAY = date.today()
DATE_FROM = parse_date(PORTAL_FROM, TODAY)
DATE_TO = parse_date(PORTAL_TO, DATE_FROM)
if DATE_FROM > DATE_TO:
    raise ValueError("From date must be on or before To date.")


def env_value(key: str) -> str:
    return (os.getenv(key) or "").strip()


def load_accounts() -> list[dict[str, str]]:
    accounts = []
    skipped = []
    shared_pin = env_value("MROBOTICS_PASSKEY")
    separate_pin = env_value("ACCOUNT_15_PASSKEY")
    separate_pin = separate_pin or shared_pin  # Account 15 uses the shared PIN unless ACCOUNT_15_PASSKEY is set
    for number in range(1, MAX_ACCOUNT_SLOTS + 1):
        suffix = f"{number:02d}"
        username = env_value(f"ACCOUNT_{suffix}_USERNAME")
        password = env_value(f"ACCOUNT_{suffix}_PASSWORD")
        if not username and not password:
            skipped.append(suffix)
            continue
        if not username or not password:
            accounts.append({"name": f"Account_{suffix}", "username": username,
                             "password": password, "passkey": "", "config_error": "Username or password missing in .env."})
            continue
        pin = separate_pin if number == 15 else shared_pin
        pin_name = "ACCOUNT_15_PASSKEY" if number == 15 and os.getenv("ACCOUNT_15_PASSKEY") else "MROBOTICS_PASSKEY"
        if not pin:
            accounts.append({"name": f"Account_{suffix}", "username": username,
                             "password": password, "passkey": "", "config_error": f"Missing {pin_name} in .env."})
            continue
        if not re.fullmatch(r"\d{6}", pin):
            accounts.append({"name": f"Account_{suffix}", "username": username,
                             "password": password, "passkey": "", "config_error": f"{pin_name} must contain six digits."})
            continue
        accounts.append({"name": f"Account_{suffix}", "username": username,
                         "password": password, "passkey": pin, "config_error": ""})
    if not accounts:
        raise RuntimeError("No RealRobo accounts are configured in .env.")
    print(f"Configured RealRobo accounts: {len(accounts)}")
    if skipped:
        print("Inactive/missing account slots skipped:", ", ".join(skipped))
    return accounts


ACCOUNTS = load_accounts()
ACCOUNTS = single_id.pick(ACCOUNTS)  # only the chosen ID when the hub asks for one


def page_text(page) -> str:
    try:
        return page.locator("body").inner_text(timeout=4000)
    except Exception:
        return ""


def configure_location(context) -> None:
    context.grant_permissions(["geolocation"], origin=BASE_URL)
    context.set_geolocation({"latitude": LATITUDE, "longitude": LONGITUDE, "accuracy": LOCATION_ACCURACY})


def login(page, account: dict[str, str]) -> None:
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
    page.locator('input[placeholder="Enter your username"]').first.fill(account["username"])
    page.locator('input[placeholder="Enter your password"]').first.fill(account["password"])
    page.get_by_role("button", name="Sign In", exact=True).click()

    deadline = datetime.now().timestamp() + 40
    while datetime.now().timestamp() < deadline:
        body = page_text(page)
        if re.search(r"enter your pin", body, re.I):
            page.keyboard.press("Escape")
            page.keyboard.type(account["passkey"], delay=200)
            page.keyboard.press("Enter")
            break
        if "/user/" in page.url and "/auth/login" not in page.url:
            return
        if re.search(r"invalid username|invalid password|invalid pin|incorrect pin|account locked", body, re.I):
            raise RuntimeError("RealRobo displayed a login/PIN error.")
        page.wait_for_timeout(500)
    else:
        raise RuntimeError("RealRobo did not reach the dashboard or PIN screen after login.")

    deadline = datetime.now().timestamp() + 70
    while datetime.now().timestamp() < deadline:
        body = page_text(page)
        if "/user/" in page.url and "/auth/login" not in page.url and not re.search(r"enter your pin", body, re.I):
            return
        if re.search(r"invalid pin|incorrect pin|account locked", body, re.I):
            raise RuntimeError("RealRobo rejected the account PIN.")
        page.wait_for_timeout(700)
    raise RuntimeError("PIN verification did not complete.")


def open_purchase_report(page) -> None:
    page.get_by_text("Reports", exact=True).first.click()
    page.wait_for_timeout(500)
    choices = page.get_by_text("Purchase Report", exact=True)
    visible = [choices.nth(i) for i in range(choices.count()) if choices.nth(i).is_visible()]
    if not visible:
        raise RuntimeError("Reports > Purchase Report was not visible.")
    visible[-1].click()
    page.wait_for_load_state("domcontentloaded", timeout=30000)
    page.get_by_text("Purchase Report", exact=True).first.wait_for(state="visible", timeout=20000)
    page.wait_for_timeout(800)


def input_date_value(locator, target: date) -> str:
    kind = (locator.get_attribute("type") or "").lower()
    placeholder = (locator.get_attribute("placeholder") or "").lower()
    current = locator.input_value()
    if kind == "date":
        return target.isoformat()
    if "yyyy-mm-dd" in placeholder or re.fullmatch(r"\d{4}-\d{2}-\d{2}", current or ""):
        return target.isoformat()
    if "mm/dd" in placeholder or re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", current or ""):
        return target.strftime("%m/%d/%Y")
    return target.strftime("%d/%m/%Y")


def find_date_controls(page):
    from_candidates = page.locator('input[placeholder*="From date" i]:visible')
    to_candidates = page.locator('input[placeholder*="To date" i]:visible')
    if from_candidates.count() == 1 and to_candidates.count() == 1:
        return from_candidates.first, to_candidates.first
    dates = page.locator('input[type="date"]:visible')
    if dates.count() == 2:
        return dates.nth(0), dates.nth(1)
    # Some builds use text inputs with labels in a wrapping <label>, a
    # separate <label for=...>, or a nearby form-control container.
    inputs = page.locator('input:visible:not([type="hidden"])')
    found = {}
    inspected = []
    for i in range(inputs.count()):
        item = inputs.nth(i)
        try:
            metadata = item.evaluate("""el => {
                const labels = [...(el.labels || [])].map(x => x.innerText || x.textContent || '');
                const parent = el.closest('.form-group, .form-control, .form-field, .input-group, label, [class*=date]');
                return {
                    type: el.type || '', name: el.name || '', id: el.id || '',
                    placeholder: el.placeholder || '', aria: el.getAttribute('aria-label') || '',
                    labels: labels.join(' '), nearby: parent ? (parent.innerText || parent.textContent || '').slice(0, 180) : ''
                };
            }""")
        except Exception:
            metadata = {}
        label = " ".join(str(metadata.get(key, "")) for key in ("aria", "name", "id", "placeholder", "labels", "nearby")).lower()
        inspected.append({key: metadata.get(key, "") for key in ("type", "name", "id", "placeholder", "aria", "labels", "nearby")})
        if re.search(r"from(?:\s+date)?", label) and "date" in label:
            found["from"] = item
        elif re.search(r"to(?:\s+date)?", label) and "date" in label:
            found["to"] = item
    if set(found) == {"from", "to"}:
        return found["from"], found["to"]
    # Keep account-specific page evidence so a custom calendar control can be
    # matched precisely if this website build doesn't expose editable inputs.
    diagnostic = Path(__file__).resolve().parents[3] / ".runtime" / "debug" / "RealROBO Purchase" / "Purchase_Date_Controls"
    diagnostic.mkdir(parents=True, exist_ok=True)
    try:
        (diagnostic / "visible_inputs.json").write_text(
            __import__("json").dumps(inspected, indent=2, ensure_ascii=False), encoding="utf-8"
        )
        (diagnostic / "purchase_page.html").write_text(page.content(), encoding="utf-8")
        page.screenshot(path=str(diagnostic / "purchase_page.png"), full_page=True)
    except Exception:
        pass
    raise RuntimeError(
        f"Could not safely identify the Purchase Report From/To date fields "
        f"(date inputs found: {dates.count()}, visible inputs inspected: {inputs.count()}). "
        f"Page diagnostics saved to {diagnostic}."
    )


def _calendar_popup(page):
    for selector in ('[role="dialog"]:visible', '[data-radix-popper-content-wrapper]:visible', '.rdp:visible'):
        candidates = page.locator(selector)
        for index in range(candidates.count() - 1, -1, -1):
            item = candidates.nth(index)
            try:
                if item.is_visible():
                    return item
            except Exception:
                pass
    return page.locator("body")


def _calendar_month(popup) -> tuple[int, int] | None:
    try:
        text = popup.inner_text(timeout=2000)
    except Exception:
        return None
    for match in re.finditer(r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(20\d{2})\b", text, re.I):
        try:
            parsed = datetime.strptime(match.group(0), "%B %Y")
            return parsed.year, parsed.month
        except ValueError:
            continue
    return None


def _calendar_day_button(popup, target: date, anchor_box=None):
    by_data = popup.locator(f'button[data-day="{target.isoformat()}"]:visible')
    if by_data.count():
        return by_data.first
    buttons = popup.locator("button:visible")
    for index in range(buttons.count()):
        button = buttons.nth(index)
        try:
            label = " ".join(filter(None, [button.get_attribute("aria-label"), button.get_attribute("title")]))
            label = re.sub(r"(?<=\d)(st|nd|rd|th)\b", "", label, flags=re.I)
            for fmt in ("%A, %B %d, %Y", "%B %d, %Y", "%A, %b %d, %Y", "%b %d, %Y"):
                try:
                    if datetime.strptime(label.strip(), fmt).date() == target:
                        return button
                except ValueError:
                    pass
        except Exception:
            pass
    # The site's calendar buttons expose only the day number as visible text,
    # with no date-specific aria-label or data-day attribute. This is called
    # only after verifying that the displayed month/year equals the target.
    day_text = str(target.day)
    for selector in ("button:visible", "[role='button']:visible", "[role='gridcell']:visible", "td:visible"):
        numeric_cells = popup.locator(selector)
        matches = []
        for index in range(numeric_cells.count()):
            cell = numeric_cells.nth(index)
            try:
                if cell.inner_text().strip() == day_text and cell.is_enabled():
                    matches.append(cell)
            except Exception:
                pass
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1 and anchor_box:
            # The page itself can contain a pagination button with the same
            # number as the calendar day. Pick the matching cell closest to
            # the date field that opened this calendar.
            def distance(cell):
                box = cell.bounding_box()
                if not box:
                    return float("inf")
                dx = box["x"] + box["width"] / 2 - (anchor_box["x"] + anchor_box["width"] / 2)
                dy = box["y"] + box["height"] / 2 - (anchor_box["y"] + anchor_box["height"] / 2)
                return dx * dx + dy * dy
            return min(matches, key=distance)
    return None


def _select_calendar_date(page, field_name: str, target: date) -> None:
    field_button = page.get_by_role("button", name=re.compile(rf"^\s*{re.escape(field_name)}\s*$", re.I))
    if field_button.count() != 1:
        raise RuntimeError(f"Could not uniquely find the {field_name} calendar button.")
    field_button = field_button.first
    anchor_box = field_button.bounding_box()
    field_button.click()
    page.wait_for_timeout(250)
    popup = _calendar_popup(page)
    target_month = (target.year, target.month)
    for _ in range(48):
        day = _calendar_day_button(popup, target, anchor_box)
        if day is not None:
            day.click()
            page.wait_for_timeout(250)
            return
        shown_month = _calendar_month(popup)
        if shown_month is None:
            raise RuntimeError(f"The {field_name} calendar opened, but its month could not be identified.")
        delta = (target_month[0] - shown_month[0]) * 12 + target_month[1] - shown_month[1]
        if delta == 0:
            raise RuntimeError(f"Could not find {target.isoformat()} in the {field_name} calendar.")
        direction = "next" if delta > 0 else "previous"
        nav = popup.locator(f'button[aria-label*="{direction} month" i]:visible, button[title*="{direction} month" i]:visible')
        if not nav.count():
            nav = popup.get_by_role("button", name=re.compile(direction, re.I))
        if not nav.count():
            raise RuntimeError(f"Could not navigate the {field_name} calendar to {target.isoformat()}.")
        nav.last.click()
        page.wait_for_timeout(100)
        popup = _calendar_popup(page)
    raise RuntimeError(f"Could not reach {target.isoformat()} in the {field_name} calendar.")


def _select_report_date_range(page) -> None:
    from_button = page.get_by_role("button", name=re.compile(r"^\s*From date\s*$", re.I))
    to_button = page.get_by_role("button", name=re.compile(r"^\s*To date\s*$", re.I))
    if from_button.count() == 1 and to_button.count() == 1:
        _select_calendar_date(page, "From date", DATE_FROM)
        _select_calendar_date(page, "To date", DATE_TO)
        return
    from_field, to_field = find_date_controls(page)
    expected_from = input_date_value(from_field, DATE_FROM)
    expected_to = input_date_value(to_field, DATE_TO)
    from_field.fill(expected_from)
    from_field.press("Tab")
    to_field.fill(expected_to)
    to_field.press("Tab")
    observed_from, observed_to = from_field.input_value(), to_field.input_value()
    if observed_from != expected_from or observed_to != expected_to:
        raise RuntimeError(f"Date range verification failed. From={observed_from!r}, To={observed_to!r}.")


def choose_all_parties(page) -> None:
    party_button = page.get_by_role("button", name=re.compile(r"^\s*All Parties\s*$", re.I))
    if party_button.count() and party_button.first.is_visible():
        return  # The selected state already shown in the report is All Parties.
    all_parties = page.get_by_text("All Parties", exact=True)
    if all_parties.count() and all_parties.first.is_visible():
        return
    raise RuntimeError("Could not confirm that Parties is set to All Parties; search was not started.")


def search_and_export(page, download_folder: Path, account_name: str) -> Path:
    _select_report_date_range(page)
    page.wait_for_timeout(300)
    choose_all_parties(page)
    search = page.get_by_role("button", name=re.compile(r"^\s*Search\s*$", re.I))
    search.wait_for(state="visible", timeout=15000)
    search.click()
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    page.wait_for_timeout(700)
    export = page.get_by_role("button", name=re.compile(r"^\s*Export\s*$", re.I))
    export.wait_for(state="visible", timeout=20000)
    with page.expect_download(timeout=90000) as info:
        export.click()
    download = info.value
    extension = Path(download.suggested_filename).suffix.lower()
    if extension not in {".xlsx", ".xls", ".xlsm", ".csv"}:
        raise RuntimeError(f"Unsupported Purchase Report download format: {download.suggested_filename}")
    destination = download_folder / f"{account_name}{extension}"
    download.save_as(str(destination))
    if not destination.is_file() or destination.stat().st_size == 0:
        raise RuntimeError("Downloaded Purchase Report file is missing or empty.")
    return destination


def read_export(path: Path) -> tuple[list[str], list[list[Any]]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open("r", newline="", encoding="utf-8-sig") as handle:
            rows = list(csv.reader(handle))
    elif suffix in {".xlsx", ".xlsm"}:
        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        workbook.close()
    elif suffix == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Install xlrd to read the downloaded .xls report.") from exc
        book = xlrd.open_workbook(str(path), on_demand=True)
        sheet = book.sheet_by_index(0)
        rows = [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
        book.release_resources()
    else:
        raise RuntimeError(f"Unsupported file extension: {suffix}")

    rows = [list(row) for row in rows if any(value not in (None, "") for value in row)]
    if not rows:
        raise ValueError("Downloaded workbook contains no rows.")
    header_index = 0
    for i, row in enumerate(rows[:12]):
        normalized = " ".join(str(v or "").strip().lower() for v in row)
        if "operator" in normalized and ("lapu" in normalized or "txid" in normalized or "time" in normalized):
            header_index = i
            break
    headers = [str(value).strip() if value is not None else "" for value in rows[header_index]]
    while headers and not headers[-1]:
        headers.pop()
    if not headers:
        raise ValueError("Could not find column headings in the export.")
    data_rows = []
    for row in rows[header_index + 1:]:
        values = list(row[:len(headers)]) + [None] * max(0, len(headers) - len(row))
        if all(str(v or "").strip().lower() == h.strip().lower() for v, h in zip(values, headers) if h):
            continue
        if any(v not in (None, "") for v in values):
            data_rows.append(values)
    return headers, data_rows


def coerce_number(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    text = value.strip().replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
        return value
    digits = re.sub(r"\D", "", text)
    if len(digits.lstrip("0") or "0") > 15:
        return value  # Avoid Excel's 15-digit numeric precision loss.
    try:
        return float(text) if any(ch in text.lower() for ch in (".", "e")) else int(text)
    except ValueError:
        return value


def style_sheet(sheet) -> None:
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for col in sheet.columns:
        letter = get_column_letter(col[0].column)
        longest = max((len(str(cell.value)) for cell in col if cell.value is not None), default=12)
        sheet.column_dimensions[letter].width = min(max(12, longest + 2), 38)


def consolidate(results: list[dict[str, Any]], output_file: Path) -> Path:
    headers: list[str] = []
    records: list[tuple[str, dict[str, Any]]] = []
    for result in results:
        if result["status"] != "SUCCESS":
            continue
        try:
            columns, rows = read_export(Path(result["file_path"]))
            for heading in columns:
                if heading not in headers:
                    headers.append(heading)
            for row in rows:
                records.append((result["username"], {
                    heading: coerce_number(value)
                    for heading, value in zip(columns, row)
                }))
            result["rows"] = len(rows)
        except Exception as exc:
            result["status"] = "CONSOLIDATION FAILED"
            result["error"] = str(exc)

    workbook = Workbook()
    data_sheet = workbook.active
    data_sheet.title = "Purchase Data"
    data_sheet.append(["ID Name", *headers])
    for username, values in records:
        data_sheet.append([username, *(values.get(heading) for heading in headers)])
    style_sheet(data_sheet)

    # One sheet only: each ID's status and errors are shown in the hub and the run log.

    output_file.parent.mkdir(parents=True, exist_ok=True)
    try:
        workbook.save(output_file)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        output_file = output_file.with_name(f"{output_file.stem}_{stamp}{output_file.suffix}")
        workbook.save(output_file)
    workbook.close()
    fix_date_columns(output_file)
    return output_file


def save_summary_csv(results: list[dict[str, Any]]) -> Path:
    summary_file = OUTPUT_DIR / f"RealRobo_Purchase_Summary_{DATE_FROM.isoformat()}_to_{DATE_TO.isoformat()}.csv"
    fields = ["account", "username", "status", "rows", "downloaded_file", "error"]
    rows = [
        {
            "account": item.get("account", ""),
            "username": item.get("username", ""),
            "status": item.get("status", ""),
            "rows": item.get("rows", 0),
            "downloaded_file": Path(item["file_path"]).name if item.get("file_path") else "",
            "error": item.get("error", ""),
        }
        for item in results
    ]
    try:
        with summary_file.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=fields)
            writer.writeheader()
            writer.writerows(rows)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        summary_file = summary_file.with_name(f"{summary_file.stem}_{stamp}{summary_file.suffix}")
        with summary_file.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=fields)
            writer.writeheader()
            writer.writerows(rows)
    return summary_file


def process_account(browser, account: dict[str, str], temp_dir: Path) -> dict[str, Any]:
    result: dict[str, Any] = {"account": account["name"], "username": account["username"],
                              "status": "FAILED", "rows": 0, "file_path": "", "error": ""}
    if account.get("config_error"):
        result["status"] = "CONFIG ERROR"
        result["error"] = account["config_error"]
        return result
    context = None
    try:
        context = browser.new_context(accept_downloads=True)
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)
        configure_location(context)
        page = context.new_page()
        minimize_window(page)  # headed Chrome, kept minimized
        login(page, account)
        open_purchase_report(page)
        downloaded = search_and_export(page, temp_dir, safe_file_name(account["username"]))  # ID name
        result.update({"status": "SUCCESS", "file_path": str(downloaded)})
        print(f"{account['name']}: downloaded {downloaded.suffix} for {account['username']}")
    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
        print(f"{account['name']}: FAILED - {result['error']}")
    finally:
        if context is not None:
            try:
                context.close()
            except Exception:
                pass
    return result


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    check_files_root()  # stop now with a clear message if Z: is missing or read-only
    print("REALROBO PURCHASE REPORT EXPORT")
    print(f"Date range: {DATE_FROM.isoformat()} through {DATE_TO.isoformat()}")
    print(f"Accounts configured: {len(ACCOUNTS)}")
    results = []
    with tempfile.TemporaryDirectory(prefix="realrobo-purchase-") as temp:
        temp_dir = Path(temp)
        with sync_playwright() as playwright:
            try:
                browser = playwright.chromium.connect_over_cdp(CHROME_CDP)
            except Exception as exc:
                raise RuntimeError("Chrome connection failed. Start Chrome with remote debugging on port 9222.") from exc
            for index, account in enumerate(ACCOUNTS, start=1):
                print(f"ACCOUNT {index}/{len(ACCOUNTS)}: {account['name']}")
                results.append(process_account(browser, account, temp_dir))
                save_provider_progress(results)
            # Timeouts / Playwright glitches: run those IDs once more before combining.
            retry_failed_once(ACCOUNTS, results, lambda account: process_account(browser, account, temp_dir),
                              ["SUCCESS"], save_provider_progress, no_login_retry=True)
            standard = provider_date_folder("realrobo", DATE_FROM) / centralized_name("RealROBO Purchase", DATE_FROM, DATE_TO)  # Centralized RealROBO Purchase 06-12-2026.xlsx
            output = consolidate(results, single_id.output_path(standard))
            save_provider_progress(results)  # the hub shows each ID's row count, not 0
            output = single_id.finish(output, standard, results)
    successful = sum(item["status"] == "SUCCESS" for item in results)
    print(f"Centralized workbook: {output}")
    print(f"Accounts downloaded: {successful}/{len(results)}")
    print("Per-account results and errors are in the hub and this log.")
    for item in results:
        suffix = f" — {item['error']}" if item.get("error") else ""
        print(f"{item['account']} ({item['username']}): {item['status']}, {item.get('rows', 0)} rows{suffix}")


if __name__ == "__main__":
    main()

