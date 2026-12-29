from __future__ import annotations
import os
import re
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Any
from openpyxl import Workbook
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
from provider_folders import check_files_root, provider_date_folder  # Z:\1. Reports\<year>\<MM.Month>\mrobo\<d-m-yyyy>
try:
    from chrome_window import minimize_window, show_window
except ImportError:  # pragma: no cover - allows importing from tests
    def minimize_window(page):
        return None

    def show_window(page):
        return None

# Capture the portal range before the existing MROBO module loads its .env.
PORTAL_FROM = os.getenv("RUPEEBIZ_REPORT_DATE_FROM", "").strip()
PORTAL_TO = os.getenv("RUPEEBIZ_REPORT_DATE_TO", "").strip()
from MROBO_Update_Purchase import ACCOUNTS, CHROME_CDP, configure_location, login, open_purchase_report, read_report
ACCOUNTS = single_id.pick(ACCOUNTS)  # only the chosen ID when the hub asks for one

TODAY = date.today()
DATE_FROM = date.fromisoformat(PORTAL_FROM) if PORTAL_FROM else TODAY
DATE_TO = date.fromisoformat(PORTAL_TO) if PORTAL_TO else DATE_FROM
if DATE_FROM > DATE_TO:
    raise ValueError("From date must be on or before To date.")
OUTPUT_DIR = REPORTS_ROOT / "MRobotics_Reports"


def parse_purchase_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = re.sub(r"\s+", " ", str(value or "").strip())
    if not text:
        return None
    candidates = [text]
    match = re.search(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4}", text)
    if match:
        candidates.insert(0, match.group(0))
    formats = (
        "%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d/%m/%Y", "%m-%d-%Y", "%m/%d/%Y",
        "%d %b %Y", "%d %B %Y", "%d %b %y", "%d %B %y",
        "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S",
        "%d-%m-%Y %I:%M:%S %p", "%d/%m/%Y %I:%M:%S %p", "%d %b %y %I:%M:%S %p",
        "%d %b %Y %I:%M:%S %p", "%d-%m-%Y %I:%M %p", "%d/%m/%Y %I:%M %p",
    )
    for candidate in candidates:
        for fmt in formats:
            try:
                return datetime.strptime(candidate, fmt).date()
            except ValueError:
                pass
        try:
            return datetime.fromisoformat(candidate.replace("Z", "+00:00")).date()
        except ValueError:
            pass
    return None


def parse_export(rows: list[list[Any]]) -> tuple[list[str], int, list[list[Any]]]:
    for row_index, row in enumerate(rows[:20]):
        headers = [str(value or "").strip() for value in row]
        if any(re.search(r"date|time|created|purchase.?at|transaction.?at", h, re.I) for h in headers):
            while headers and not headers[-1]:
                headers.pop()
            date_columns = [i for i, h in enumerate(headers) if re.search(r"date|time|created|purchase.?at|transaction.?at", h, re.I)]
            date_index = next((i for i in date_columns if "created" not in headers[i].lower()), date_columns[0])
            return headers, date_index, rows[row_index + 1:]
    raise ValueError("No date column/header was found in the MROBO Purchase export.")


def as_number(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    text = value.strip().replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
        return value
    significant = len(re.sub(r"\D", "", text).lstrip("0") or "0")
    if significant > 15:
        return value
    try:
        return float(text) if any(ch in text.lower() for ch in (".", "e")) else int(text)
    except ValueError:
        return value


# The portal's Export > All gives only the NEWEST 2,500 purchases of an ID. A busy ID
# reaches back only about a week, so an older date can be cut off part-way.
EXPORT_ROW_LIMIT = 2500


def _dmy(day: date) -> str:
    return day.strftime("%d-%m-%Y")


def range_problem(seen_dates: list[date], included: int) -> str:
    """Why this ID's rows for DATE_FROM..DATE_TO are missing or may be incomplete ("" when they are fine)."""
    wanted = _dmy(DATE_FROM) if DATE_FROM == DATE_TO else f"{_dmy(DATE_FROM)} to {_dmy(DATE_TO)}"
    if not seen_dates:
        return f"No purchases on the portal for {wanted}: the export had no dated rows."
    oldest, newest = min(seen_dates), max(seen_dates)
    capped = len(seen_dates) >= EXPORT_ROW_LIMIT
    if capped and DATE_FROM <= oldest:
        reach = (f"The portal's export only gives the newest {EXPORT_ROW_LIMIT:,} purchases, which reach back "
                 f"to {_dmy(oldest)}")
        if DATE_TO < oldest:
            return f"{reach}, so {wanted} is too old to download this way."
        return f"{reach}, so {wanted} may be incomplete ({included} rows found)."
    if not included:
        if DATE_FROM > newest:
            return f"No purchases for this ID on {wanted}. Its newest purchase on the portal is {_dmy(newest)}."
        return f"No purchases for this ID on {wanted} (the export covers {_dmy(oldest)} to {_dmy(newest)})."
    return ""


def save_export(browser, account: dict[str, Any], temp_dir: Path) -> dict[str, Any]:
    result = {"account": account["name"], "username": account["username"], "status": "FAILED", "rows": 0, "file_path": "", "error": ""}
    context = None
    try:
        context = browser.new_context(accept_downloads=True)
        context.set_default_timeout(20000)
        context.set_default_navigation_timeout(60000)
        configure_location(context, account["name"])
        page = context.new_page()
        minimize_window(page)  # headed Chrome, kept minimized
        login(page, account)
        open_purchase_report(page, account["name"])
        export = page.get_by_role("button", name=re.compile(r"^\s*Export\s*$", re.I))
        export.wait_for(state="visible", timeout=15000)
        export.click()
        page.wait_for_timeout(400)
        choices = page.get_by_text("All", exact=True)
        visible = [choices.nth(i) for i in range(choices.count()) if choices.nth(i).is_visible()]
        if not visible:
            raise RuntimeError("The Export menu opened, but its All option was not visible.")
        with page.expect_download(timeout=120000) as download_info:
            visible[-1].click()
        download = download_info.value
        suffix = Path(download.suggested_filename).suffix.lower() or ".xls"
        if suffix not in {".xls", ".xlsx", ".xlsm", ".csv"}:
            raise RuntimeError(f"Unsupported MROBO Purchase export format: {download.suggested_filename}")
        destination = temp_dir / f"{safe_file_name(account['username'])}{suffix}"  # ID name
        download.save_as(str(destination))
        if not destination.is_file() or destination.stat().st_size == 0:
            raise RuntimeError("MROBO All export downloaded an empty file.")
        result.update(status="DOWNLOADED", file_path=str(destination))
        print(f"{account['name']}: downloaded All purchase data for {account['username']}.")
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


def style(sheet) -> None:
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column in sheet.columns:
        letter = get_column_letter(column[0].column)
        width = max((len(str(cell.value)) for cell in column if cell.value is not None), default=12)
        sheet.column_dimensions[letter].width = min(max(12, width + 2), 38)


def centralize(results: list[dict[str, Any]], output: Path) -> Path:
    headers: list[str] = []
    records: list[tuple[date, int, str, dict[str, Any]]] = []
    sequence = 0
    for result in results:
        if result["status"] != "DOWNLOADED":
            continue
        try:
            rows = read_report(Path(result["file_path"]))
            columns, date_index, data_rows = parse_export(rows)
            for heading in columns:
                if heading and heading not in headers:
                    headers.append(heading)
            included_count = 0
            seen_dates = []
            for row in data_rows:
                values = list(row[:len(columns)]) + [""] * max(0, len(columns) - len(row))
                transaction_date = parse_purchase_date(values[date_index])
                if transaction_date is not None:
                    seen_dates.append(transaction_date)
                if transaction_date is None or not DATE_FROM <= transaction_date <= DATE_TO:
                    continue
                record = {heading: as_number(value) for heading, value in zip(columns, values) if heading}
                records.append((transaction_date, sequence, result["username"], record))
                sequence += 1
                included_count += 1
            result["rows"] = included_count
            result["status"] = "SUCCESS" if included_count else "NO ROWS IN RANGE"
            span = (f"the export has {len(seen_dates)} dated rows from {min(seen_dates)} to {max(seen_dates)}"
                    if seen_dates else "the export has no dated rows")
            print(f"{result['account']} ({result['username']}): {included_count} rows in range; {span}.")
            problem = range_problem(seen_dates, included_count)
            if problem.startswith("No purchases for this ID"):
                # Nothing was bought that day: a note, not an error.
                result["status"], result["details"], result["error"] = "NO PURCHASES", problem, ""
            else:
                result["error"] = problem
        except Exception as exc:
            result["status"] = "CONSOLIDATION FAILED"
            result["error"] = str(exc)

    records.sort(key=lambda item: (item[0], item[1]))
    workbook = Workbook()
    data = workbook.active
    data.title = "Purchase Data"
    data.append(["ID Name", *headers])
    for _day, _order, username, row in records:
        data.append([username, *(no_comma_number(row.get(heading, "")) for heading in headers)])
    style(data)

    # One sheet only: each ID's status and errors are shown in the hub and the run log.

    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        workbook.save(output)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        output = output.with_name(f"{output.stem}_{stamp}{output.suffix}")
        workbook.save(output)
    workbook.close()
    fix_date_columns(output)
    return output


def no_comma_number(value):
    """'1,234.50' -> 1234.5, so no number in the sheet carries commas.
    Long IDs (more than 15 digits) stay as they are, so no digit is lost."""
    if not isinstance(value, str):
        return value
    text = value.strip().replace(",", "")
    if "," not in value or not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        return value
    if len(re.sub(r"\D", "", text).lstrip("0") or "0") > 15:
        return value
    return float(text) if "." in text else int(text)


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    check_files_root()  # stop now with a clear message if Z: is missing or read-only
    print("MROBO PURCHASE REPORT EXPORT")
    print(f"Selected date range: {DATE_FROM} through {DATE_TO}")
    print(f"Accounts loaded from .env: {len(ACCOUNTS)}")
    results = []
    with tempfile.TemporaryDirectory(prefix="mrobo-purchase-") as temp:
        temp_dir = Path(temp)
        with sync_playwright() as playwright:
            try:
                browser = playwright.chromium.connect_over_cdp(CHROME_CDP)
            except Exception as exc:
                raise RuntimeError("Chrome connection failed. Start Chrome with remote debugging on port 9222.") from exc
            for index, account in enumerate(ACCOUNTS, start=1):
                print(f"ACCOUNT {index}/{len(ACCOUNTS)}: {account['name']}")
                results.append(save_export(browser, account, temp_dir))
                save_provider_progress(results)
            # Timeouts / Playwright glitches: run those IDs once more before combining.
            retry_failed_once(ACCOUNTS, results, lambda account: save_export(browser, account, temp_dir),
                              ["DOWNLOADED", "SUCCESS"], save_provider_progress, no_login_retry=True)
            standard = provider_date_folder("mrobo", DATE_FROM) / centralized_name("MROBO Purchase", DATE_FROM, DATE_TO)  # Centralized MROBO Purchase 06-12-2026.xlsx
            output = centralize(results, single_id.output_path(standard))
            save_provider_progress(results)  # the hub shows each ID's rows in range, not "DOWNLOADED 0"
            output = single_id.finish(output, standard, results)
    successes = sum(item["status"] == "SUCCESS" for item in results)
    print(f"Centralized workbook: {output}")
    print(f"Rows in selected date range: {sum(item['rows'] for item in results)}")
    print(f"Accounts with data: {successes}/{len(results)}")
    print("Per-account results and errors are in the hub and this log.")


if __name__ == "__main__":
    main()
