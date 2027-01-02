"""Daily Stock Report: build the next same-day cutoff from the previous cutoff.

For 12 PM, 2 PM, 4 PM and 6 PM runs, the finished report is the previous
cutoff's workbook with three things refreshed:

* ``Mrobotic Today``  - the MROBO rows (the EzyTM rows at the top are kept),
* ``Real Robo Today`` - all RealROBO rows,
* ``Bank_today``      - the HDFC statement rows for the business date.

Every other sheet, every formula and every typed value (requirement, billing
amounts, limits, remarks, Yesterday tabs) is carried forward unchanged, and
Excel recalculates the whole workbook. Python reads and validates the inputs;
PowerShell drives Excel to write them and save the .xlsm.
"""

from datetime import date, datetime, time
from io import BytesIO
import json
from pathlib import Path
import re
from subprocess import TimeoutExpired, run
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook

from hdfc_dashboard import EXCEL_JOB
from formula_rules import blank_cells, load_rules, planned_formulas, planned_totals
from purchase_tracker import statement_date

BASE = Path(__file__).resolve().parent
SCRIPT = BASE / "generate_cutoff_report.ps1"
OLE = bytes.fromhex("D0CF11E0A1B11AE1")

MROBO_HEADERS = ("Lapu Id", "Company", "Lapu no", "Desc", "Rc Limit", "Count Limit", "Date",
                 "Open Bal", "Purchase Bal", "Total Amount", "Total Roffer", "Close Bal")
MROBO_REQUIRED = {"Date", "Desc", "Open Bal", "Total Amount", "Total Roffer", "Close Bal"}
MROBO_ALIASES = {"Desc": ("Description",), "Open Bal": ("Opening Balance", "Open Balance"),
                 "Close Bal": ("Closing Balance", "Close Balance"), "Total Roffer": ("Total Offer",)}
REAL_HEADERS = ("Date", "lapu_id", "Lapu no", "desc", "operator_id", "operator_name", "count",
                "opening_balance", "purchase", "incentive", "total_amount", "total_offer", "closing_balance")
REAL_REQUIRED = {"Date", "desc", "opening_balance", "incentive", "total_amount", "total_offer", "closing_balance"}
REAL_ALIASES = {"desc": ("Description",), "opening_balance": ("Open Bal", "Open Balance"),
                "closing_balance": ("Close Bal", "Close Balance")}


def key(value):
    return re.sub(r"[^a-z0-9]", "", str(value or "").casefold())


def oadate(day):
    return (datetime(day.year, day.month, day.day) - datetime(1899, 12, 30)).days


def provider_rows(content, label, headers, required, aliases, day):
    """Return the provider rows in the template's column order, all dated ``day``."""
    with BytesIO(content) as stream:
        book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
        try:
            if len(book.worksheets) != 1:
                raise ValueError(f"The {label} file must contain one worksheet.")
            rows = book.worksheets[0].iter_rows(values_only=True)
            found = {}
            for index, name in enumerate(next(rows, ())):
                found.setdefault(key(name), []).append(index)
            columns = []
            for name in headers:
                matches = found.get(key(name)) or next(
                    (found[key(a)] for a in aliases.get(name, ()) if key(a) in found), [])
                if len(matches) > 1:
                    raise ValueError(f"The {label} file has more than one '{name}' column.")
                if not matches and name in required:
                    raise ValueError(f"The {label} file is missing the '{name}' column.")
                columns.append(matches[0] if matches else None)
            date_column = columns[headers.index("Date")]
            result, days = [], set()
            for row in rows:
                raw = row[date_column] if date_column < len(row) else None
                if raw in (None, "") or str(raw).strip().casefold() in {"total", "totals", "grand total"}:
                    continue
                parsed = statement_date(raw)
                if parsed is None:
                    raise ValueError(f"The {label} file has a non-date value in its Date column: {raw!r}.")
                days.add(parsed)
                result.append([row[c] if c is not None and c < len(row) else None for c in columns])
        finally:
            book.close()
    if not result:
        raise ValueError(f"The {label} file has no dated rows.")
    if days != {day}:
        found_days = ", ".join(sorted(d.isoformat() for d in days))
        raise ValueError(f"The {label} file contains {found_days} records. Select that business date or upload the {day.isoformat()} file.")
    return result


# Rows the finance team removes from the MROBO tab before the report.
MROBO_EXCLUDED_PREFIXES = ("roam vi sharma",)


def statement_time(narration, day):
    """HH:MM:SS from an IMPS reference such as C61221071226171754 (ddmmyy + hhmmss)."""
    match = re.search(r"C\d{5}" + day.strftime("%d%m%y") + r"(\d{2})(\d{2})(\d{2})", str(narration or ""))
    if not match:
        return None
    hour, minute, second = map(int, match.groups())
    if hour > 23 or minute > 59 or second > 59:
        return None
    return time(hour, minute, second)


def bank_rows(content, day, cutoff=None):
    """Rows of the raw HDFC statement (Date to Closing Balance) dated ``day``.

    With ``cutoff``, the statement is cut after the last transaction that has a
    time (from its IMPS reference) before the cutoff. HDFC lists transactions in
    time order, so this drops everything paid at or after the cutoff time.
    """
    if content.startswith(OLE):
        import xlrd
        sheet = xlrd.open_workbook(file_contents=content).sheet_by_index(0)
        rows = [sheet.row_values(i) for i in range(sheet.nrows)]
    else:
        with BytesIO(content) as stream:
            book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            try:
                rows = [list(r) for r in book.worksheets[0].iter_rows(max_col=7, values_only=True)]
            finally:
                book.close()
    header = next((i for i, r in enumerate(rows) if len(r) >= 7 and key(r[0]) == "date" and key(r[1]) == "narration"), None)
    if header is None:
        raise ValueError("The bank file is not an HDFC statement with Date and Narration columns.")
    result, seen = [], set()
    for row in rows[header + 1:]:
        cells = [None if v == "" else v for v in list(row[:7]) + [None] * (7 - len(row[:7]))]
        text = str(cells[0] or "").strip()
        if not re.fullmatch(r"\d{2}/\d{2}/\d{2}", text):
            continue
        seen.add(text)
        if datetime.strptime(text, "%d/%m/%y").date() == day:
            cells[0] = text
            cells[3] = str(cells[3]).strip() if cells[3] is not None else None
            if isinstance(cells[2], float) and cells[2].is_integer():
                cells[2] = str(int(cells[2]))
            result.append(cells)
    if not result:
        raise ValueError(f"The bank statement has no transactions dated {day.strftime('%d/%m/%y')}.")
    if cutoff is not None:
        last = None
        for index, cells in enumerate(result):
            stamp = statement_time(cells[1], day)
            if stamp is None:
                continue
            if stamp >= cutoff:
                # Cut only when the statement goes past the cutoff; a statement
                # downloaded before the cutoff is used whole.
                if last is not None:
                    result = result[:last + 1]
                break
            last = index
    return result


def previous_layout(content, day):
    """Check the previous cutoff and find where the replaced blocks start."""
    try:
        with ZipFile(BytesIO(content)) as archive:
            names = archive.namelist()
    except BadZipFile:
        raise ValueError("The previous report is not a readable .xlsm or .xlsx workbook.") from None
    if "xl/workbook.xml" not in names:
        raise ValueError("The previous report is not a readable .xlsm or .xlsx workbook.")
    with BytesIO(content) as stream:
        book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
        try:
            needed = ("Main Report", "Mrobotic Today", "Real Robo Today", "Bank_today", "Payment Details")
            missing = [n for n in needed if n not in book.sheetnames]
            if missing:
                raise ValueError("The previous report is missing these sheets: " + ", ".join(missing) + ".")
            days = {statement_date(v) for (v,) in book["Real Robo Today"].iter_rows(
                min_row=2, max_row=60000, max_col=1, values_only=True) if v not in (None, "")}
            days.discard(None)
            # Same day: an earlier cutoff (12 PM -> 4 PM -> 6 PM).
            # Empty: the morning report after the team's macros moved yesterday's data to the
            # Yesterday tabs and cleared the Today tabs - the portal fills them for 12 PM.
            cleared = not days
            if days and days != {day}:
                found = ", ".join(sorted(d.strftime("%d-%m-%Y") for d in days))
                raise ValueError(
                    f"The previous report still holds {found} data in its Today tabs. For the first report "
                    f"of {day:%d-%m-%Y}, upload the morning report after the team's macros have moved "
                    "yesterday's data and cleared the Today tabs; later, upload today's earlier cutoff report.")
            mrobo_first = None
            if cleared:
                # Empty tab: MROBO rows go where the team's macro pastes them, the first row
                # marked "Mrobo" in column O (row 200), below the EzyTM block.
                for number, row in enumerate(book["Mrobotic Today"].iter_rows(
                        min_row=2, max_row=6000, min_col=15, max_col=16, values_only=True), start=2):
                    if str(row[0] or "").strip().casefold() == "mrobo" or str(row[1] or "").startswith("="):
                        mrobo_first = number
                        break
                mrobo_first = mrobo_first or 200
            else:
                for number, (value,) in enumerate(book["Mrobotic Today"].iter_rows(
                        min_row=2, max_row=6000, max_col=1, values_only=True), start=2):
                    if not str(value or "").strip().casefold().startswith("ezytm"):
                        mrobo_first = number
                        break
            bank_first = None
            for number, row in enumerate(book["Bank_today"].iter_rows(
                    min_row=1, max_row=60, max_col=2, values_only=True), start=1):
                if key(row[1]) == "narration":
                    bank_first = number + 2
                    break
        finally:
            book.close()
    if mrobo_first is None or bank_first is None:
        raise ValueError("The previous report's Mrobotic Today or Bank_today layout was not recognized.")
    return mrobo_first, bank_first, cleared


def generate_cutoff_report(day: date, uploads: dict, cutoff_time=None, rules=None, values=None):
    """Return (workbook bytes, stats). ``uploads`` holds the original upload bytes.

    ``rules`` are the Main Report formula rules; by default they are read from
    PostgreSQL. With no rules, the previous report's formulas are kept as they are.
    """
    previous = uploads.get("previous_report")
    if not previous:
        raise ValueError("Upload the previous cutoff's Daily Stock Report workbook.")
    mrobo_first, bank_first, cleared = previous_layout(previous, day)
    mrobo = provider_rows(uploads["mrobo"], "MROBO", MROBO_HEADERS, MROBO_REQUIRED, MROBO_ALIASES, day)
    mrobo = [row for row in mrobo
             if not str(row[3] or "").strip().casefold().startswith(MROBO_EXCLUDED_PREFIXES)]
    for row in mrobo:
        row[6] = {"oadate": oadate(day)}
    real = provider_rows(uploads["realrobo"], "RealROBO", REAL_HEADERS, REAL_REQUIRED, REAL_ALIASES, day)
    bank = bank_rows(uploads["payments"], day, cutoff_time)
    if rules is None:
        try:
            rules = load_rules()
        except Exception:  # database unavailable: fall back to the previous report's formulas
            rules = []
    plan, missing_parties, unruled_parties = planned_formulas(rules, previous) if rules else ([], [], [])
    plan, totals, numbers, totals_left = planned_totals(previous, plan)
    payload = {"mrobo_first_row": mrobo_first, "bank_first_row": bank_first,
               "mrobo": mrobo, "realrobo": real, "bank": bank, "formulas": plan, "totals": totals, "numbers": numbers,
               "blank": blank_cells(previous), "values": values or []}
    if not EXCEL_JOB.acquire(blocking=False):
        raise ValueError("Excel is already generating a report. Try again when it finishes.")
    try:
        with TemporaryDirectory(prefix="rupeebiz-cutoff-") as folder:
            folder = Path(folder)
            source = folder / "previous.xlsm"
            source.write_bytes(previous)
            data = folder / "inputs.json"
            data.write_text(json.dumps(payload, default=str, allow_nan=False), encoding="utf-8")
            output = folder / "report.xlsm"
            main_only = folder / "main.xlsx"  # the Main Report tab alone, for sharing
            try:
                reduce = cutoff_time is not None  # empty formula rows are removed (about 61 MB to 8 MB)
                result = run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                              "-File", str(SCRIPT), "-Previous", str(source), "-Data", str(data),
                              "-Output", str(output), *(["-Reduce"] if reduce else []),
                              "-MainOnly", str(main_only)],
                             capture_output=True, text=True, errors="replace", timeout=900 if reduce else 600)
            except TimeoutExpired:
                raise ValueError("Excel did not finish the report in time. Close other Excel workbooks and retry.") from None
            if result.returncode or not output.is_file():
                validation = next((line.removeprefix("REPORT_INPUT: ") for line in result.stdout.splitlines()
                                   if line.startswith("REPORT_INPUT: ")), None)
                if validation:
                    raise ValueError(validation)
                detail = (result.stderr or result.stdout or "").strip()[-3000:] or "No details were returned by Excel."
                raise ValueError(f"Excel could not generate the report. {detail}")
            content = output.read_bytes()
            fixes_file = Path(str(output) + ".fixes.json")
            fixes = json.loads(fixes_file.read_text(encoding="utf-8-sig") or "[]") if fixes_file.is_file() else []
            if isinstance(fixes, dict):
                fixes = [fixes]
            main_file = Path(str(output) + ".main.json")
            main_note = json.loads(main_file.read_text(encoding="utf-8-sig"))["reason"] if main_file.is_file() else ""
            main_content = main_only.read_bytes() if main_only.is_file() else None
            size_file = Path(str(output) + ".size.json")
            size = json.loads(size_file.read_text(encoding="utf-8-sig")) if size_file.is_file() else {}
    finally:
        EXCEL_JOB.release()
    return content, {"mrobo_rows": len(mrobo), "realrobo_rows": len(real), "bank_rows": len(bank),
                     "formula_rules": len(plan), "formula_fixes": fixes, "main_only": main_content, "main_only_reason": main_note,
                     "size_reduced": size.get("reduced"),
                     "size_reason": size.get("reason") or "", "totals_left": totals_left,
                     "parties_without_rules": unruled_parties, "rules_without_party": missing_parties,
                     "first_of_day": cleared}
