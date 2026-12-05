from datetime import timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO
import os
from pathlib import Path

from openpyxl import load_workbook

from purchase_tracker import statement_date, worksheets
from payment_overlay import header


def money(value):
    if value is None or isinstance(value, bool):
        return None
    try:
        result = Decimal(str(value).strip().replace(",", ""))
        return result if result.is_finite() else None
    except InvalidOperation:
        return None


def balance_rows(content, fields, label):
    with BytesIO(content) as stream:
        book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
        try:
            rows = iter(book.worksheets[0].values)
            headings = [header(v) for v in next(rows, ())]
            if not all(field in headings for field in fields):
                raise ValueError(f"{label} is missing the required headers.")
            indexes = [headings.index(field) for field in fields]
            for row in rows:
                yield tuple(row[i] if i < len(row) else None for i in indexes)
        finally:
            book.close()


def previous_report_figures(content, previous):
    with BytesIO(content) as stream:
        book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
        try:
            names = ("Main Report", "Mrobotic Today", "Real Robo Today")
            if not all(name in book.sheetnames for name in names):
                raise ValueError("Upload the original Daily Stock workbook with Main Report and both provider Today tabs.")
            # The new MROBO and RealROBO uploads replace these tabs before
            # recalculation. The RealROBO tab remains a useful date marker;
            # the MROBO tab can contain a stale cached date from its formula
            # cells in an otherwise valid prior-cutoff workbook.
            for name, column in ((names[2], 1),):
                days = {parsed for (value,) in book[name].iter_rows(min_row=2, min_col=column, max_col=column,
                        max_row=50000, values_only=True) if (parsed := statement_date(value)) is not None}
                if days != {previous}:
                    raise ValueError(f"The previous report must have both provider Today tabs dated {previous.isoformat()}.")
            figures = {}
            for row in book["Main Report"].iter_rows(min_row=5, max_row=398, min_col=7, max_col=18, values_only=True):
                party = str(row[0] or "").strip()
                key = party.casefold()
                close, sales = money(row[8]), money(row[11])
                if not party or key in {"total", "grand total", "api vendor"} or (close is None and sales is None):
                    continue
                if key in figures and figures[key][1:] != (close, sales):
                    raise ValueError("The previous Main Report has conflicting figures for a repeated vendor.")
                figures[key] = (party, close, sales)
            if not figures:
                raise ValueError("The previous Main Report has no saved vendor closing balances or sales.")
            return figures
        finally:
            book.close()


def tracker_differences(previous):
    local = os.environ.get("LOCALAPPDATA")
    if not local:
        return {}
    directory = Path(local) / "RupeeBizHub" / "PurchaseTracker"
    month = previous.isoformat()[:7]
    path = next((directory / f"{month}{ext}" for ext in (".xlsx", ".xlsb")
                 if (directory / f"{month}{ext}").is_file()), None)
    if path is None:
        return {}
    closing_col = 14 + 7 * (previous.day - 1)
    with path.open("rb") as file:
        sheets = worksheets(file, max_col=closing_col + 1)
        try:
            rows = next(sheets)
            _, dates = next(rows)
            _, headers = next(rows)
            if statement_date(dates[8]) != previous.replace(day=1) or header(headers[closing_col]) != "cldiff":
                return {}
            differences = {}
            duplicates = set()
            for _, row in rows:
                if len(row) <= closing_col or str(row[3] or '').strip().casefold() not in {"active", "inactive"}:
                    continue
                party = str(row[2] or "").strip()
                value = money(row[closing_col])
                key = party.casefold()
                if not key or value is None:
                    continue
                if key in differences:
                    duplicates.add(key)
                differences[key] = (party, value)
            return {key: value for key, value in differences.items() if key not in duplicates}
        finally:
            sheets.close()


def bf_balances(day, uploads, *, include_tracker=True, previous_report_date=None):
    previous = previous_report_date or (day - timedelta(days=1))
    figures = previous_report_figures(uploads["previous_report"], previous) if "previous_report" in uploads else {}
    differences = tracker_differences(previous) if include_tracker else {}
    if not figures and not differences:
        return None

    openings = {}
    for source, opening_header in (("mrobo", "openbal"), ("realrobo", "openingbalance")):
        for raw_date, description, raw_amount in balance_rows(
            uploads[source], ("date", "desc", opening_header), source.upper()
        ):
            if statement_date(raw_date) != day or not description:
                continue
            description = str(description).strip().casefold()
            amount = money(raw_amount)
            for key, (_, close, _) in figures.items():
                if close is None:
                    continue
                if description.startswith(key):
                    openings.setdefault(key, []).append(amount)
    result = []
    for key in dict.fromkeys((*figures, *differences)):
        party, close, sales = figures[key] if key in figures else (differences[key][0], None, None)
        update = {"Party": party}
        if sales is not None:
            update["Sales"] = str(sales)
        if close is not None and openings.get(key) and None not in openings[key]:
            update["Difference"] = str(sum(openings[key], Decimal(0)) - close)
        if key in differences:
            update["YesterdayDiff"] = str(differences[key][1])
        result.append(update)
    return result
