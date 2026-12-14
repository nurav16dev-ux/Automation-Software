"""Turn date text in a saved workbook into real Excel dates.

The portals send dates as text, for example "13 Dec 2026" or "13-12-2026".
Excel treats text dates as plain words, so its Date filter puts them in their
own list instead of under 2026 > December, and pasting them next to real dates
makes new rows. This module changes every date in a "date" or "time" column
into a real Excel date shown as dd-mm-yyyy (with the time, when there is one).
Cells that do not look like a date are left exactly as they are.
"""

import re
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

DATE_FORMAT = "dd-mm-yyyy"
DATE_TIME_FORMAT = "dd-mm-yyyy hh:mm:ss"

_HEADER = re.compile(r"date|time", re.IGNORECASE)
_MONTHS = {name: number for number, name in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], start=1)}
_TIME = r"(?:[ T,]+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*([AaPp][Mm])?)?"
# 13-12-2026, 13/12/2026, 13.12.2026 (day first, as the portals use in India)
_DMY = re.compile(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})" + _TIME + r"$")
# 2026-12-13, 2026/12/13
_YMD = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})" + _TIME + r"$")
# 13 Dec 2026, 13-Dec-2026, 13 December 2026
_D_MON_Y = re.compile(r"^(\d{1,2})[-\s/]([A-Za-z]{3,9})[-\s/,]+(\d{4})" + _TIME + r"$")
# Dec 13, 2026
_MON_D_Y = re.compile(r"^([A-Za-z]{3,9})\s+(\d{1,2}),?\s+(\d{4})" + _TIME + r"$")


def _month(name):
    return _MONTHS.get(name[:3].lower())


def parse_date_text(text):
    """Return (datetime, has_time) for a date written as text, or None."""
    if not isinstance(text, str):
        return None
    value = text.strip()
    if not value or len(value) > 40:
        return None
    for pattern in (_DMY, _YMD, _D_MON_Y, _MON_D_Y):
        match = pattern.match(value)
        if not match:
            continue
        a, b, c, hour, minute, second, half = match.groups()
        if pattern is _DMY:
            day, month, year = int(a), int(b), int(c)
        elif pattern is _YMD:
            year, month, day = int(a), int(b), int(c)
        elif pattern is _D_MON_Y:
            day, month, year = int(a), _month(b), int(c)
        else:
            month, day, year = _month(a), int(b), int(c)
        if not month:
            return None
        h = int(hour or 0)
        if half:
            if not 1 <= h <= 12:
                return None
            h = h % 12 + (12 if half.lower() == "pm" else 0)
        try:
            moment = datetime(year, month, day, h, int(minute or 0), int(second or 0))
        except ValueError:
            return None
        return moment, hour is not None
    return None


def fix_date_columns(workbook_path, header_row=1):
    """Change date text into real dates in every sheet's date/time columns.

    Returns the number of cells changed. Saves the workbook only if something
    changed. Never raises: a problem here must not lose a finished download.
    """
    path = Path(workbook_path)
    try:
        workbook = load_workbook(path)
    except Exception as error:  # a file we cannot open is left as it is
        print("Date check skipped for", path.name, "-", error)
        return 0
    changed = 0
    try:
        for sheet in workbook.worksheets:
            if sheet.max_row <= header_row:
                continue
            columns = [cell.column for cell in sheet[header_row]
                       if cell.value is not None and _HEADER.search(str(cell.value))]
            for column in columns:
                for (cell,) in sheet.iter_rows(min_row=header_row + 1, min_col=column, max_col=column):
                    parsed = parse_date_text(cell.value)
                    if not parsed:
                        continue
                    moment, has_time = parsed
                    cell.value = moment
                    cell.number_format = DATE_TIME_FORMAT if has_time else DATE_FORMAT
                    changed += 1
        if changed:
            workbook.save(path)
    except Exception as error:
        print("Date check could not finish for", path.name, "-", error)
        return 0
    finally:
        workbook.close()
    if changed:
        print(f"Dates changed from text to real Excel dates: {changed:,} cell(s) in {path.name}")
    return changed
