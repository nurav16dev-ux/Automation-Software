"""Download one MROBO / RealROBO ID from the hub instead of every ID.

The hub sets two variables when you pick one ID:
  RUPEEBIZ_ONLY_ACCOUNT = "03"        the ID's slot (Account_03)
  RUPEEBIZ_SINGLE_MODE  = "merge"     add it to the centralized workbook of that date
                        = "separate"  save it as its own workbook: "<ID name> <report> <date>.xlsx"

"merge" replaces only that ID's rows in the centralized workbook (on every sheet that
has an "ID Name" column, e.g. the data sheet and the Summary). Every other ID's rows stay
as they were. If there is no centralized workbook for that date yet, the single ID's
workbook becomes it.
"""
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

ONLY_ACCOUNT = (os.environ.get("RUPEEBIZ_ONLY_ACCOUNT") or "").strip()
MODE = "separate" if (os.environ.get("RUPEEBIZ_SINGLE_MODE") or "").strip().lower() == "separate" else "merge"
ACTIVE = bool(ONLY_ACCOUNT)
_picked = {}


def pick(accounts):
    """Keep only the requested ID (accounts are named Account_NN)."""
    if not ACTIVE:
        return accounts
    wanted = f"Account_{ONLY_ACCOUNT}"
    chosen = [account for account in accounts if account.get("name") == wanted]
    if not chosen:
        raise RuntimeError(f"{wanted} is not configured in Provider Credentials.")
    _picked.update(chosen[0])
    print(f"SINGLE ID: {wanted} ({chosen[0].get('username', '')}) - "
          + ("added to the centralized workbook" if MODE == "merge" else "saved as its own workbook"))
    return chosen


def id_name():
    return str(_picked.get("username") or _picked.get("name") or "ID")


def _safe(text):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(text)).strip(" .") or "ID"


def output_path(standard):
    """Where the script should save its combined workbook for this run."""
    standard = Path(standard)
    if not ACTIVE:
        return standard
    if MODE == "separate":
        return standard.with_name(f"{_safe(id_name())} {standard.name}")
    return standard.with_name(f".single {standard.name}")  # merged below, then removed


# A fresh download of the ID: only then may its rows in the centralized workbook change.
DOWNLOADED = {"SUCCESS", "DOWNLOADED", "NO ROWS IN RANGE", "NO PURCHASES"}


def finish(built, standard, results):
    """Call after the script saved its workbook. Returns the workbook to show the user."""
    if not ACTIVE or MODE == "separate" or not built:
        return built
    built, standard = Path(built), Path(standard)
    if not built.is_file():
        return None
    if not any(str(r.get("status", "")).strip().upper() in DOWNLOADED for r in results):
        # The ID failed: never wipe its earlier rows from the centralized workbook.
        try:
            built.unlink()
        except OSError:
            pass
        print("The ID was not downloaded, so the centralized workbook was left as it was.")
        return None
    if not standard.is_file():
        target = _save_target(standard, lambda path: shutil.copyfile(built, path))
    else:
        target = _save_target(standard, lambda path: merge_workbooks(standard, built, id_name(), path))
    try:
        built.unlink()
    except OSError:
        pass
    print("Centralized workbook updated for this ID:", target)
    return target


def _save_target(standard, write):
    try:
        write(standard)
        return standard
    except PermissionError:  # open in Excel: keep a stamped copy instead
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        other = standard.with_name(f"{standard.stem}_{stamp}{standard.suffix}")
        write(other)
        print(f"{standard.name} is open in Excel; saved the merged copy as {other.name}")
        return other


def _id_column(sheet):
    """(header row, column) of the "ID Name" heading in the first rows, or None."""
    for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 5)):
        for cell in row:
            if str(cell.value or "").strip().casefold() == "id name":
                return cell.row, cell.column
    return None


def merge_workbooks(centralized, single, name, output):
    """Replace `name`'s rows in `centralized` with the rows in `single`; save as `output`."""
    from copy import copy

    from openpyxl import load_workbook

    book = load_workbook(centralized)
    new = load_workbook(single)
    key = str(name).strip().casefold()
    for new_sheet in new.worksheets:
        if new_sheet.title not in book.sheetnames:
            continue
        sheet = book[new_sheet.title]
        found, found_new = _id_column(sheet), _id_column(new_sheet)
        if not found or not found_new:
            continue
        header_row, id_col = found
        new_header_row, new_id_col = found_new

        headers = {str(sheet.cell(header_row, c).value or "").strip(): c for c in range(1, sheet.max_column + 1)}
        headers.pop("", None)
        template = sheet.cell(header_row, sheet.max_column)
        column_of = {}
        for c in range(1, new_sheet.max_column + 1):
            heading = str(new_sheet.cell(new_header_row, c).value or "").strip()
            if not heading:
                continue
            if heading not in headers:  # a column only this ID has: add it at the end
                target = sheet.cell(header_row, sheet.max_column + 1, heading)
                target._style = copy(template._style)
                headers[heading] = target.column
            column_of[c] = headers[heading]

        new_rows = [r for r in range(new_header_row + 1, new_sheet.max_row + 1)
                    if str(new_sheet.cell(r, new_id_col).value or "").strip()]
        old_rows = [r for r in range(header_row + 1, sheet.max_row + 1)
                    if str(sheet.cell(r, id_col).value or "").strip().casefold() == key]
        insert_at = old_rows[0] if old_rows else None
        for r in reversed(old_rows):
            sheet.delete_rows(r)
        if insert_at is None:
            last = header_row
            for r in range(header_row + 1, sheet.max_row + 1):
                if any(sheet.cell(r, c).value not in (None, "") for c in range(1, sheet.max_column + 1)):
                    last = r
            insert_at = last + 1
        elif new_rows:
            sheet.insert_rows(insert_at, len(new_rows))
        for offset, r in enumerate(new_rows):
            for c, target_col in column_of.items():
                source = new_sheet.cell(r, c)
                target = sheet.cell(insert_at + offset, target_col, source.value)
                if source.has_style:  # styles belong to each workbook: copy the parts
                    target.number_format = source.number_format
                    target.font = copy(source.font)
                    target.fill = copy(source.fill)
                    target.border = copy(source.border)
                    target.alignment = copy(source.alignment)
        if sheet.auto_filter.ref:
            sheet.auto_filter.ref = sheet.dimensions
    book.save(output)
    from excel_dates import fix_date_columns
    fix_date_columns(output)  # older rows already in the centralized file get real dates too
