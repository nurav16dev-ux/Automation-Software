"""Persistence helpers for Daily Stock Report runs."""

from datetime import date, datetime, time
from hashlib import sha256
import json
import os
import re
import shutil
from pathlib import Path
from decimal import Decimal
from io import BytesIO

import psycopg
from psycopg.types.json import Jsonb
from openpyxl import load_workbook


BASE = Path(__file__).resolve().parent
REPORT_STORAGE = BASE / "data" / "daily_stock"
FILE_TYPES = {
    "mrobo": "mrobo",
    "realrobo": "realrobo",
    "payments": "bank",
    "previous_report": "previous_report",
}
ERROR_VALUES = {"#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NUM!", "#NAME?", "#NULL!"}


def connect_db():
    required = ("PGHOST", "PGPORT", "PGDATABASE", "PGUSER", "PGPASSWORD")
    missing = [name for name in required if not os.environ.get(name)]
    if missing:
        raise RuntimeError("Database settings are missing from the portal .env file.")
    return psycopg.connect(
        host=os.environ["PGHOST"],
        port=int(os.environ["PGPORT"]),
        dbname=os.environ["PGDATABASE"],
        user=os.environ["PGUSER"],
        password=os.environ["PGPASSWORD"],
        connect_timeout=8,
    )


def create_report_run(business_date: date, cutoff_time: time) -> int:
    with connect_db() as conn:
        row = conn.execute(
            "INSERT INTO app.report_runs (business_date, cutoff_time, status) "
            "VALUES (%s, %s, 'validating') RETURNING id",
            (business_date, cutoff_time),
        ).fetchone()
        return row[0]


def _extend_file_type_check(conn):
    """Permit the optional previous-report input in the existing file table."""
    definition = conn.execute(
        "SELECT pg_get_constraintdef(oid) FROM pg_constraint "
        "WHERE conrelid = 'app.report_files'::regclass "
        "AND conname = 'report_files_source_type_check'"
    ).fetchone()
    if definition and "previous_report" not in definition[0]:
        conn.execute(
            "ALTER TABLE app.report_files DROP CONSTRAINT report_files_source_type_check"
        )
        conn.execute(
            "ALTER TABLE app.report_files ADD CONSTRAINT report_files_source_type_check "
            "CHECK (source_type IN ('mrobo', 'realrobo', 'bank', 'previous_report'))"
        )


def save_input_files(report_run_id: int, uploads: dict, filenames: dict):
    run_dir = REPORT_STORAGE / str(report_run_id)
    run_dir.mkdir(parents=True, exist_ok=True)
    records = []
    for slot, data in uploads.items():
        source_type = FILE_TYPES[slot]
        suffix = Path(filenames[slot]).suffix.lower()
        stored_name = source_type + (suffix if suffix else ".bin")
        path = run_dir / stored_name
        path.write_bytes(data)
        records.append((
            report_run_id,
            source_type,
            Path(filenames[slot]).name,
            path.relative_to(BASE).as_posix(),
            sha256(data).hexdigest(),
            len(data),
        ))
    with connect_db() as conn:
        _extend_file_type_check(conn)
        conn.cursor().executemany(
            "INSERT INTO app.report_files "
            "(report_run_id, source_type, original_filename, storage_key, sha256, file_size_bytes, validation_status) "
            "VALUES (%s, %s, %s, %s, %s, %s, 'valid')",
            records,
        )
    return run_dir


def _number(value):
    if isinstance(value, bool) or value is None or value == "":
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    return None


def _json_value(value):
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    return str(value)


REPORTS_ROOT = Path.home() / "Desktop" / "DAILY REPORT STORE"
DAY_FOLDERS_ROOT = Path.home() / "Desktop" / "Daily Stock Reports"  # where reports were saved until 02-01-2027


def report_folder(day) -> Path:
    """Desktop\\Daily Stock Reports\\2026\\12 December\\30-12-2026"""
    return DAY_FOLDERS_ROOT / f"{day:%Y}" / f"{day:%m} {day:%B}" / f"{day:%d-%m-%Y}"


def _free_path(folder: Path, filename: str) -> Path:
    """Same name if it can be written; otherwise "name (2).xlsm" and so on (e.g. the old file is open in Excel)."""
    path = folder / filename
    stem, suffix, n = path.stem, path.suffix, 2
    while True:
        try:
            with open(path, "ab"):
                return path
        except OSError:
            path = folder / f"{stem} ({n}){suffix}"
            n += 1
            if n > 50:
                raise


OLD_VERSIONS = "Old versions"


FOLDER_SETTING = BASE / "data" / "daily_stock_folder.json"  # the folder chosen on the Hub page
WORKING_NAME = re.compile(r"daily stock report .*\d{2}-\d{2}-\d{4}.*\.xlsm", re.I)


def default_stock_folder() -> Path:
    return REPORTS_ROOT / "DAILY STOCK REPORT"


def daily_stock_folder() -> Path:
    """Holds only the latest Daily stock report: the file the team edits and the next report starts from."""
    try:
        return Path(json.loads(FOLDER_SETTING.read_text(encoding="utf-8"))["folder"])
    except FileNotFoundError:
        return default_stock_folder()


def set_daily_stock_folder(text: str) -> Path:
    """Use another folder. Refused when reports could not be saved there or many files would be moved."""
    text = text.strip().strip('"').strip()
    if re.match(r"[a-z]{2,}:", text, re.I):
        raise ValueError("This is a web link. Paste the folder path from File Explorer, for example D:\\Reports\\Daily Stock.")
    folder = Path(text)
    if not text or not folder.is_absolute():
        raise ValueError("Paste the full folder path, for example D:\\Reports\\Daily Stock.")
    if folder.is_file():
        raise ValueError("This is a file. Paste the path of the folder it is in.")
    if folder != default_stock_folder():
        if not folder.is_dir():
            raise ValueError(f"The folder {folder} was not found on this PC.")
        reports = working_files(folder)
        if len(reports) > 1:
            raise ValueError(f"This folder has {len(reports)} Daily stock reports. Choose a folder that has only "
                             "the latest one, or an empty folder.")
        test = folder / ".rupeebiz-write-test.tmp"
        try:
            test.write_bytes(b"")
            test.unlink()
        except OSError:
            raise ValueError(f"The portal cannot save files in {folder}.") from None
    FOLDER_SETTING.parent.mkdir(parents=True, exist_ok=True)
    FOLDER_SETTING.write_text(json.dumps({"folder": str(folder)}), encoding="utf-8")
    return folder


def month_folder(root: Path, day) -> Path:
    return root / f"{day:%Y}" / f"{day:%m} {day:%B}"


def working_files(folder=None):
    """The Daily stock reports now in the Daily Stock folder (normally one). Other files there are never touched."""
    folder = folder or daily_stock_folder()
    return [p for p in folder.glob("*.xlsm") if WORKING_NAME.fullmatch(p.name)] if folder.is_dir() else []


def is_locked(path: Path) -> bool:
    """True while the file is open in Excel."""
    try:
        with open(path, "r+b"):
            return False
    except FileNotFoundError:
        return False
    except OSError:
        return True


def _keep_old(path: Path, folder: Path, always_mark=False) -> Path:
    """Move a replaced report to ``folder``; nothing there is ever overwritten. An open file is copied."""
    folder.mkdir(parents=True, exist_ok=True)
    mark = f" (replaced {datetime.now():%d-%m-%Y %I-%M %p})"
    target, n = folder / (path.stem + (mark if always_mark else "") + path.suffix), 1
    while target.exists():
        target = folder / f"{path.stem}{mark}{f' {n}' if n > 1 else ''}{path.suffix}"
        n += 1
    try:
        path.rename(target)
    except OSError:
        shutil.copy2(path, target)
    return target


def _record_output(report_run_id, path, content):
    with connect_db() as conn:
        conn.execute(
            "INSERT INTO app.report_outputs "
            "(report_run_id, filename, storage_key, sha256, file_size_bytes) "
            "VALUES (%s, %s, %s, %s, %s)",
            (report_run_id, path.name, str(path),
             sha256(content).hexdigest(), len(content)),
        )


def _put(content: bytes, folder: Path, filename: str, replaced) -> Path:
    """Write the new file completely, then move the replaced ones away, then give it its name."""
    folder.mkdir(parents=True, exist_ok=True)
    part = folder / (filename + ".part")
    part.write_bytes(content)
    try:
        for old, old_folder, mark in replaced:
            _keep_old(old, old_folder, mark)
        path = folder / filename
        if path.exists():  # still there because it is open in Excel
            path = _free_path(folder, filename)
        part.replace(path)
    finally:
        part.unlink(missing_ok=True)
    return path


def save_daily_stock(report_run_id: int, label: str, content: bytes, day) -> Path:
    """DAILY STOCK REPORT\\Daily stock report 02-01-2027 4 PM.xlsm; the report it replaces goes to Old versions."""
    folder = daily_stock_folder()
    old = month_folder(folder / OLD_VERSIONS, day)
    path = _put(content, folder, f"Daily stock report {day:%d-%m-%Y} {label}.xlsm",
                [(p, old, False) for p in working_files()])
    _record_output(report_run_id, path, content)
    return path


def save_main_only(report_run_id: int, label: str, content: bytes, day) -> Path:
    """MAIN REPORTS\\Main report 02-01-2027 4 PM.xlsx; a replaced one goes to Old versions."""
    folder, name = REPORTS_ROOT / "MAIN REPORTS", f"Main report {day:%d-%m-%Y} {label}.xlsx"
    replaced = [(folder / name, month_folder(folder / OLD_VERSIONS, day), True)] if (folder / name).exists() else []
    path = _put(content, folder, name, replaced)
    _record_output(report_run_id, path, content)
    return path


def save_report_output(report_run_id: int, filename: str, content: bytes, run_dir: Path, day=None):
    """Other report files: on the Desktop, in a folder per year, month and day."""
    if day is None:
        match = re.search(r"(\d{2})-(\d{2})-(\d{4})", filename)
        day = date(int(match[3]), int(match[2]), int(match[1])) if match else date.today()
    folder = report_folder(day)
    folder.mkdir(parents=True, exist_ok=True)
    path = _free_path(folder, filename)
    path.write_bytes(content)
    _record_output(report_run_id, path, content)
    return path


def save_main_report_rows(report_run_id: int, content: bytes) -> int:
    book = load_workbook(BytesIO(content), read_only=True, data_only=True, keep_links=False)
    try:
        if "Main Report" not in book.sheetnames:
            raise ValueError("Generated workbook does not contain a Main Report sheet.")
        sheet = book["Main Report"]
        with connect_db() as conn:
            party_ids = {
                str(name).strip().casefold(): party_id
                for party_id, name in conn.execute(
                    "SELECT id, display_name FROM app.parties WHERE is_active = TRUE"
                ).fetchall()
            }
        rows_to_save = []
        issues = []
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=5, max_row=min(sheet.max_row or 398, 398),
                            min_col=1, max_col=42, values_only=False),
            start=5,
        ):
            values = [cell.value for cell in row]
            party_name = values[6]
            if not isinstance(party_name, str) or not party_name.strip():
                continue
            party_name = party_name.strip()
            party_id = party_ids.get(party_name.casefold())
            rows_to_save.append((
                report_run_id, row_number, party_id, party_name, values[1],
                _number(values[14]), _number(values[15]), _number(values[16]),
                _number(values[17]), _number(values[18]), _number(values[19]),
                _number(values[20]), _number(values[21]), _number(values[22]),
                _number(values[23]), _number(values[24]), _number(values[25]),
                _number(values[31]), _number(values[32]), _number(values[35]),
                _json_value(values[36]) if values[36] is not None else None,
                _json_value(values[28]) if values[28] is not None else None,
                _json_value(values[41]) if values[41] is not None else None,
                Jsonb({"entered_billing": _json_value(values[32])}),
                Jsonb({"billing_formula": _json_value(values[31])}),
            ))
            for cell in row:
                if cell.data_type == "e" or (isinstance(cell.value, str) and cell.value in ERROR_VALUES):
                    issues.append((report_run_id, "excel_formula_error", "error",
                                   f"Main Report cell {cell.coordinate} contains {cell.value}."))
        if not rows_to_save:
            raise ValueError("No party rows were found in the generated Main Report.")
        with connect_db() as conn:
            conn.cursor().executemany(
                "INSERT INTO app.report_rows "
                "(report_run_id, row_number, party_id, party_name_snapshot, operator_name_snapshot, "
                "closing_balance, receivable, yesterday_sale, today_sale, sales_ratio, yesterday_diff, "
                "today_payment, amount_to_receive, purchase_received, bf_balance_diff, current_diff, "
                "adjusted_diff, required_billing, entered_billing, final_payment, digit_rule_result, "
                "vendor_status, finance_remark, manual_fields, calculated_fields) "
                "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)",
                rows_to_save,
            )
            if issues:
                conn.cursor().executemany(
                    "INSERT INTO app.report_issues (report_run_id, issue_code, severity, message) "
                    "VALUES (%s, %s, %s, %s)", issues,
                )
        return len(issues)
    finally:
        book.close()


def finish_report_run(report_run_id: int, issue_count: int = 0):
    status = "review" if issue_count else "completed"
    with connect_db() as conn:
        conn.execute(
            "UPDATE app.report_runs SET status = %s, completed_at = CURRENT_TIMESTAMP, error_message = NULL WHERE id = %s",
            (status, report_run_id),
        )


def fail_report_run(report_run_id: int | None, message: str):
    if report_run_id is None:
        return
    try:
        with connect_db() as conn:
            conn.execute(
                "UPDATE app.report_runs SET status = 'failed', completed_at = CURRENT_TIMESTAMP, error_message = %s WHERE id = %s",
                (message[:4000], report_run_id),
            )
            conn.execute(
                "INSERT INTO app.report_issues (report_run_id, issue_code, severity, message) "
                "VALUES (%s, 'generation_failed', 'error', %s)",
                (report_run_id, message[:4000]),
            )
    except Exception:
        # Preserve the original generation failure if PostgreSQL is also unavailable.
        pass
