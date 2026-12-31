"""Persistence helpers for Daily Stock Report runs."""

from datetime import date, datetime, time
from hashlib import sha256
import os
import re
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


REPORTS_ROOT = Path.home() / "Desktop" / "Daily Stock Reports"


def report_folder(day) -> Path:
    """Desktop\\Daily Stock Reports\\2026\\12 December\\30-12-2026"""
    return REPORTS_ROOT / f"{day:%Y}" / f"{day:%m} {day:%B}" / f"{day:%d-%m-%Y}"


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


def save_report_output(report_run_id: int, filename: str, content: bytes, run_dir: Path, day=None):
    """The finished report is saved only on the Desktop, in a folder per year, month and day."""
    if day is None:
        match = re.search(r"(\d{2})-(\d{2})-(\d{4})", filename)
        day = date(int(match[3]), int(match[2]), int(match[1])) if match else date.today()
    folder = report_folder(day)
    folder.mkdir(parents=True, exist_ok=True)
    path = _free_path(folder, filename)
    path.write_bytes(content)
    with connect_db() as conn:
        conn.execute(
            "INSERT INTO app.report_outputs "
            "(report_run_id, filename, storage_key, sha256, file_size_bytes) "
            "VALUES (%s, %s, %s, %s, %s)",
            (report_run_id, path.name, str(path),
             sha256(content).hexdigest(), len(content)),
        )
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
