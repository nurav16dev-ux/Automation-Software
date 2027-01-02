"""Download history in PostgreSQL: one row per download or fetch started from the hub.

Only the file's path and a short summary are saved (portal, ID, dates, status,
size, row count, who started it). The file itself stays in its folder.

In pgAdmin:  SELECT * FROM app.hub_downloads ORDER BY started_at DESC;
"""
from datetime import date, datetime
from pathlib import Path
import threading

from report_database import connect_db

SCHEMA_SQL = """
CREATE SCHEMA IF NOT EXISTS app;
CREATE TABLE IF NOT EXISTS app.hub_downloads (
    id bigserial PRIMARY KEY,
    job_id text,
    provider text NOT NULL,
    label text,
    operation text NOT NULL,
    account text,
    date_from date,
    date_to date,
    started_by text,
    started_at timestamptz,
    finished_at timestamptz NOT NULL DEFAULT now(),
    status text NOT NULL,
    detail text,
    file_path text,
    file_name text,
    file_size_bytes bigint,
    sheet_count integer,
    row_count integer
);
CREATE INDEX IF NOT EXISTS hub_downloads_started_idx ON app.hub_downloads (started_at DESC);
CREATE INDEX IF NOT EXISTS hub_downloads_provider_idx ON app.hub_downloads (provider, date_from);
"""

_schema_ready = False
_schema_lock = threading.Lock()


def ensure_schema():
    global _schema_ready
    if _schema_ready:
        return
    with _schema_lock:
        if _schema_ready:
            return
        with connect_db() as conn:
            conn.execute(SCHEMA_SQL)
        _schema_ready = True


def file_summary(path) -> dict:
    """Size, sheet count and data rows (heading row left out) of a saved workbook."""
    summary = {"file_path": None, "file_name": None, "file_size_bytes": None,
               "sheet_count": None, "row_count": None}
    if not path:
        return summary
    path = Path(path)
    summary["file_path"] = str(path)
    summary["file_name"] = path.name
    try:
        summary["file_size_bytes"] = path.stat().st_size
    except OSError:
        return summary
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return summary
    try:
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = book.worksheets
            summary["sheet_count"] = len(sheets)
            summary["row_count"] = sum(max((sheet.max_row or 0) - 1, 0) for sheet in sheets)
        finally:
            book.close()
    except Exception:
        pass  # file locked or unreadable: keep path and size only
    return summary


def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def _as_time(text):
    try:
        return datetime.fromisoformat(text) if text else None
    except (TypeError, ValueError):
        return None


def record(job_id, job: dict, *, provider, operation, account="", date_from=None, date_to=None,
           business_date=None):
    """Save one finished download. Never raises: a database problem must not fail the download."""
    row = file_summary(job.get("report") if job.get("status") == "completed" else None)
    start = _as_date(date_from) or _as_date(business_date)
    end = _as_date(date_to) or start
    try:  # local copy first: Today and Processing History still show it if the database is down
        import hub_runs
        finished = datetime.now().astimezone()
        hub_runs.save({"job_id": job_id, "provider": provider, "label": job.get("label"), "operation": operation,
                       "account": account or None, "date_from": start.isoformat() if start else None,
                       "date_to": end.isoformat() if end else None, "started_by": job.get("started_by"),
                       "started_at": _as_time(job.get("started_at")).astimezone().isoformat()
                       if _as_time(job.get("started_at")) else None,
                       "finished_at": finished.isoformat(timespec="seconds"),
                       "status": job.get("status") or "failed", "detail": (job.get("detail") or "")[:2000] or None,
                       "file_path": row["file_path"], "file_name": row["file_name"], "row_count": row["row_count"]})
    except Exception as error:
        print(f"Local run history was not saved: {error}")
    try:
        ensure_schema()
        with connect_db() as conn:
            conn.execute(
                "INSERT INTO app.hub_downloads (job_id, provider, label, operation, account, date_from, date_to, "
                "started_by, started_at, status, detail, file_path, file_name, file_size_bytes, sheet_count, "
                "row_count) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)",
                (job_id, provider, job.get("label"), operation, account or None, start, end,
                 job.get("started_by"), _as_time(job.get("started_at")), job.get("status") or "failed",
                 (job.get("detail") or "")[:2000] or None, row["file_path"], row["file_name"],
                 row["file_size_bytes"], row["sheet_count"], row["row_count"]))
        return True
    except Exception as error:
        print(f"Download history was not saved: {error}")
        return False
