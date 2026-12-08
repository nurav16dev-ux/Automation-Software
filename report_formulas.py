"""Keep every Main Report formula and typed value of a report run in PostgreSQL.

Each generated workbook's Main Report (rows 1-398, columns A-AR) is stored
cell by cell in ``app.report_cells``: ``kind`` is ``formula`` (the Excel
formula text), ``value`` (a typed number or text) or ``result`` is not stored
because calculated results already go to ``app.report_rows``.  The table is
created on first use.  ``latest_formulas`` returns the formulas of the last
completed run, so a report can be rebuilt or checked from the database.
"""

from datetime import date, datetime, time
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from report_database import connect_db

SHEET = "Main Report"
MAX_ROW = 398
MAX_COL = 44  # AR

DDL = (
    "CREATE TABLE IF NOT EXISTS app.report_cells ("
    " report_run_id BIGINT NOT NULL REFERENCES app.report_runs(id) ON DELETE CASCADE,"
    " sheet_name TEXT NOT NULL,"
    " cell_ref TEXT NOT NULL,"
    " row_number INTEGER NOT NULL,"
    " column_letter TEXT NOT NULL,"
    " kind TEXT NOT NULL CHECK (kind IN ('formula', 'value')),"
    " content TEXT NOT NULL,"
    " PRIMARY KEY (report_run_id, sheet_name, cell_ref))"
)


def _text(value):
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


def main_report_cells(content: bytes):
    """Yield (cell_ref, row, column, kind, text) for every non-empty Main Report cell."""
    book = load_workbook(BytesIO(content), read_only=True, data_only=False, keep_links=False)
    try:
        sheet = book[SHEET]
        for row_number, row in enumerate(
                sheet.iter_rows(min_row=1, max_row=MAX_ROW, max_col=MAX_COL, values_only=True), start=1):
            for column_number, value in enumerate(row, start=1):
                if value is None or value == "":
                    continue
                letter = get_column_letter(column_number)
                is_formula = isinstance(value, str) and value.startswith("=")
                yield (f"{letter}{row_number}", row_number, letter,
                       "formula" if is_formula else "value", _text(value))
    finally:
        book.close()


def save_report_cells(report_run_id: int, content: bytes) -> int:
    records = [(report_run_id, SHEET, *cell) for cell in main_report_cells(content)]
    with connect_db() as conn:
        conn.execute(DDL)
        conn.cursor().executemany(
            "INSERT INTO app.report_cells "
            "(report_run_id, sheet_name, cell_ref, row_number, column_letter, kind, content) "
            "VALUES (%s, %s, %s, %s, %s, %s, %s) ON CONFLICT DO NOTHING",
            records,
        )
    return len(records)


def latest_formulas():
    """Formulas of the most recent completed run, as {cell_ref: formula}."""
    with connect_db() as conn:
        conn.execute(DDL)
        rows = conn.execute(
            "SELECT c.cell_ref, c.content FROM app.report_cells c "
            "WHERE c.kind = 'formula' AND c.report_run_id = ("
            " SELECT r.id FROM app.report_runs r JOIN app.report_cells x ON x.report_run_id = r.id"
            " WHERE r.status IN ('completed', 'review') ORDER BY r.id DESC LIMIT 1)"
        ).fetchall()
    return dict(rows)
