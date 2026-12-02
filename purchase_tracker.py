import csv
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from html.parser import HTMLParser
from io import BytesIO, StringIO
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from pyxlsb import open_workbook as open_binary_workbook
from xlrd import XL_CELL_DATE, XL_CELL_ERROR, error_text_from_code, open_workbook as open_legacy_workbook, xldate_as_datetime


MROBO = (
    "Lapu Id", "Company", "Lapu No", "Desc", "Rc Limit", "Count Limit",
    "Date", "Open Bal", "Purchase Bal", "Total Amount", "Total Roffer", "Close Bal",
)
REALROBO = (
    "date", "lapu_id", "lapu_no", "desc", "operator_id", "operator_name", "party",
    "count", "opening_balance", "purchase", "incentive", "total_amount",
    "total_offer", "closing_balance",
)
TOTAL_LABELS = {"total", "totals", "grand total"}
UPLOAD_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm", ".csv"}


class HtmlRows(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows = []
        self.row = None
        self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in {"td", "th"} and self.row is not None:
            self.cell = []

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in {"td", "th"} and self.cell is not None:
            self.row.append("".join(self.cell))
            self.cell = None
        elif tag == "tr" and self.row is not None:
            self.rows.append(self.row)
            self.row = None


def extract(rows, columns, provider, id_column, date_column, label_columns):
    expected = [column.casefold() for column in columns]
    indexes = None
    for number, row in rows:
        headers = [value.strip().casefold() for value in row]
        if columns == REALROBO:
            headers = [header.replace(" ", "_") for header in headers]
            if tuple(headers[:16]) == ("id_name", *REALROBO, "purchase"):
                # The Tracker's RealRobo sheet export adds a derived purchase after closing_balance.
                headers[15] = "derived_purchase"
        if all(column in headers for column in expected):
            if any(headers.count(column) != 1 for column in expected):
                raise ValueError(f"{provider} has duplicate required headers.")
            indexes = [headers.index(column) for column in expected]
            break
    if indexes is None:
        raise ValueError(f"{provider} does not contain the required Statistics Report headers.")

    records = []
    for number, row in rows:
        values = [row[index].strip() if index < len(row) else "" for index in indexes]
        if not any(values):
            continue
        if any(values[columns.index(label)].casefold() in TOTAL_LABELS for label in label_columns):
            continue
        if len(row) <= max(indexes) or not all(values[columns.index(key)] for key in (id_column, date_column)):
            raise ValueError(f"{provider} row {number} is incomplete. Check its date and LAPU ID.")
        records.append(values)
    if not records:
        raise ValueError(f"{provider} contains no detail rows.")
    return records


def worksheets(file, max_col=None, *, named=False):
    signature = file.read(8)
    file.seek(0)
    if signature.startswith(b"PK"):
        with ZipFile(file) as archive:
            binary = "xl/workbook.bin" in archive.namelist()
        file.seek(0)
        if binary:
            with open_binary_workbook(file) as workbook:
                for index in range(1, len(workbook.sheets) + 1):
                    with workbook.get_sheet(index) as sheet:
                        rows = ((row[0].r + 1, tuple(cell.v for cell in row[:max_col])) for row in sheet.rows(sparse=True))
                        yield (workbook.sheets[index - 1], rows) if named else rows
        else:
            workbook = load_workbook(file, read_only=True, data_only=True, keep_links=False)
            try:
                for sheet in workbook.worksheets:
                    rows = enumerate(sheet.iter_rows(max_col=max_col, values_only=True), 1)
                    yield (sheet.title, rows) if named else rows
            finally:
                workbook.close()
    elif signature.startswith(bytes.fromhex("D0 CF 11 E0")) or signature[:2].hex() in {"0900", "0902", "0904", "0908"}:
        workbook = open_legacy_workbook(file_contents=file.read(), on_demand=True)
        try:
            for index in range(workbook.nsheets):
                sheet = workbook.sheet_by_index(index)
                rows = (
                    (i + 1, tuple(
                        xldate_as_datetime(cell.value, workbook.datemode) if cell.ctype == XL_CELL_DATE
                        else error_text_from_code.get(cell.value, "#N/A") if named and cell.ctype == XL_CELL_ERROR
                        else cell.value
                        for cell in sheet.row_slice(i, end_colx=max_col)
                    ))
                    for i in range(sheet.nrows)
                )
                yield (sheet.name, rows) if named else rows
        finally:
            workbook.release_resources()
    else:
        raw = file.read()
        encoding = "utf-16" if raw.startswith((bytes.fromhex("FF FE"), bytes.fromhex("FE FF"))) else "utf-8-sig"
        decoded = raw.decode(encoding)
        if decoded.lstrip().startswith("<") and "<tr" in decoded.casefold():
            parser = HtmlRows()
            parser.feed(decoded)
            parser.close()
            rows = enumerate((row[:max_col] for row in parser.rows), 1)
        else:
            rows = enumerate(csv.reader(StringIO(decoded, newline=""), strict=True), 1)
        yield ("Sheet1", rows) if named else rows


def provider_records(mrobo, realrobo):
    results = []
    for content, columns, provider, id_column, date_column, labels in (
        (mrobo, MROBO, "MROBO", "Lapu Id", "Date", ("Lapu Id", "Date")),
        (realrobo, REALROBO, "RealROBO", "lapu_id", "date", ("date", "lapu_id", "desc", "operator_name", "party")),
    ):
        sheets = worksheets(BytesIO(content))
        try:
            rows = next(sheets)
            values = ((number, ["" if value is None else str(value) for value in row]) for number, row in rows)
            results.append(extract(values, columns, provider, id_column, date_column, labels))
        finally:
            sheets.close()
    return results


def provider_workbook(mrobo_records, realrobo_records):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, columns, records, numeric_start in (
        ("Mrobo", MROBO, mrobo_records, 7),
        ("RealRobo", REALROBO, realrobo_records, 7),
    ):
        sheet = workbook.create_sheet(title)
        sheet.append(columns)
        for row_number, record in enumerate(records, 2):
            for index, value in enumerate(record):
                cell = sheet.cell(row_number, index + 1)
                if not value:
                    continue
                if index >= numeric_start:
                    try:
                        number = float(value.replace(",", ""))
                        if float("-inf") < number < float("inf"):
                            cell.value = number
                            continue
                    except ValueError:
                        pass
                cell.value = value
                cell.data_type = "s"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for index, title in enumerate(columns, 1):
            sheet.column_dimensions[get_column_letter(index)].width = max(15, len(title) + 3)
    return workbook


def workbook_bytes(workbook):
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def provider_inputs(mrobo, realrobo):
    return workbook_bytes(provider_workbook(*provider_records(mrobo, realrobo)))


BANK_HEADERS = {
    "ICICI": ("transaction id", "value date", "description", "cr/dr", "transaction amount(inr)"),
    "ICICI (2)": ("transaction id", "value date", "description", "cr/dr", "transaction amount(inr)"),
    "HDFC": ("reference no", "date", "description", "withdrawal amt.", "deposit amt."),
    "IDFC": ("cheque no.", "transaction date", "particulars", "debit", "credit"),
}


def statement_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) or isinstance(value, str) and value.strip().replace(".", "", 1).isdigit():
        try:
            serial = float(value)
            if 1 <= serial <= 2958465:
                return from_excel(serial).date()
        except (ValueError, OverflowError):
            return None
    if isinstance(value, str):
        for pattern in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d %b %Y", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d-%m-%y"):
            try:
                return datetime.strptime(value.strip(), pattern).date()
            except ValueError:
                continue
    return None


def amount(value):
    if value is None or str(value).strip() in {"", "-"}:
        return Decimal(0)
    result = Decimal(str(value).replace(",", "").strip())
    if not result.is_finite():
        raise InvalidOperation
    return result


def bank_records(source, file, business_date):
    expected = BANK_HEADERS[source]
    icici = source.startswith("ICICI")
    sheets = worksheets(file, max_col=10)
    try:
        for rows in sheets:
            for number, row in rows:
                if number > 50:
                    break
                labels = {str(v).strip().casefold(): i for i, v in enumerate(row) if v is not None}
                if "decription" in labels:
                    labels.setdefault("description", labels["decription"])
                if all(label in labels for label in expected):
                    break
            else:
                continue
            if number > 50:
                continue
            reference, day, description, first, second = (labels[key] for key in expected)
            records = []
            found_date = False
            for number, row in rows:
                row = tuple(row) + (None,) * max(0, 10 - len(row))
                if statement_date(row[day]) != business_date:
                    continue
                found_date = True
                try:
                    if icici:
                        direction = str(row[first]).strip().casefold()
                        if direction in {"cr", "c", "credit"}:
                            continue
                        if direction not in {"dr", "d", "debit"}:
                            raise InvalidOperation
                        debit = amount(row[second])
                    else:
                        debit = amount(row[first])
                except InvalidOperation:
                    raise ValueError(f"{source} row {number} has an invalid debit amount or direction.") from None
                if debit:
                    records.append((number, row[reference], row[description], row[9 if icici else 7], debit))
            return found_date, records
        raise ValueError(f"{source} is missing its statement headers.")
    finally:
        sheets.close()


def daily_input_review(business_date, mrobo, realrobo, banks):
    mrobo_rows, realrobo_rows = provider_records(mrobo, realrobo)
    mrobo_rows = [row for row in mrobo_rows if statement_date(row[6]) == business_date]
    realrobo_rows = [row for row in realrobo_rows if statement_date(row[0]) == business_date]
    workbook = provider_workbook(mrobo_rows, realrobo_rows)
    review = workbook.create_sheet("Input Review", 0)
    review.append(["Purchase Tracker input review", business_date.isoformat()])
    review.append(["Source", "Rows for business date", "Review status"])
    for source, rows in (("MROBO", mrobo_rows), ("RealROBO", realrobo_rows)):
        review.append([source, len(rows), "Detail records found" if rows else "No detail records for this date"])
    results = {source: bank_records(source, file, business_date) for source, file in banks.items()}
    icici_keys = [
        {(str(ref).strip(), debit) for _, ref, _, _, debit in results[source][1] if ref}
        for source in ("ICICI", "ICICI (2)")
    ]
    overlap = icici_keys[0] & icici_keys[1]
    for source, (found_date, rows) in results.items():
        sheet = workbook.create_sheet(source)
        sheet.append(["Source row", "Reference", "Description", "Party allocation", "Debit", "Review"])
        for number, ref, desc, party, debit in rows:
            flags = []
            if party is None or str(party).strip().casefold() in {"", "0", "-", "n", "n/a", "#n/a"}:
                flags.append("Missing party allocation")
            if source.startswith("ICICI") and (str(ref).strip(), debit) in overlap:
                flags.append("Possible overlapping ICICI transaction")
            sheet.append([number, str(ref or ""), str(desc or ""), str(party or ""), float(debit), ", ".join(flags)])
            for cell in sheet[sheet.max_row][1:4]:
                cell.data_type = "s"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for index, width in enumerate((14, 23, 48, 30, 16, 48), 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        review.append([source, len(rows), "Debit rows" if found_date else "No statement records for this date"])
    review.append(["ICICI overlap", len(overlap), "Confirm account identity before combining payments"])
    review.append(["Output", None, "Input review for the selected day. Monthly Tracker figures are pending reconciliation."])
    for column, width in (("A", 32), ("B", 26), ("C", 90)):
        review.column_dimensions[column].width = width
    return workbook_bytes(workbook)
