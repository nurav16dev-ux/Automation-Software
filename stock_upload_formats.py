from io import BytesIO
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

from purchase_tracker import worksheets


EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm"}


def stock_workbook_bytes(content, slot):
    """Normalize non-XML formats and active provider files without opening uploads in Excel."""
    if content.startswith(b"PK"):
        try:
            with ZipFile(BytesIO(content)) as archive:
                parts = {name.casefold() for name in archive.namelist()}
                types = archive.read("[Content_Types].xml") if "[content_types].xml" in parts else b""
        except BadZipFile:
            raise ValueError(f"The {slot} workbook is damaged.") from None
        if "xl/workbook.xml" in parts:
            has_active_content = any(
                "vbaproject" in part or part.startswith(("xl/querytables/", "xl/macrosheets/", "xl/externallinks/"))
                or part == "xl/connections.xml" for part in parts
            )
            if slot not in {"mrobo", "realrobo"} or (
                not has_active_content and b"macroEnabled" not in types and b"template.main" not in types
            ):
                return content
        elif "xl/workbook.bin" not in parts:
            raise ValueError(f"The {slot} upload is not an Excel workbook.")
    elif not (content.startswith(bytes.fromhex("D0 CF 11 E0")) or content[:2].hex() in {"0900", "0902", "0904", "0908"}
              or content.lstrip().startswith(b"<")):
        raise ValueError(f"The {slot} upload is not a readable Excel workbook.")

    output = Workbook(write_only=True)
    width = 390 if slot == "payments" else 60
    sources = worksheets(BytesIO(content), max_col=width, named=True)
    try:
        for title, rows in sources:
            if slot == "previous_report" and title not in {"Main Report", "Mrobotic Today", "Real Robo Today"}:
                continue
            sheet = output.create_sheet(title)
            prior = 0
            for number, row in rows:
                if slot == "previous_report" and title == "Main Report" and number > 398:
                    break
                values = tuple(row)
                end = next((i for i in range(len(values), 0, -1) if values[i - 1] not in (None, "")), 0)
                if not end:
                    continue
                for _ in range(prior + 1, number):
                    sheet.append([])
                cells = []
                for value in values[:end]:
                    if isinstance(value, str):
                        cell = WriteOnlyCell(sheet, value=value)
                        cell.data_type = "e" if value in {"#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NUM!", "#NAME?", "#NULL!"} else "s"
                        cells.append(cell)
                    else:
                        cells.append(value)
                sheet.append(cells)
                prior = number
    finally:
        sources.close()
    if not output.worksheets:
        raise ValueError(f"The {slot} workbook has no required worksheet.")
    result = BytesIO()
    output.save(result)
    return result.getvalue()
