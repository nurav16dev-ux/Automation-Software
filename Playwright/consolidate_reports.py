
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import sys
sys.path.insert(0, str(Path(__file__).resolve().parent / "DailyReport"))
from report_paths import REPORTS_ROOT  # dynamic save folder (this PC's Desktop)


# =========================================================
# CONFIGURATION
# =========================================================

BASE_FOLDER = REPORTS_ROOT / "RealRobo_Reports"

OUTPUT_FILE = (
    BASE_FOLDER / "RealRobo_Statistics_Centralized.xlsx"
)

MAX_ACCOUNT_SLOTS = 30


# =========================================================
# CONSOLIDATE CSV REPORTS
# =========================================================

def consolidate_reports():

    print("\n" + "=" * 65)
    print("REALROBO CENTRALIZED STATISTICS REPORT")
    print("=" * 65)

    all_headers = []
    all_rows = []
    account_counts = []

    for number in range(1, MAX_ACCOUNT_SLOTS + 1):

        account_name = f"Account_{number:02d}"

        account_folder = (
            BASE_FOLDER / account_name / "Statistics"
        )

        print(f"\nProcessing {account_name}...")

        if not account_folder.exists():

            print("Folder not found. Skipping.")
            account_counts.append((account_name, 0, "MISSING"))
            continue

        csv_files = sorted(
            account_folder.glob("*.csv"),
            key=lambda file: file.stat().st_mtime,
            reverse=True
        )

        if not csv_files:

            print("No CSV report found.")
            account_counts.append((account_name, 0, "MISSING"))
            continue

        # Use the latest downloaded report for this account.
        report_file = csv_files[0]

        print("Reading:", report_file.name)

        account_row_count = 0

        try:

            with open(
                report_file,
                "r",
                newline="",
                encoding="utf-8-sig"
            ) as file:

                reader = csv.reader(file)

                headers = next(reader, None)

                if not headers:
                    raise ValueError("CSV has no header row.")

                headers = [
                    header.strip() if header else ""
                    for header in headers
                ]

                # Keep all columns in first-seen order.
                for header in headers:

                    if header and header not in all_headers:
                        all_headers.append(header)

                for row in reader:

                    # Ignore completely empty rows.
                    if not any(value.strip() for value in row):
                        continue

                    row_data = {}

                    for index, header in enumerate(headers):

                        if not header:
                            continue

                        row_data[header] = (
                            row[index]
                            if index < len(row)
                            else ""
                        )

                    all_rows.append(
                        (account_name, row_data)
                    )

                    account_row_count += 1

            print(
                f"{account_name}: "
                f"{account_row_count} records collected."
            )

            account_counts.append(
                (account_name, account_row_count, "SUCCESS")
            )

        except Exception as error:

            print(f"Error processing {account_name}: {error}")

            account_counts.append(
                (account_name, account_row_count, "ERROR")
            )

    # =====================================================
    # CREATE CENTRALIZED EXCEL
    # =====================================================

    if not all_headers:

        print("\nNo report data found. Excel not created.")
        return

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Statistics"

    # First column is ID Name.
    sheet.append(["ID Name"] + all_headers)

    # Append all account data vertically.
    for account_name, row_data in all_rows:

        output_row = [account_name]

        for header in all_headers:
            output_row.append(row_data.get(header, ""))

        sheet.append(output_row)

    # =====================================================
    # FORMAT EXCEL
    # =====================================================

    for cell in sheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_cells in sheet.columns:

        column_letter = get_column_letter(
            column_cells[0].column
        )

        max_length = max(
            (
                len(str(cell.value))
                for cell in column_cells
                if cell.value is not None
            ),
            default=12
        )

        sheet.column_dimensions[
            column_letter
        ].width = min(max(max_length + 2, 12), 35)

    workbook.save(OUTPUT_FILE)
    workbook.close()

    # =====================================================
    # FINAL SUMMARY
    # =====================================================

    print("\n" + "=" * 65)
    print("CONSOLIDATION COMPLETED")
    print("=" * 65)

    print("\nACCOUNT-WISE RECORD COUNT")

    for account_name, count, status in account_counts:

        print(
            f"{account_name} => {status} | Rows: {count}"
        )

    print("\nAccount slots checked:", MAX_ACCOUNT_SLOTS)
    print("Total consolidated records:", len(all_rows))
    print("Excel file:", OUTPUT_FILE)

    print("\nSUCCESS: Centralized Excel report created!")


# =========================================================
# RUN
# =========================================================

if __name__ == "__main__":
    consolidate_reports()
