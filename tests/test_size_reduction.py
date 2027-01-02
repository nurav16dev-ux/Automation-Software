"""The size reduction removes only empty formula rows, and steps back when unsure (needs Excel)."""
import json
import os
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / "generate_cutoff_report.ps1"
LAST = 10050  # formulas run past row 10,000, like the real report


def make_report(path, total="=SUM('Real Robo Today'!N:N)", extra=None, filtered=False):
    book = Workbook()
    main = book.active
    main.title = "Main Report"
    main["A5"] = total
    for name in ("Mrobotic Today", "Real Robo Today", "Bank_today", "Payment Details", "Real Robo Yesterday"):
        book.create_sheet(name)
    for name, column in (("Mrobotic Today", "M"), ("Real Robo Today", "N"), ("Bank_today", "H"),
                         ("Real Robo Yesterday", "N")):
        sheet = book[name]
        sheet["A1"] = "Head"
        for row in range(2, LAST + 1):
            sheet[f"{column}{row}"] = f"=H{row}*2" if column != "H" else f"=G{row}*2"
    if filtered:
        sheet = book["Real Robo Today"]
        sheet.auto_filter.ref = f"A1:N{LAST}"
        sheet.auto_filter.add_filter_column(0, ["x"])
        for row in range(2, LAST + 1, 2):
            sheet.row_dimensions[row].hidden = True
    if extra:
        book[extra[0]][extra[1]] = extra[2]
    book.save(path)


def build(folder, reduce=True, main_only=False, **options):
    folder = Path(folder)
    previous, data, output = folder / "previous.xlsx", folder / "in.json", folder / "out.xlsm"
    make_report(previous, **options)
    real = [["a", "b", "c", "d", 1, 2, 3, 10, 5, 6, 7, 8, 9]] * 3
    data.write_text(json.dumps({
        "mrobo_first_row": 2, "bank_first_row": 2, "mrobo": [["a", "b", "c", "d", 1, 2, 46000, 10, 5, 6, 7, 8]] * 3,
        "realrobo": real, "bank": [["a", "b", "c", 1, 2, 3, 4]] * 3,
        "formulas": [], "totals": [], "numbers": [], "blank": [], "values": []}), encoding="utf-8")
    done = run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPT),
                "-Previous", str(previous), "-Data", str(data), "-Output", str(output), *(["-Reduce"] if reduce else []), *(["-MainOnly", str(folder / "main.xlsx")] if main_only else [])],
               capture_output=True, text=True, errors="replace", timeout=150)
    if done.returncode:
        raise AssertionError(done.stderr[-1500:])
    size = Path(str(output) + ".size.json")
    size = json.loads(size.read_text(encoding="utf-8-sig")) if size.is_file() else None
    book = load_workbook(output)
    return size, {s.title: s for s in book}, load_workbook(output, data_only=True)["Main Report"]["A5"].value


@unittest.skipUnless(os.name == "nt", "needs Excel")
class SizeReductionTests(unittest.TestCase):
    def check(self, reduced, reason="", **options):
        with TemporaryDirectory() as folder:
            size, sheets, total = build(folder, **options)
        self.assertEqual(size["reduced"], reduced, size)
        self.assertIn(reason, size["reason"])
        kept = sheets["Real Robo Today"][f"N{LAST}"].value
        self.assertEqual(kept is None, reduced)
        self.assertTrue(str(sheets["Real Robo Today"]["N10000"].value).startswith("="))
        return sheets, total

    def test_empty_formula_rows_are_removed(self):
        _, total = self.check(True)
        self.assertEqual(total, 60)

    def test_data_below_the_kept_rows_keeps_the_full_report(self):
        sheets, _ = self.check(False, "Bank_today has data", extra=("Bank_today", "C10020", "a payment"))
        self.assertEqual(sheets["Bank_today"]["C10020"].value, "a payment")

    def test_changed_main_figures_keep_the_full_report(self):
        self.check(False, "figures changed", total="=COUNT('Real Robo Today'!N:N)")

    def test_filtered_tab(self):
        self.check(True, filtered=True)

    def test_without_the_option_nothing_is_removed(self):
        with TemporaryDirectory() as folder:
            size, sheets, _ = build(folder, reduce=False)
        self.assertIsNone(size)
        self.assertIsNotNone(sheets["Real Robo Today"][f"N{LAST}"].value)


@unittest.skipUnless(os.name == "nt", "needs Excel")
class MainReportOnlyTests(unittest.TestCase):
    def test_only_the_main_report_tab_with_the_same_figures(self):
        with TemporaryDirectory() as folder:
            _, sheets, total = build(folder, main_only=True, extra=("Main Report", "B5", "=A5+1"),
                                     total="=SUM('Real Robo Today'!N2:N9)")
            live = load_workbook(Path(folder) / "main.xlsx")
            values = load_workbook(Path(folder) / "main.xlsx", data_only=True)["Main Report"]
        self.assertEqual(live.sheetnames, ["Main Report"])
        self.assertIn("Real Robo Today", sheets)  # the full report keeps every tab
        self.assertEqual(live["Main Report"]["A5"].value, total)  # read another tab: now a number
        self.assertEqual(live["Main Report"]["B5"].value, "=A5+1")  # same tab: still a formula
        self.assertEqual(values["B5"].value, total + 1)

    def test_error_cells_stay_errors(self):
        with TemporaryDirectory() as folder:
            build(folder, main_only=True, total="=VLOOKUP(\"none\",'Payment Details'!A1:B5,2,0)")
            value = load_workbook(Path(folder) / "main.xlsx", data_only=True)["Main Report"]["A5"].value
        self.assertEqual(value, "#N/A")


if __name__ == "__main__":
    unittest.main()
