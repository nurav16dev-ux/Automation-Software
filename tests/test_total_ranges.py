"""Main Report totals must cover their whole block, and text amounts must become numbers."""
from io import BytesIO
import unittest

from openpyxl import Workbook

from formula_rules import planned_totals, text_number


def report(api_last=204, l12="\t77040", v204=None):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main Report"
    for row in range(5, 152):
        sheet.cell(row, 7, f"Party {row}")
    sheet["O2"], sheet["Q2"] = "=SUBTOTAL(9,O5:O151)", "=SUBTOTAL(9,P5:P151)"
    sheet["L12"], sheet["AB10"], sheet["T20"] = l12, "1,00,000", "(500)"
    sheet["G152"], sheet["G154"] = "Total", "API Vendor"
    sheet["L152"], sheet["J152"] = "=SUM(L10:L80)", "=SUBTOTAL(9,J6:J150)"
    sheet["T152"], sheet["AG152"] = "=SUM(T5:T151)", "=AG120/4"
    for row in range(155, api_last + 1):
        sheet.cell(row, 7, f"Api {row}")
    total = api_last + 1
    sheet["V204"] = v204
    sheet[f"G{total}"] = "TOTAL"
    sheet[f"T{total}"], sheet[f"U{total}"], sheet[f"V{total}"] = "=SUM(T155:T203)", "=SUM(U155:U203)+500", 1234
    out = BytesIO()
    book.save(out)
    return out.getvalue()


class TotalRangeTests(unittest.TestCase):
    def test_ranges_and_numbers(self):
        plan = [{"cell": "T205", "formula": "=SUM(T155:T203)", "party": "TOTAL", "strict": False},
                {"cell": "O10", "formula": "=1", "party": "x", "strict": False},
                {"cell": "V205", "formula": "=SUM(V155:V203)", "party": "TOTAL", "strict": False}]
        rest, totals, numbers, left = planned_totals(report(), plan)
        self.assertEqual({t["cell"]: t["formula"] for t in totals}, {
            "L152": "=SUM(L5:L151)", "J152": "=SUBTOTAL(9,J5:J151)",
            "T205": "=SUM(T155:T204)", "U205": "=SUM(U155:U204)+500"})
        self.assertEqual([p["cell"] for p in rest], ["O10", "V205"])  # typed V205 is left to the rules step
        self.assertEqual({n["cell"]: n["value"] for n in numbers}, {"L12": 77040, "AB10": 100000, "T20": -500})
        self.assertEqual(left, [{"cell": "AG152", "formula": "=AG120/4"}])

    def test_pasted_total_becomes_formula(self):
        plan = [{"cell": "V205", "formula": "=SUM(V155:V203)", "party": "TOTAL", "strict": False}]
        for amount, fixed in ((1234, True), (1000, False)):
            _, totals, _, _ = planned_totals(report(v204=amount), plan)
            self.assertEqual("V205" in [t["cell"] for t in totals], fixed)

    def test_added_party_and_stale_rule(self):
        plan = [{"cell": "T207", "formula": "=SUM(T155:T203)", "party": "TOTAL", "strict": True}]
        _, totals, _, _ = planned_totals(report(api_last=206), plan)
        self.assertIn("=SUM(T155:T206)", [t["formula"] for t in totals])

    def test_text_number(self):
        for text, number in (("\t77040", 77040), ("\u00a01,00,000 ", 100000), ("(1,500.5)", -1500.5), ("-20", -20)):
            self.assertEqual(text_number(text), number)
        for text in ("Not Paid", "-", "", "5%", "31/12/26", "12 A", 5, None):
            self.assertIsNone(text_number(text))


if __name__ == "__main__":
    unittest.main()
