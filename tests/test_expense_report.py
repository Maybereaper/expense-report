import contextlib
import csv
import io
import shutil
import subprocess
import tempfile
import unittest
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from expense_report import InputError, create_report, load_budgets, load_expenses, main


class ExpenseReportTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.expenses = self.write("expenses.csv", "date,description,category,amount\n"
                                   "2026-02-01,Hosting,Software,0.20\n"
                                   "2026-01-01,Paper,Office,0.10\n"
                                   "2026-01-03,Refund,Office,-0.02\n")
        self.budgets = self.write("budgets.csv", "month,category,amount\n"
                                  "2026-01,Office,0.00\n"
                                  "2026-02,Travel,15.00\n")
        self.output = self.root / "report.xlsx"

    def write(self, name, text):
        path = self.root / name
        path.write_text(text, encoding="utf-8")
        return path

    def run_cli(self, *arguments):
        with contextlib.redirect_stdout(io.StringIO()) as out, contextlib.redirect_stderr(io.StringIO()) as err:
            result = main([str(self.expenses), "--output", str(self.output), *map(str, arguments)])
        return result, out.getvalue(), err.getvalue()

    def build(self):
        create_report(load_expenses(self.expenses), load_budgets(self.budgets), "EUR", self.output)
        return load_workbook(self.output)

    def test_money_is_exact_and_refunds_are_retained(self):
        rows = load_expenses(self.expenses)
        self.assertEqual(rows[0].day, date(2026, 1, 1))
        self.assertEqual(sum(item.amount for item in rows), Decimal("0.28"))

    def test_invalid_rows_report_the_line(self):
        for row in ["2026-02-30,Paper,Office,2", "2026-1-01,Paper,Office,2",
                    "2026-01-01,Paper,Office,NaN", "2026-01-01,Paper,Office,1.001",
                    "2026-01-01,Paper,Office,1e3", "2026-01-01,Paper,Office,10000000",
                    "2026-01-01,Paper,,2", "2026-01-01,Paper,Office",
                    "2026-01-01,Paper,Office,2,extra"]:
            with self.subTest(row=row):
                path = self.write("bad.csv", "date,description,category,amount\n" + row + "\n")
                with self.assertRaisesRegex(InputError, "line 2"):
                    load_expenses(path)

    def test_empty_and_incorrect_headers_are_rejected(self):
        for text in ["", "amount,date,description,category\n", "date,description,category,amount\n"]:
            with self.subTest(text=text), self.assertRaises(InputError):
                load_expenses(self.write("empty.csv", text))

    def test_utf8_bom_and_quoted_commas(self):
        path = self.write("quoted.csv", '\ufeffdate,description,category,amount\n2026-01-01,"Paper, pens",Office,12.50\n')
        self.assertEqual(load_expenses(path)[0].description, "Paper, pens")

    def test_invalid_budgets_are_rejected(self):
        for rows in ["2026-13,Office,1\n", "2026-01,Office,-1\n",
                     "2026-01,Office,1\n2026-01,office,2\n"]:
            with self.subTest(rows=rows), self.assertRaises(InputError):
                load_budgets(self.write("bad-budget.csv", "month,category,amount\n" + rows))

    def test_missing_budget_is_not_zero(self):
        book = self.build()
        sheet = book["Budget"]
        values = {(sheet.cell(row, 2).value, sheet.cell(row, 4).value): sheet.cell(row, 5).value
                  for row in range(6, 9)}
        self.assertEqual(values[("2026-01", "Office")], 0)
        self.assertIsNone(values[("2026-02", "Software")])
        self.assertEqual(values[("2026-02", "Travel")], 15)
        book.close()

    def test_csv_formulas_remain_literal_text(self):
        path = self.write("literal.csv", 'date,description,category,amount\n2026-01-01,=1+1,=A1,2\n')
        create_report(load_expenses(path), [], "EUR", self.output)
        book = load_workbook(self.output)
        for address in ["C6", "D6"]:
            self.assertEqual(book["Transactions"][address].data_type, "s")
        self.assertEqual(book["Transactions"]["C6"].value, "=1+1")
        book.close()

    def test_workbook_has_typed_dates_and_numbers(self):
        book = self.build()
        self.assertEqual(book.sheetnames, ["Summary", "Transactions", "Budget"])
        self.assertIsInstance(book["Transactions"]["B6"].value, datetime)
        self.assertEqual(book["Transactions"]["E6"].value, 0.1)
        self.assertEqual(book["Summary"]["C6"].data_type, "f")
        self.assertEqual(book["Transactions"].auto_filter.ref, "B5:I8")
        self.assertFalse(book["Summary"].sheet_view.showGridLines)
        book.close()

    def test_cli_and_overwrite_protection(self):
        result, out, err = self.run_cli("--budgets", self.budgets)
        self.assertEqual(result, 0, err)
        self.assertIn("EUR 0.28", out)
        original = self.output.read_bytes()
        result, _, err = self.run_cli()
        self.assertEqual(result, 1)
        self.assertIn("--force", err)
        self.assertEqual(self.output.read_bytes(), original)
        self.assertEqual(self.run_cli("--force")[0], 0)

    def test_invalid_cli_input_does_not_create_output(self):
        self.expenses.write_text("bad header\n", encoding="utf-8")
        result, _, err = self.run_cli()
        self.assertEqual(result, 1)
        self.assertIn("expected header", err)
        self.assertFalse(self.output.exists())

    def test_inconsistent_category_case_is_rejected(self):
        path = self.write("case.csv", "date,description,category,amount\n"
                          "2026-01-01,Paper,Office,1\n2026-01-02,Pen,office,2\n")
        with self.assertRaisesRegex(InputError, "inconsistent category"):
            create_report(load_expenses(path), [], "EUR", self.output)

    def test_optional_cost_centers_and_legacy_defaults(self):
        self.assertTrue(all(item.cost_center == "Unassigned" for item in load_expenses(self.expenses)))
        path = self.write("centers.csv", "date,description,category,amount,cost_center\n"
                          "2026-01-01,Paper,Office,2,Operations\n2026-01-02,Pen,Office,1,\n")
        rows = load_expenses(path)
        self.assertEqual([item.cost_center for item in rows], ["Operations", "Unassigned"])
        create_report(rows, [], "EUR", self.output)
        book = load_workbook(self.output)
        self.assertIn("Cost centers", book.sheetnames)
        self.assertFalse(book.calculation.iterate)
        book.close()

    def test_budgets_are_unique_within_each_cost_center(self):
        path = self.write("centers-budget.csv", "month,category,amount,cost_center\n"
                          "2026-01,Office,10,Operations\n2026-01,Office,20,Sales\n")
        self.assertEqual(len(load_budgets(path)), 2)
        with path.open("a", encoding="utf-8") as target:
            target.write("2026-01,office,30,operations\n")
        with self.assertRaisesRegex(InputError, "duplicate"):
            load_budgets(path)

    def test_invalid_xml_characters_and_long_labels_are_rejected(self):
        for category in ["a" * 201, "invalid\ufffe"]:
            with self.subTest(category=category), self.assertRaises(InputError):
                path = self.write("bad-label.csv", "date,description,category,amount\n"
                                  f"2026-01-01,Paper,{category},2\n")
                load_expenses(path)

    def test_failed_save_keeps_the_existing_report(self):
        self.output.write_bytes(b"original report")
        with patch("expense_report.Workbook.save", side_effect=OSError("disk full")):
            result, _, err = self.run_cli("--force")
        self.assertEqual(result, 1)
        self.assertIn("disk full", err)
        self.assertEqual(self.output.read_bytes(), b"original report")
        self.assertEqual(list(self.root.glob("*.xlsx")), [self.output])

    @unittest.skipUnless(shutil.which("libreoffice"), "LibreOffice is needed to check calculated results")
    def test_calculated_totals_budgets_literal_labels_and_edits(self):
        long_category = "*" * 200
        rows = [
            ["2026-01-01", "Hosting", long_category, "10.10", "001"],
            ["2026-01-02", "Refund", long_category, "-0.10", "001"],
            ["2026-01-03", "Paper", "1", "20.00", "1"],
            ["2026-01-04", "Pen", "001", "2.00", "001"],
            ["2026-01-08", "Shared category in another center", "1", "3.00", "001"],
            ["2026-01-05", "Question", "?", "0.30", "Other"],
            ["2026-01-06", "Tilde", "~", "0.40", "Other"],
            ["2026-01-07", "Literal error label", "#VALUE!", "0.50", "Other"],
            ["2026-02-01", "Trip", "Travel", "5.00", "B"],
        ]
        with self.expenses.open("w", newline="", encoding="utf-8") as target:
            writer = csv.writer(target)
            writer.writerow(["date", "description", "category", "amount", "cost_center"])
            writer.writerows(rows)
        with self.budgets.open("w", newline="", encoding="utf-8") as target:
            writer = csv.writer(target)
            writer.writerow(["month", "category", "amount", "cost_center"])
            writer.writerows([["2026-01", long_category, "0.00", "001"],
                              ["2026-01", "1", "25.00", "1"], ["2026-02", "Equipment", "15.00", "B"]])
        self.build().close()

        def calculate(source, folder):
            destination = self.root / folder
            destination.mkdir()
            result = subprocess.run(["libreoffice", "--headless", "--convert-to", "xlsx",
                                     "--outdir", str(destination), str(source)],
                                    capture_output=True, text=True, timeout=60)
            self.assertEqual(result.returncode, 0, result.stderr)
            return load_workbook(destination / source.name, data_only=True)

        book = calculate(self.output, "calculated")
        summary = book["Summary"]
        self.assertEqual([summary[f"C{row}"].value for row in [6, 7]], [36.2, 5])
        category_totals = {summary.cell(row, 5).value: summary.cell(row, 6).value for row in range(6, 13)}
        self.assertEqual(category_totals, {long_category: 10, "1": 23, "001": 2, "?": 0.3,
                                          "~": 0.4, "#VALUE!": 0.5, "Travel": 5})
        centers = book["Cost centers"]
        center_totals = {(centers.cell(row, 2).value, centers.cell(row, 3).value): centers.cell(row, 4).value
                         for row in range(6, centers.max_row + 1)}
        self.assertEqual(center_totals[("2026-01", "001")], 15)
        self.assertEqual(center_totals[("2026-01", "1")], 20)
        sheet = book["Budget"]
        budget_rows = {(sheet.cell(row, 2).value, sheet.cell(row, 3).value, sheet.cell(row, 4).value): row
                       for row in range(6, sheet.max_row + 1)}
        long_row = budget_rows[("2026-01", "001", long_category)]
        self.assertEqual([sheet.cell(long_row, col).value for col in [5, 6, 7, 8]], [0, 10, -10, "Over budget"])
        row = budget_rows[("2026-01", "1", "1")]
        self.assertEqual(sheet.cell(row, 6).value, 20)
        row = budget_rows[("2026-01", "001", "001")]
        self.assertEqual(sheet.cell(row, 8).value, "No budget")
        row = budget_rows[("2026-02", "B", "Equipment")]
        self.assertEqual(sheet.cell(row, 6).value, 0)
        for sheet in book:
            for cells in sheet:
                self.assertFalse(any(cell.data_type == "e" for cell in cells))
        book.close()
        editable = load_workbook(self.output)
        editable["Transactions"]["E6"] = 12.10
        editable["Budget"].cell(long_row, 5, 14)
        edited = self.root / "edited.xlsx"
        editable.save(edited)
        editable.close()
        book = calculate(edited, "edited-calculated")
        self.assertEqual(book["Summary"]["C6"].value, 38.2)
        self.assertEqual(book["Budget"].cell(long_row, 7).value, 2)
        self.assertEqual(book["Cost centers"]["D6"].value, 17)
        book.close()


if __name__ == "__main__":
    unittest.main()
