import contextlib
import io
import shutil
import subprocess
import tempfile
import unittest
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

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
        values = {(sheet.cell(row, 2).value, sheet.cell(row, 3).value): sheet.cell(row, 4).value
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
        self.assertEqual(book["Transactions"].auto_filter.ref, "B5:F8")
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

    @unittest.skipUnless(shutil.which("libreoffice"), "LibreOffice is needed to check calculated results")
    def test_calculated_totals_budgets_wildcards_and_edits(self):
        self.expenses = self.write("literal-categories.csv", "date,description,category,amount\n"
                                   "2026-01-01,Hosting,Soft*ware,10.10\n"
                                   "2026-01-02,Refund,Soft*ware,-0.10\n"
                                   "2026-01-03,Paper,SoftXware,20.00\n"
                                   "2026-02-01,Trip,Travel,5.00\n")
        self.budgets = self.write("limits.csv", "month,category,amount\n"
                                  "2026-01,Soft*ware,0.00\n2026-02,Equipment,15.00\n")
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
        self.assertEqual([summary[f"C{row}"].value for row in [6, 7]], [30, 5])
        category_totals = {summary.cell(row, 5).value: summary.cell(row, 6).value for row in range(6, 9)}
        self.assertEqual(category_totals, {"Soft*ware": 10, "SoftXware": 20, "Travel": 5})
        sheet = book["Budget"]
        budget_rows = {(sheet.cell(row, 2).value, sheet.cell(row, 3).value): row for row in range(6, 10)}
        row = budget_rows[("2026-01", "Soft*ware")]
        self.assertEqual([sheet.cell(row, col).value for col in [4, 5, 6, 7]], [0, 10, -10, "Over budget"])
        row = budget_rows[("2026-01", "SoftXware")]
        self.assertEqual(sheet.cell(row, 7).value, "No budget")
        row = budget_rows[("2026-02", "Equipment")]
        self.assertEqual(sheet.cell(row, 5).value, 0)
        for sheet in book:
            for cells in sheet:
                self.assertFalse(any(cell.data_type == "e" for cell in cells))
        book.close()
        editable = load_workbook(self.output)
        editable["Transactions"]["E6"] = 12.10
        editable["Budget"]["D6"] = 14
        edited = self.root / "edited.xlsx"
        editable.save(edited)
        editable.close()
        book = calculate(edited, "edited-calculated")
        self.assertEqual(book["Summary"]["C6"].value, 32)
        self.assertEqual(book["Budget"]["F6"].value, 2)
        book.close()


if __name__ == "__main__":
    unittest.main()
