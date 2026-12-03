"""Turn an expense CSV into a monthly Excel report."""

import argparse
import csv
import re
import sys
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.properties import CalcProperties

MONEY_FORMAT = '#,##0.00;[Red](#,##0.00);0.00'
MAX_ROWS = 50_000


class InputError(ValueError):
    """An input file cannot be used to create a report."""


@dataclass(frozen=True)
class Expense:
    day: date
    description: str
    category: str
    amount: Decimal


@dataclass(frozen=True)
class Budget:
    month: str
    category: str
    amount: Decimal


def read_rows(path, columns):
    with Path(path).open(newline="", encoding="utf-8-sig") as source:
        reader = csv.DictReader(source, strict=True)
        try:
            if reader.fieldnames != columns:
                raise InputError(f"{path}: expected header {','.join(columns)}")
            for count, row in enumerate(reader, 1):
                location = f"{path}: line {reader.line_num}"
                if count > MAX_ROWS:
                    raise InputError(f"{location}: maximum {MAX_ROWS:,} rows")
                if None in row or any(value is None for value in row.values()):
                    raise InputError(f"{location}: incorrect number of columns")
                yield location, {key: value.strip() for key, value in row.items()}
        except csv.Error as error:
            raise InputError(f"{path}: line {reader.line_num}: {error}") from error


def money(value, location):
    if not re.fullmatch(r"-?\d{1,7}(?:\.\d{1,2})?", value):
        raise InputError(f"{location}: amount needs up to 7 integer digits and 2 decimal places")
    return Decimal(value)


def label(value, name, location):
    if not value or len(value) > 200 or any(ord(char) < 32 for char in value):
        raise InputError(f"{location}: {name} needs 1–200 printable characters")
    return value


def parse_date(value, location):
    try:
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
            raise ValueError
        day = date.fromisoformat(value)
        if day.year < 1900:
            raise ValueError
        return day
    except ValueError as error:
        raise InputError(f"{location}: expected a valid YYYY-MM-DD date from 1900 onward") from error


def load_expenses(path):
    expenses = []
    for location, row in read_rows(path, ["date", "description", "category", "amount"]):
        expenses.append(Expense(
            parse_date(row["date"], location),
            label(row["description"], "description", location),
            label(row["category"], "category", location),
            money(row["amount"], location),
        ))
    if not expenses:
        raise InputError(f"{path}: no expenses found")
    return sorted(expenses, key=lambda item: item.day)


def load_budgets(path):
    budgets = []
    seen = set()
    for location, row in read_rows(path, ["month", "category", "amount"]):
        if not re.fullmatch(r"\d{4}-\d{2}", row["month"]):
            raise InputError(f"{location}: month must use YYYY-MM")
        parse_date(row["month"] + "-01", location)
        category = label(row["category"], "category", location)
        key = (row["month"], category.casefold())
        if key in seen:
            raise InputError(f"{location}: duplicate month/category budget")
        seen.add(key)
        amount = money(row["amount"], location)
        if amount < 0:
            raise InputError(f"{location}: budget cannot be negative")
        budgets.append(Budget(row["month"], category, amount))
    if not budgets:
        raise InputError(f"{path}: no budgets found")
    return budgets


def put(sheet, row, column, value):
    cell = sheet.cell(row, column, value)
    # Untrusted CSV text must not become an Excel formula.
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def setup_sheet(book, name, title, headers, widths):
    sheet = book.create_sheet(name)
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "C6"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:5"
    sheet.column_dimensions["A"].width = 2
    put(sheet, 2, 2, title)
    put(sheet, 3, 2, name)
    sheet["B2"].font = Font(name="Helvetica Neue", size=14, bold=True, color="233B50")
    sheet.row_dimensions[2].height = 24
    for index, (header, width) in enumerate(zip(headers, widths), 2):
        cell = put(sheet, 5, index, header)
        cell.fill = PatternFill("solid", fgColor="F2F2F2")
        cell.font = Font(name="Helvetica Neue", size=10, bold=True, color="233B50")
        sheet.column_dimensions[cell.column_letter].width = width
        sheet.cell(2, index).border = Border(bottom=Side(style="thin", color="233B50"))
    return sheet


def category_criterion(reference):
    # SUMIF treats '*' and '?' as wildcards; categories must match literally.
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({reference},"~","~~"),"*","~*"),"?","~?")'


def create_report(expenses, budgets, currency, output):
    labels = {}
    for item in [*expenses, *budgets]:
        previous = labels.setdefault(item.category.casefold(), item.category)
        if previous != item.category:
            raise InputError(f"inconsistent category spelling: {previous!r} and {item.category!r}")
    book = Workbook()
    book.remove(book.active)
    book.calculation = CalcProperties(calcMode="autoNoTable", fullCalcOnLoad=True,
                                      iterate=True, iterateCount=100, iterateDelta=0.001)
    summary = setup_sheet(book, "Summary", f"Expense report · {currency}",
                          ["Month", "Expenses", "", "Category", "Expenses"], [15, 19, 4, 28, 19])
    transactions = setup_sheet(book, "Transactions", f"Recorded expenses · {currency}",
                               ["Date", "Description", "Category", "Amount", "Month"], [15, 48, 28, 19, 15])
    for row, expense in enumerate(expenses, 6):
        values = [expense.day, expense.description, expense.category,
                  float(expense.amount), expense.day.strftime("%Y-%m")]
        for column, value in enumerate(values, 2):
            put(transactions, row, column, value)
        transactions.cell(row, 2).number_format = "yyyy-mm-dd"
        transactions.cell(row, 5).number_format = MONEY_FORMAT
    last = len(expenses) + 5
    amounts = f"Transactions!$E$6:$E${last}"
    months = f"Transactions!$F$6:$F${last}"
    categories = f"Transactions!$D$6:$D${last}"
    month_names = sorted({item.day.strftime("%Y-%m") for item in expenses})
    category_names = sorted({item.category for item in expenses}, key=str.casefold)
    for row, month in enumerate(month_names, 6):
        put(summary, row, 2, month)
        summary.cell(row, 3, f'=ROUND(SUMIF({months},B{row},{amounts}),2)').number_format = MONEY_FORMAT
    for row, category in enumerate(category_names, 6):
        put(summary, row, 5, category)
        criterion = category_criterion(f"E{row}")
        summary.cell(row, 6, f'=ROUND(SUMIF({categories},{criterion},{amounts}),2)').number_format = MONEY_FORMAT
    total_row = max(len(month_names), len(category_names)) + 7
    put(summary, total_row, 2, "Total")
    summary.cell(total_row, 3, f"=ROUND(SUM(C6:C{len(month_names) + 5}),2)").number_format = MONEY_FORMAT
    put(summary, total_row + 2, 2, f"{len(expenses)} transactions · negative amounts are refunds.")
    put(summary, total_row + 3, 2, "One currency per file. Amounts are shown without conversion.")
    put(summary, total_row + 4, 2, "Rebuild after adding transactions or changing dates/categories.")
    transactions.auto_filter.ref = f"B5:F{last}"
    if budgets:
        sheet = setup_sheet(book, "Budget", f"Monthly category budgets · {currency}",
                            ["Month", "Category", "Budget", "Actual", "Remaining", "Status"], [15, 28, 19, 19, 19, 21])
        actual_keys = {(item.day.strftime("%Y-%m"), item.category) for item in expenses}
        limits = {(item.month, item.category): item.amount for item in budgets}
        for row, (month, category) in enumerate(sorted(actual_keys | limits.keys()), 6):
            put(sheet, row, 2, month)
            put(sheet, row, 3, category)
            if (month, category) in limits:
                put(sheet, row, 4, float(limits[month, category]))
            sheet.cell(row, 4).fill = PatternFill("solid", fgColor="FFF2CC")
            criterion = category_criterion(f"C{row}")
            sheet.cell(row, 5, f'=ROUND(SUMIFS({amounts},{months},B{row},{categories},{criterion}),2)')
            sheet.cell(row, 6, f'=IF(D{row}="","",ROUND(D{row}-E{row},2))')
            sheet.cell(row, 7, f'=IF(D{row}="","No budget",IF(F{row}<0,"Over budget","Within budget"))')
            for column in [4, 5, 6]:
                sheet.cell(row, column).number_format = MONEY_FORMAT
        put(sheet, sheet.max_row + 2, 2, "Amber cells are editable budgets. Blank = no budget; zero = a budget of zero.")
    for sheet in book:
        for row in sheet:
            for cell in row:
                if cell.row not in [2, 5]:
                    cell.font = Font(name="Helvetica Neue", size=10)
                numeric = cell.data_type in ["n", "f"]
                cell.alignment = Alignment(vertical="center", horizontal="right" if numeric else "left")
    book.active = 0
    # Save beside the destination, then replace it only after a successful write.
    temporary = None
    try:
        with NamedTemporaryFile(dir=Path(output).parent, suffix=".xlsx", delete=False) as target:
            temporary = Path(target.name)
        book.save(temporary)
        temporary.replace(output)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("expenses", type=Path, help="CSV: date,description,category,amount")
    parser.add_argument("--budgets", type=Path, help="CSV: month,category,amount")
    parser.add_argument("--output", type=Path, default=Path("expense-report.xlsx"))
    parser.add_argument("--currency", default="EUR", help="three-letter label; no conversion")
    parser.add_argument("--force", action="store_true", help="replace an existing report")
    args = parser.parse_args(argv)
    try:
        if not re.fullmatch(r"[A-Z]{3}", args.currency):
            raise InputError("currency must be three uppercase letters, e.g. EUR")
        if args.output.suffix.lower() != ".xlsx":
            raise InputError("output must have an .xlsx extension")
        if args.output.exists() and not args.force:
            raise InputError(f"{args.output}: already exists; use --force to replace it")
        inputs = [args.expenses] + ([args.budgets] if args.budgets else [])
        if args.output.resolve() in {path.resolve() for path in inputs}:
            raise InputError("output cannot replace an input file")
        expenses = load_expenses(args.expenses)
        budgets = load_budgets(args.budgets) if args.budgets else []
        create_report(expenses, budgets, args.currency, args.output)
    except (InputError, OSError, UnicodeError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
    total = sum((item.amount for item in expenses), Decimal("0.00"))
    print(f"Saved {args.output} · {len(expenses)} transactions · {args.currency} {total:,.2f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
