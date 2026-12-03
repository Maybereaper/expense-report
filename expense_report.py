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
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins
from openpyxl.workbook.properties import CalcProperties

MONEY_FORMAT = '#,##0.00;[Red](#,##0.00);0.00'
FONT = "Helvetica Neue"
DATA_ROW = 6
# Keep the largest supported report within Excel's useful numeric precision.
MAX_ROWS = 50_000
DEFAULT_CENTER = "Unassigned"


class InputError(ValueError):
    """An input file cannot be used to create a report."""


@dataclass(frozen=True)
class Expense:
    day: date
    description: str
    category: str
    amount: Decimal
    cost_center: str = DEFAULT_CENTER


@dataclass(frozen=True)
class Budget:
    month: str
    category: str
    amount: Decimal
    cost_center: str = DEFAULT_CENTER


def read_rows(path, columns):
    with Path(path).open(newline="", encoding="utf-8-sig") as source:
        reader = csv.DictReader(source, strict=True)
        try:
            if reader.fieldnames not in [columns, columns + ["cost_center"]]:
                raise InputError(f"{path}: expected header {','.join(columns)} with optional trailing cost_center")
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
    invalid = any(ord(char) < 32 or char in "\ufffe\uffff" for char in value)
    if not value or len(value) > 200 or invalid:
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
            label(row.get("cost_center") or DEFAULT_CENTER, "cost center", location),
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
        center = label(row.get("cost_center") or DEFAULT_CENTER, "cost center", location)
        key = (row["month"], category.casefold(), center.casefold())
        if key in seen:
            raise InputError(f"{location}: duplicate month/category/cost-center budget")
        seen.add(key)
        amount = money(row["amount"], location)
        if amount < 0:
            raise InputError(f"{location}: budget cannot be negative")
        budgets.append(Budget(row["month"], category, amount, center))
    if not budgets:
        raise InputError(f"{path}: no budgets found")
    return budgets


def label_ids(items, attribute):
    spellings = {}
    for item in items:
        value = getattr(item, attribute)
        previous = spellings.setdefault(value.casefold(), value)
        if previous != value:
            raise InputError(f"inconsistent {attribute} spelling: {previous!r} and {value!r}")
    return {value: index for index, value in enumerate(sorted(spellings.values(), key=str.casefold), 1)}


def put(sheet, row, column, value):
    cell = sheet.cell(row, column, value)
    # CSV text must stay text, including values beginning with '='.
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def setup_sheet(book, name, title, headers, widths):
    sheet = book.create_sheet(name)
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_margins = PageMargins(left=0.25, right=0.25, top=0.25, bottom=0.25)
    sheet.column_dimensions["A"].width = 2
    put(sheet, 2, 2, title)
    put(sheet, 3, 2, name)
    sheet.row_dimensions[2].height = 24
    for column, (header, width) in enumerate(zip(headers, widths), 2):
        cell = put(sheet, 5, column, header)
        if header:
            cell.fill = PatternFill("solid", fgColor="F2F2F2")
        sheet.column_dimensions[cell.column_letter].width = width
        sheet.cell(2, column).border = Border(bottom=Side(style="thin", color="CDD6DD"))
    return sheet


def expense_sum(ranges, **criteria):
    arguments = [ranges["amount"]]
    for field, reference in criteria.items():
        arguments.extend([ranges[field], reference])
    return '=ROUND(SUMIFS(' + ','.join(arguments) + '),2)'


def write_transactions(book, expenses, currency, category_ids, center_ids):
    sheet = setup_sheet(book, "Transactions", f"Recorded expenses ({currency})",
                        ["Date", "Description", "Category", "Amount", "Month", "Category ID", "Cost center", "Center ID"],
                        [15, 40, 26, 17, 15, 12, 23, 12])
    for row, item in enumerate(expenses, DATA_ROW):
        values = [item.day, item.description, item.category, float(item.amount),
                  item.day.strftime("%Y-%m"), category_ids[item.category], item.cost_center, center_ids[item.cost_center]]
        for column, value in enumerate(values, 2):
            put(sheet, row, column, value)
        sheet.cell(row, 2).number_format = "yyyy-mm-dd"
        sheet.cell(row, 5).number_format = MONEY_FORMAT
    last = len(expenses) + DATA_ROW - 1
    sheet.freeze_panes = "E6"
    sheet.print_title_rows = "1:5"
    sheet.auto_filter.ref = f"B5:I{last}"
    sheet.column_dimensions.group("G", hidden=True)
    sheet.column_dimensions.group("I", hidden=True)
    return {field: f"Transactions!${column}$6:${column}${last}"
            for field, column in [("amount", "E"), ("month", "F"), ("category", "G"), ("center", "I")]}


def write_summary(book, expenses, ranges, category_ids):
    sheet = book["Summary"]
    month_names = sorted({item.day.strftime("%Y-%m") for item in expenses})
    category_names = sorted({item.category for item in expenses}, key=str.casefold)
    for row, month in enumerate(month_names, DATA_ROW):
        put(sheet, row, 2, month)
        sheet.cell(row, 3, expense_sum(ranges, month=f"B{row}")).number_format = MONEY_FORMAT
    for row, category in enumerate(category_names, DATA_ROW):
        put(sheet, row, 5, category)
        put(sheet, row, 7, category_ids[category])
        sheet.cell(row, 6, expense_sum(ranges, category=f"G{row}")).number_format = MONEY_FORMAT
    total_row = max(len(month_names), len(category_names)) + DATA_ROW + 1
    put(sheet, total_row, 2, "Total")
    sheet.cell(total_row, 3, f"=SUM(C6:C{len(month_names) + 5})").number_format = MONEY_FORMAT
    for cell in sheet[total_row][1:3]:
        cell.border = Border(top=Side(style="thin", color="CDD6DD"))
    put(sheet, total_row + 2, 2, "Refunds")
    put(sheet, total_row + 2, 3, "Negative expenses")
    sheet.column_dimensions.group("G", hidden=True)


def write_cost_centers(book, expenses, currency, ranges, center_ids):
    sheet = setup_sheet(book, "Cost centers", f"Monthly cost-center expenses ({currency})",
                        ["Month", "Cost center", "Expenses", "Center ID"], [15, 28, 19, 12])
    keys = sorted({(item.day.strftime("%Y-%m"), item.cost_center) for item in expenses})
    for row, (month, center) in enumerate(keys, DATA_ROW):
        put(sheet, row, 2, month)
        put(sheet, row, 3, center)
        put(sheet, row, 5, center_ids[center])
        sheet.cell(row, 4, expense_sum(ranges, month=f"B{row}", center=f"E{row}")).number_format = MONEY_FORMAT
    sheet.freeze_panes = "D6"
    sheet.print_title_rows = "1:5"
    sheet.auto_filter.ref = f"B5:D{len(keys) + 5}"
    sheet.column_dimensions.group("E", hidden=True)


def write_budgets(book, expenses, budgets, currency, ranges, category_ids, center_ids):
    sheet = setup_sheet(book, "Budget", f"Monthly category budgets ({currency})",
                        ["Month", "Cost center", "Category", "Budget", "Actual", "Remaining", "Status", "Category ID", "Center ID"],
                        [15, 23, 26, 17, 17, 17, 19, 12, 12])
    actual_keys = {(item.day.strftime("%Y-%m"), item.cost_center, item.category) for item in expenses}
    limits = {(item.month, item.cost_center, item.category): item.amount for item in budgets}
    for row, (month, center, category) in enumerate(sorted(actual_keys | limits.keys()), DATA_ROW):
        for column, value in [(2, month), (3, center), (4, category), (9, category_ids[category]), (10, center_ids[center])]:
            put(sheet, row, column, value)
        if (month, center, category) in limits:
            put(sheet, row, 5, float(limits[month, center, category]))
        sheet.cell(row, 5).fill = PatternFill("solid", fgColor="FFF2CC")
        sheet.cell(row, 6, expense_sum(ranges, month=f"B{row}", category=f"I{row}", center=f"J{row}"))
        sheet.cell(row, 7, f'=IF(E{row}="","",ROUND(E{row}-F{row},2))')
        sheet.cell(row, 8, f'=IF(E{row}="","No budget",IF(G{row}<0,"Over budget","Within budget"))')
        for column in [5, 6, 7]:
            sheet.cell(row, column).number_format = MONEY_FORMAT
    last = sheet.max_row
    sheet.conditional_formatting.add(f"G6:H{last}", FormulaRule(
        formula=['AND($E6<>"",$G6<0)'], fill=PatternFill("solid", fgColor="FCE4D6"), font=Font(color="9C0006")))
    sheet.freeze_panes = "E6"
    sheet.print_title_rows = "1:5"
    sheet.auto_filter.ref = f"B5:H{last}"
    sheet.column_dimensions.group("I", "J", hidden=True)


def format_workbook(book):
    for sheet in book:
        for row in sheet:
            for cell in row:
                title = cell.row == 2
                header = cell.row == 5
                cell.font = Font(name=FONT, size=14 if title else 10,
                                 bold=title or header or sheet.cell(cell.row, 2).value == "Total", color="233B50" if title or header else "222222")
                alignment = "center" if header else "right" if cell.data_type in ["n", "f"] else "left"
                if sheet.title == "Transactions" and cell.column == 6 and cell.row >= DATA_ROW:
                    alignment = "center"
                cell.alignment = Alignment(vertical="center", horizontal=alignment)
            if row[0].row >= 5:
                sheet.row_dimensions[row[0].row].height = 14
        # Long labels stay readable without shrinking the report font.
        for row in sheet.iter_rows(min_row=DATA_ROW):
            height = 14
            for cell in row:
                if cell.data_type == "s" and cell.value:
                    width = sheet.column_dimensions[cell.column_letter].width
                    lines = max(1, (len(cell.value) + int(width) - 1) // int(width))
                    if lines > 1:
                        cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)
                        height = max(height, 14 * lines)
            sheet.row_dimensions[row[0].row].height = height
        sheet.print_area = f"B2:{sheet.cell(sheet.max_row, sheet.max_column).coordinate}"


def save_report(book, output):
    temporary = None
    try:
        with NamedTemporaryFile(dir=Path(output).parent, suffix=".xlsx", delete=False) as target:
            temporary = Path(target.name)
        book.save(temporary)
        temporary.replace(output)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def create_report(expenses, budgets, currency, output):
    items = [*expenses, *budgets]
    category_ids = label_ids(items, "category")
    center_ids = label_ids(items, "cost_center")
    book = Workbook()
    book.remove(book.active)
    # These reports have no circular formulas.
    book.calculation = CalcProperties(calcMode="autoNoTable", fullCalcOnLoad=True, iterate=False)
    setup_sheet(book, "Summary", f"Expense report ({currency})",
                ["Month", "Expenses", "", "Category", "Expenses", "Category ID"], [15, 19, 4, 28, 19, 12])
    ranges = write_transactions(book, expenses, currency, category_ids, center_ids)
    write_summary(book, expenses, ranges, category_ids)
    if any(item.cost_center != DEFAULT_CENTER for item in items):
        write_cost_centers(book, expenses, currency, ranges, center_ids)
    if budgets:
        write_budgets(book, expenses, budgets, currency, ranges, category_ids, center_ids)
    format_workbook(book)
    book.active = 0
    save_report(book, output)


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
