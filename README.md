# Expense report

A small Python command-line tool for turning expense CSV files into an Excel workbook. It groups spending by month and category, keeps refunds in the totals, and compares actual spending with optional monthly budgets.

## Run it

Requires Python 3.11 or newer.

```sh
git clone https://github.com/Maybereaper/expense-report.git
cd expense-report
python -m venv .venv
```

Activate the environment:

```sh
# Linux / macOS
source .venv/bin/activate

# Windows PowerShell
.venv\Scripts\Activate.ps1
```

Install the dependency and create the sample report:

```sh
python -m pip install -r requirements.txt
python expense_report.py examples/expenses.csv --budgets examples/budgets.csv --output expense-report.xlsx
```

Open the workbook in Excel or LibreOffice Calc. For a different currency label, pass `--currency USD` or another three-letter uppercase label. This does not convert amounts. Without `--budgets`, the report has only Summary and Transactions sheets.

## What the workbook contains

| Sheet | Contents |
| --- | --- |
| Summary | Monthly totals, category totals, and a grand total |
| Transactions | Sorted source rows, typed dates and amounts, and a filter |
| Budget | Budget, actual spending, remaining amount, and status for each month/category |

Amber budget cells are editable. A blank budget means **No budget**; a zero budget is an explicit limit of zero. Negative remaining amounts mean the category is over budget. The sample includes both cases and two refunds. All example records are synthetic.

Summary and budget formulas recalculate when you edit existing amounts. Rebuild the report after adding rows or changing dates/categories: the summary groups and formula ranges are created from the CSV inputs. Formula results appear after a spreadsheet application calculates the file; openpyxl itself does not calculate formulas.

## CSV format

Expense headers, in this order:

```csv
date,description,category,amount
2026-11-04,Internet subscription,Utilities,35.00
2026-11-24,Hosting credit,Software,-5.00
```

Optional budget headers:

```csv
month,category,amount
2026-11,Utilities,40.00
```

Dates use `YYYY-MM-DD`, months use `YYYY-MM`, and years start at 1900. Amounts use a decimal point, no thousands separator, up to seven integer digits and two decimal places. Scientific notation, non-finite values, and negative budgets are rejected. Each file can contain up to 50,000 records.

Use one currency and consistent category spelling across both files. Duplicate month/category budgets are rejected. Leading and trailing spaces are trimmed, UTF-8 files with a BOM are accepted, and descriptions containing commas must be quoted. Invalid input reports the filename and line number. Existing reports are protected unless you pass `--force`.

CSV text is stored as text in Excel, including values starting with `=`. Category names containing `*`, `?`, or `~` are matched literally in formulas. Money is parsed with Decimal; Excel receives numeric values, and summary results are rounded to two places. This is an expense summary, without tax calculations or currency conversion.

## Tests

```sh
python -m unittest discover -s tests -v
```

The tests cover parsing, refunds, unsafe formula-like text, workbook types, missing and zero budgets, and overwrite protection. An additional calculation test runs when LibreOffice is installed: it checks actual workbook results, literal wildcard categories, and recalculation after editing an amount and a budget.

GitHub Actions runs the suite on Linux and Windows. The Linux calculation job also produces a sample workbook and PDF/PNG previews; download **sample-report** from a successful [workflow run](https://github.com/Maybereaper/expense-report/actions).

## Why this structure

The tool uses the standard library for CSV parsing, dates, argument handling, and tests. openpyxl is its only runtime dependency. The report is deliberately small: one module, two input formats, and formulas that can be inspected in the workbook.
