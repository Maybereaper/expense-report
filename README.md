# Expense report

Turn expense CSV files into an Excel workbook with monthly totals, category summaries, and optional budgets by cost center.

![Generated expense report summary](docs/summary.svg)

## Try it

Requires Python 3.11 or newer:

```sh
git clone https://github.com/Maybereaper/expense-report.git
cd expense-report
python -m venv .venv
```

Activate with `source .venv/bin/activate` on Linux/macOS, or `.venv\Scripts\Activate.ps1` in Windows PowerShell. Then:

```sh
python -m pip install -r requirements.txt
python expense_report.py examples/expenses.csv --budgets examples/budgets.csv --output expense-report.xlsx
```

Open the result in Excel or LibreOffice Calc. The example contains 20 synthetic transactions totaling EUR 968.25 across Operations, Sales, and Engineering. It includes refunds, an unbudgeted purchase, and a zero budget.

| Sheet | Purpose |
| --- | --- |
| Summary | Monthly and category totals |
| Transactions | Sorted source rows with filters |
| Cost centers | Monthly spending by center, when named centers exist |
| Budget | Budget, actual, remaining amount, and status by month, center, and category |

Budget cells are editable. Blank means no budget; zero is an explicit limit of zero. Negative remaining amounts are over budget. [See the budget view](docs/budget.svg).

## Inputs

```csv
date,description,category,amount,cost_center
2026-11-04,Internet subscription,Utilities,35.00,Operations
2026-11-24,Hosting credit,Software,-5.00,Engineering
```

```csv
month,category,amount,cost_center
2026-11,Utilities,40.00,Operations
```

The trailing `cost_center` column is optional. Missing or blank centers become `Unassigned`; they are not company-wide budgets. Original CSV formats still work. See [input rules](docs/FORMAT.md).

Existing amounts and budgets recalculate after edits. Rebuild after adding rows or changing dates, categories, or centers: group lists and formula ranges are fixed at generation time.

## Tests and demo

```sh
python -m unittest discover -s tests -v
```

Tests cover parsing, refunds, literal formula-like text, cost-center isolation, failed writes, and missing versus zero budgets. With LibreOffice installed, a calculation test verifies results and edits, including long wildcard labels and distinct numeric-looking IDs. CI runs on Linux and Windows.

Successful [workflow runs](https://github.com/Maybereaper/expense-report/actions) include the calculated workbook, PDF, previews, and a silent 50-second MP4 in **sample-report**. The [walkthrough guide](docs/WALKTHROUGH.md) explains the demo and code.

## Implementation

The standard library handles parsing, dates, Decimal amounts, and the CLI. openpyxl is the only runtime dependency. Each sheet has a separate builder. Numeric helper IDs keep Excel matching literal for wildcards, long labels, and values such as `001` and `1`. Expand grouped columns to inspect those IDs.
