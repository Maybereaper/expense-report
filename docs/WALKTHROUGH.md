# A short walkthrough

## Reproduce the demo

```sh
python expense_report.py examples/expenses.csv --budgets examples/budgets.csv --output expense-report.xlsx
```

The example contains 20 synthetic transactions and totals EUR 968.25. Open the workbook in Excel or LibreOffice Calc. A successful GitHub Actions run also packages a silent 50-second MP4, a PDF, and PNG/SVG previews in the `sample-report` artifact.

## What to show in 50 seconds

| Time | Screen | Point to explain |
| --- | --- | --- |
| 0–8 seconds | CSV input and command | One expense file and an optional budget file |
| 8–20 seconds | Summary | Monthly and category totals, including negative refunds |
| 20–30 seconds | Cost centers | Separate monthly spending for Operations, Sales, and Engineering |
| 30–42 seconds | Budget | Actual spending against the matching center/category budget; blank and zero mean different things |
| 42–50 seconds | Project and tests | Rebuild after changing groups; tests verify calculations and edits |

## Questions to be ready for

- Why Decimal? Input amounts and the CLI total use decimal arithmetic. Excel still receives numeric values and rounds calculated totals to cents.
- Why numeric group IDs? Excel criteria can interpret wildcards and numeric-looking text. IDs keep category and center matches literal.
- Why is a blank budget different from zero? Blank means no limit was supplied. Zero is a real limit, so positive spending exceeds it.
- What happens with a refund? A negative expense reduces the relevant month, category, and cost-center totals.
- What is the main limitation? Group lists and formula ranges are fixed at generation time. Editing an amount works; adding rows or changing labels needs a rebuild.
- How are the results checked? Unit tests validate inputs and file behavior. A LibreOffice integration test checks calculated totals and changes an expense and budget on a copy.

Walk through these using the actual workbook before recording your own narration. Describe what you understand and have verified.
