# Input rules

Use UTF-8 CSV files, with or without a BOM. Headers must match the documented order. The optional `cost_center` column goes last. Blank lines are ignored. Leading and trailing spaces are trimmed. Quote descriptions containing commas.

- Dates: valid `YYYY-MM-DD`, from 1900 onward. Budget months: `YYYY-MM`.
- Amounts: decimal point, no thousands separator, up to seven integer digits and two decimal places. Negative expenses are refunds. Budgets cannot be negative.
- Descriptions, categories, and cost centers: 1–200 printable characters. Omitted or blank cost centers become `Unassigned`.
- Use consistent spelling and case. `Office` and `office` are rejected together. `001` and `1` remain distinct text labels.
- A budget is unique per month, category, and cost center. The same category can have different budgets in different centers.
- Each file supports up to 50,000 records. These limits keep totals within Excel's useful numeric precision.

## Workbook behavior

`--currency` changes the three-letter label only. Keep one currency per report. There is no exchange-rate conversion or tax calculation.

CSV text beginning with `=` stays text. Summary and budget formulas compare generated numeric IDs rather than raw labels. This avoids Excel wildcard matching and long-text criteria limits. Helper columns are grouped and hidden, and can be expanded for inspection.

Editing existing expense amounts or budgets recalculates the report in Excel or LibreOffice. Rebuild after adding rows or changing dates, categories, or centers. Reordering a complete transaction row is safe; editing its group label without rebuilding is not supported.

openpyxl writes formulas but cannot calculate their results. A newly generated file needs to be opened in a spreadsheet application. The CI sample is recalculated with LibreOffice before it is packaged. Native Microsoft Excel calculation has not been separately automated.

Existing output files are protected unless `--force` is supplied. A temporary file is saved next to the destination, then replaces it after a successful write. Input validation errors leave the existing report intact.
