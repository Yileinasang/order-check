# OrderCheck

Clean one order per row from an Excel or CSV export. Each row goes into one of two Excel sheets. **Accepted** contains standardized records. **Review** keeps the source values, row numbers and reasons for inspection.

![Summary of the sample run](OrderCheck-01.png)

## Run locally

Use Python 3.12 with Tk for the desktop interface. From the project folder, run these commands in PowerShell on Windows.

~~~powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe orders.py --demo
.\.venv\Scripts\python.exe -m unittest -v
~~~

With the environment active, run `python orders.py` for the desktop interface or `python orders.py "path/to/orders.xlsx"` for a specific file. Each run writes a new timestamped workbook next to the input. Keep real data outside the repository.

## Inspect the demo

[Sample CSV](sample.csv) · [Example workbook](example-output.xlsx)

Of 530 synthetic records, 480 pass. Review holds 25 redundant copies, 10 rows with conflicting order IDs, 10 invalid amounts and 5 invalid dates. In a copy of the sample, change the amount on row 6 from $99.00 to $40.50 and rerun. Row 5 should pass, and row 6 should be flagged as its duplicate.

![Examples of records requiring review](OrderCheck-02.png)

## Input rules

Use trusted UTF-8 comma-delimited CSV or the first sheet of a values-only XLSX file. Exactly four headers are required in any order.

| Header | Rule |
| --- | --- |
| Order ID | Store as text to preserve leading zeros. Leading and trailing whitespace is removed and letters are uppercased. |
| Customer | Required. Repeated whitespace is collapsed. |
| Date | Excel date or YYYY-MM-DD or YYYY/MM/DD. |
| Amount | Nonnegative USD, up to two decimals. Optional USD or dollar prefix. |

For identical valid records the first passes. If normalized values disagree for the same ID, all affected rows go to review. Blank rows are skipped. Refunds, multiple currencies and multi-line orders need different rules.

This personal demo uses synthetic data and was developed with AI assistance.
