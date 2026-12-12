# Sales Report Automator

Turn a folder of messy Excel and CSV sales files into one clean, formatted Excel report with a single command.

**Before:** many files from different people, with different column names, `$` signs in numbers, duplicate rows, blank rows and typos.
**After:** one `sales_report.xlsx` with an overview, summaries by region, product and month, and all cleaned data. It takes seconds instead of an afternoon of copy-pasting.

![Before and after: messy files become one clean report](docs/before-after.png)

## What it does

- Merges every `.xlsx` and `.csv` file in a folder
- Recognizes common header variations (`Qty` → `quantity`, `Order Date` → `date`, `Territory` → `region`, …)
- Cleans data: fixes number formats like `$1,299.00`, trims and capitalizes names, and removes duplicates, blank rows and invalid dates
- Skips files that aren't sales data and reports which ones, without crashing
- Builds formatted sheets: **Overview**, **By Region**, **By Product**, **By Month**, **All Data**
- Styles the report with colored headers, currency formatting, auto-sized columns, filters and frozen header rows

## Quick start

```bash
pip install -r requirements.txt
python make_sample_data.py          # creates demo files in sample_data/
python report.py sample_data        # writes sales_report.xlsx
python report.py sample_data -o november.xlsx   # custom output name
```

Example output:

```
  SKIPPED contacts.csv: missing columns: date, region, product, quantity, unit_price
  loaded  east_november.xlsx
  loaded  north_september.csv
  loaded  south_october.xlsx

Done: 119 rows, $201,126.00 revenue -> sales_report.xlsx
```

The generated report (By Product sheet):

![Sales report preview](docs/sales-report-preview.png)

## Customizing

- **Different columns:** edit `REQUIRED_COLUMNS` and `COLUMN_ALIASES` at the top of `report.py`.
- **New summaries:** add a table to `build_summaries()`, and it becomes a new sheet automatically.
- **Run it on a schedule:** use Windows Task Scheduler or cron so the report builds itself every week.

## Tech

Python 3.10+, pandas, openpyxl.

---

*Need something like this for your own spreadsheets? I build custom Python automations for Excel, CSV and reporting tasks.*
