# Excel Report Merger

A Python command-line tool that reads several Excel sales files from a folder,
cleans them, merges them, and saves one Excel report with sales summaries.

Small businesses often keep monthly sales in separate Excel files with
slightly different layouts. This tool handles the usual inconsistencies so
nobody has to copy and paste them together by hand.

## What it does
- Reads every `.xlsx` file in a folder (ignores Excel's temporary `~$` files)
- Standardizes column names, so `Qty`, `quantity` and `Quantity ` all become `Quantity`
- Removes completely empty rows and exact duplicate rows
- Trims extra spaces in product names, so `"Notebook "` and `"Notebook"` match
- Converts dates to real dates and quantity/price to numbers
- Adds a `Total` column (Quantity x Price) and sales summaries per month and per product
- Saves everything to one Excel file with `--output`
- Skips files with missing required columns and tells you which ones
- Continues if one file is unreadable instead of crashing

## Status
Cleaning, merging, Excel report output and automated tests work. Not implemented yet:
- Safe handling of rows that look duplicated but are real sales (see below)

## Requirements
- Python 3
- `pandas` and `openpyxl`

```bash
python -m pip install -r requirements.txt
```

## Usage

Generate three fake sample files (they contain deliberate problems):

```bash
python generate_sample_data.py
```

Preview the result in the terminal (nothing is saved):

```bash
python merger.py sample_data
```

Save the report as an Excel file (sheets: Merged data, By month, By product):

```bash
python merger.py sample_data --output output/report.xlsx
```

## Example output

```
sales_feb.xlsx: 15 -> 15 rows after cleaning
sales_jan.xlsx: 16 -> 15 rows after cleaning
sales_mar.xlsx: 15 -> 15 rows after cleaning

Total rows after merging: 45

Sales per month:
  Month  Quantity  Total
2026-01        91   6950
2026-02        79  15020
2026-03        79  11640

Sales per product:
  Product  Quantity  Total
 Backpack        39  13650
Desk Lamp        49  10780
USB Flash        28   4200
 Notebook        66   2970
 Pen Pack        67   2010
```
## Running the tests

```bash
python -m pip install pytest
python -m pytest -v
```

## Sample data
`generate_sample_data.py` creates fake data only. Each file has a different
problem to clean:

| File | Problem |
|---|---|
| `sales_jan.xlsx` | One duplicated row |
| `sales_feb.xlsx` | Different column names (`Qty`, `Product Name`) and extra spaces in product names |
| `sales_mar.xlsx` | Clean (an empty row was planned, but Excel does not save fully empty rows) |

## Design decision: duplicate rows
The tool removes rows that are **exactly identical**. This is useful when the
same record was pasted twice, but it can be wrong for sales data: two different
customers may legitimately buy the same product, quantity and price on the same
day, and those are two real sales.

Because of this, the result should be checked against the source files before
it is used for decisions such as accounting. Files with a unique ID column (for
example an invoice number) can be handled safely by treating that column as
part of the row. This is not implemented yet.

## Other limitations
- Dates that cannot be understood become empty values without a warning.
- Only `.xlsx` files are read (not `.xls` or `.csv`).
- Expected columns: Date, Product, Quantity, Price. Other names need to be
  added to the `COLUMN_NAMES` dictionary in `merger.py`.
- Values in the report are fixed numbers, not live Excel formulas. If you edit
  the `Merged data` sheet by hand, the summary sheets do not update.

## Author
Mahdi, [GitHub](https://github.com/mahdiabdi-dev)