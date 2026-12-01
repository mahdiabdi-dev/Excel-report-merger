# Excel-report-merger# Excel Report Merger

A Python command-line tool that reads several Excel sales files from a folder,
cleans them, and merges them into one table.

Small businesses often keep monthly sales in separate Excel files with
slightly different layouts. This tool handles the usual inconsistencies so
nobody has to copy and paste them together by hand.

## What it does
- Reads every `.xlsx` file in a folder (ignores Excel's temporary `~$` files)
- Standardizes column names, so `Qty`, `quantity` and `Quantity ` all become `Quantity`
- Removes completely empty rows and exact duplicate rows
- Trims extra spaces in product names, so `"Notebook "` and `"Notebook"` match
- Converts the `Date` column to real dates
- Skips files with missing required columns and tells you which ones
- Continues if one file is unreadable instead of crashing

## Status
Cleaning and merging work. The merged table is currently **printed in the
terminal only**. Not implemented yet:
- Saving the result to an Excel file
- A summary report (for example, total sales per month or per product)
- Automated tests

## Requirements
- Python 3
- `pandas` and `openpyxl`

```bash
python -m pip install pandas openpyxl
```

## Usage

Generate three fake sample files (they contain deliberate problems):

```bash
python generate_sample_data.py
```

Run the merger on a folder:

```bash
python merger.py sample_data
```

## Example output

```
sales_feb.xlsx: 15 -> 15 rows after cleaning
sales_jan.xlsx: 16 -> 15 rows after cleaning
sales_mar.xlsx: 15 -> 15 rows after cleaning

Total rows after merging: 45
Products found: ['Backpack', 'Desk Lamp', 'Notebook', 'Pen Pack', 'USB Flash']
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

## Author
Mahdi, [GitHub](https://github.com/mahdiabdi-dev)