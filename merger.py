from pathlib import Path
import argparse

import pandas as pd

# Maps the different column names we may find to one standard name
COLUMN_NAMES = {
    "date": "Date",
    "product": "Product",
    "product name": "Product",
    "quantity": "Quantity",
    "qty": "Quantity",
    "price": "Price",
}
REQUIRED = ["Date", "Product", "Quantity", "Price"]


def read_files(folder):
    """Read every .xlsx file in a folder. Returns a list of (file name, table)."""
    folder = Path(folder)
    if not folder.is_dir():
        print(f"Folder not found: {folder}")
        return []

    tables = []
    for file in sorted(folder.glob("*.xlsx")):
        if file.name.startswith("~$"):  # temp file Excel creates while a file is open
            continue
        try:
            tables.append((file.name, pd.read_excel(file)))
        except Exception as error:
            print(f"Could not read {file.name}: {error}")
    return tables


def clean_table(table):
    """Standardize column names, remove empty and duplicate rows, trim spaces."""
    table = table.copy()

    # 1. standard column names (also removes extra spaces and ignores capital letters)
    table.columns = [
        COLUMN_NAMES.get(str(col).strip().lower(), str(col).strip())
        for col in table.columns
    ]

    # 2. remove rows where every cell is empty
    table = table.dropna(how="all")

    # 3. trim spaces around product names
    if "Product" in table.columns:
        table["Product"] = table["Product"].str.strip()

    # 4. turn dates into real dates (bad values become empty)
    if "Date" in table.columns:
        table["Date"] = pd.to_datetime(table["Date"], errors="coerce")

    # 5. remove exact duplicate rows
    return table.drop_duplicates()


def merge_tables(tables):
    """Clean every table and combine them into one."""
    cleaned = []
    for name, table in tables:
        before = len(table)
        table = clean_table(table)

        missing = [col for col in REQUIRED if col not in table.columns]
        if missing:
            print(f"{name}: skipped, missing columns {missing}")
            continue

        print(f"{name}: {before} -> {len(table)} rows after cleaning")
        cleaned.append(table[REQUIRED])

    if not cleaned:
        return pd.DataFrame(columns=REQUIRED)
    return pd.concat(cleaned, ignore_index=True)


def main():
    parser = argparse.ArgumentParser(description="Merge Excel sales files into one report.")
    parser.add_argument("folder", help="Folder that contains the .xlsx files")
    args = parser.parse_args()

    tables = read_files(args.folder)
    if not tables:
        print("No Excel files found.")
        return

    merged = merge_tables(tables)
    print(f"\nTotal rows after merging: {len(merged)}")
    print("Products found:", sorted(merged["Product"].dropna().unique()))
    print(merged.head())


if __name__ == "__main__":
    main()