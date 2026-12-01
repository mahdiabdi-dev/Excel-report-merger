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


def read_files(folder, skip=None):
    """Read every .xlsx file in a folder. Returns a list of (file name, table).

    `skip` is an optional file path to ignore (for example our own report).
    """
    folder = Path(folder)
    if not folder.is_dir():
        print(f"Folder not found: {folder}")
        return []

    tables = []
    for file in sorted(folder.glob("*.xlsx")):
        if file.name.startswith("~$"):  # temp file Excel creates while a file is open
            continue
        if skip is not None and file.resolve() == Path(skip).resolve():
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

    # 5. turn quantity and price into numbers (bad values become empty)
    for col in ["Quantity", "Price"]:
        if col in table.columns:
            table[col] = pd.to_numeric(table[col], errors="coerce")

    # 6. remove exact duplicate rows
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


def add_total(merged):
    """Add a Total column (Quantity x Price)."""
    merged = merged.copy()
    merged["Total"] = merged["Quantity"] * merged["Price"]
    return merged


def summarize(merged):
    """Return two summary tables: sales per month and sales per product."""
    dated = merged.dropna(subset=["Date"]).copy()
    dated["Month"] = dated["Date"].dt.strftime("%Y-%m")

    by_month = dated.groupby("Month", as_index=False)[["Quantity", "Total"]].sum()
    by_product = (
        merged.groupby("Product", as_index=False)[["Quantity", "Total"]]
        .sum()
        .sort_values("Total", ascending=False)
    )
    return by_month, by_product


def save_report(merged, by_month, by_product, path):
    """Write the merged data and both summaries to one Excel file."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    merged = merged.copy()
    merged["Date"] = merged["Date"].dt.date  # plain dates, so Excel shows no time

    with pd.ExcelWriter(path, engine="openpyxl", date_format="YYYY-MM-DD") as writer:
        sheets = {
            "Merged data": merged,
            "By month": by_month,
            "By product": by_product,
        }
        for sheet_name, table in sheets.items():
            table.to_excel(writer, sheet_name=sheet_name, index=False)
            # make every column wide enough to read
            for column in writer.sheets[sheet_name].columns:
                letter = column[0].column_letter
                writer.sheets[sheet_name].column_dimensions[letter].width = 16


def main():
    parser = argparse.ArgumentParser(description="Merge Excel sales files into one report.")
    parser.add_argument("folder", help="Folder that contains the .xlsx files")
    parser.add_argument("--output", help="Save the report to this .xlsx file "
                                         "(without it, only a preview is printed)")
    args = parser.parse_args()

    tables = read_files(args.folder, skip=args.output)
    if not tables:
        print("No Excel files found.")
        return

    merged = merge_tables(tables)
    if merged.empty:
        print("Nothing to merge: no file had all the required columns.")
        return

    merged = add_total(merged)
    by_month, by_product = summarize(merged)

    print(f"\nTotal rows after merging: {len(merged)}")
    print("\nSales per month:")
    print(by_month.to_string(index=False))
    print("\nSales per product:")
    print(by_product.to_string(index=False))

    if args.output:
        save_report(merged, by_month, by_product, args.output)
        print(f"\nReport saved to {args.output}")
    else:
        print("\nPreview only. Add --output report.xlsx to save the report.")


if __name__ == "__main__":
    main()