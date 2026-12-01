from pathlib import Path
import argparse

import pandas as pd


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


def main():
    parser = argparse.ArgumentParser(description="Merge Excel sales files into one report.")
    parser.add_argument("folder", help="Folder that contains the .xlsx files")
    args = parser.parse_args()

    tables = read_files(args.folder)
    if not tables:
        print("No Excel files found.")
        return

    for name, table in tables:
        print(f"{name}: {len(table)} rows, columns = {list(table.columns)}")


if __name__ == "__main__":
    main()