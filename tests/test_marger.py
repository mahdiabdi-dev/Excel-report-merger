import pandas as pd

import merger


def make_table(**overrides):
    """A small valid table. Pass columns to replace them."""
    data = {
        "Date": ["2026-01-05", "2026-01-20"],
        "Product": ["Notebook", "Backpack"],
        "Quantity": [2, 1],
        "Price": [45, 350],
    }
    data.update(overrides)
    return pd.DataFrame(data)


# ---------- clean_table ----------

def test_column_names_are_standardized():
    table = make_table().rename(columns={
        "Date": "date ",
        "Product": "Product Name",
        "Quantity": "Qty",
    })
    cleaned = merger.clean_table(table)
    assert list(cleaned.columns) == ["Date", "Product", "Quantity", "Price"]


def test_empty_rows_are_removed():
    table = pd.concat([make_table(), pd.DataFrame([[None] * 4], columns=make_table().columns)],
                      ignore_index=True)
    assert len(table) == 3
    assert len(merger.clean_table(table)) == 2


def test_exact_duplicate_rows_are_removed():
    table = pd.concat([make_table(), make_table().iloc[[0]]], ignore_index=True)
    assert len(table) == 3
    assert len(merger.clean_table(table)) == 2


def test_spaces_around_product_names_are_trimmed():
    cleaned = merger.clean_table(make_table(Product=["Notebook ", " Backpack"]))
    assert list(cleaned["Product"]) == ["Notebook", "Backpack"]


def test_bad_date_becomes_empty():
    cleaned = merger.clean_table(make_table(Date=["2026-01-05", "not a date"]))
    assert pd.notna(cleaned["Date"].iloc[0])
    assert pd.isna(cleaned["Date"].iloc[1])


def test_bad_number_becomes_empty():
    cleaned = merger.clean_table(make_table(Quantity=[2, "many"]))
    assert cleaned["Quantity"].iloc[0] == 2
    assert pd.isna(cleaned["Quantity"].iloc[1])


def test_identical_real_sales_are_also_removed():
    """Known limitation (see README): two real, identical sales look like one duplicate."""
    table = make_table(
        Date=["2026-01-05", "2026-01-05"],
        Product=["Notebook", "Notebook"],
        Quantity=[2, 2],
        Price=[45, 45],
    )
    assert len(merger.clean_table(table)) == 1


# ---------- merge_tables ----------

def test_merge_combines_tables():
    merged = merger.merge_tables([("a.xlsx", make_table()), ("b.xlsx", make_table())])
    # the two tables are identical, but duplicates are only removed inside one file
    assert len(merged) == 4
    assert list(merged.columns) == merger.REQUIRED


def test_merge_skips_file_with_missing_columns(capsys):
    broken = make_table().drop(columns=["Price"])
    merged = merger.merge_tables([("good.xlsx", make_table()), ("broken.xlsx", broken)])
    assert len(merged) == 2
    assert "broken.xlsx: skipped" in capsys.readouterr().out


def test_merge_with_no_valid_tables_is_empty():
    merged = merger.merge_tables([])
    assert merged.empty
    assert list(merged.columns) == merger.REQUIRED


# ---------- add_total and summarize ----------

def test_add_total():
    merged = merger.add_total(merger.merge_tables([("a.xlsx", make_table())]))
    assert list(merged["Total"]) == [90, 350]


def test_summarize_groups_by_month_and_product():
    table = make_table(
        Date=["2026-01-05", "2026-02-10", "2026-02-11"],
        Product=["Notebook", "Notebook", "Backpack"],
        Quantity=[1, 2, 1],
        Price=[45, 45, 350],
    )
    merged = merger.add_total(merger.merge_tables([("a.xlsx", table)]))
    by_month, by_product = merger.summarize(merged)

    assert list(by_month["Month"]) == ["2026-01", "2026-02"]
    assert list(by_month["Total"]) == [45, 440]
    # sorted by Total, biggest first
    assert list(by_product["Product"]) == ["Backpack", "Notebook"]
    assert list(by_product["Total"]) == [350, 135]


# ---------- files ----------

def test_read_files_missing_folder(tmp_path, capsys):
    assert merger.read_files(tmp_path / "nothing-here") == []
    assert "Folder not found" in capsys.readouterr().out


def test_read_files_ignores_temp_and_non_excel_files(tmp_path):
    make_table().to_excel(tmp_path / "sales.xlsx", index=False)
    make_table().to_excel(tmp_path / "~$sales.xlsx", index=False)
    (tmp_path / "notes.txt").write_text("hello")
    tables = merger.read_files(tmp_path)
    assert [name for name, _ in tables] == ["sales.xlsx"]


def test_read_files_survives_a_broken_file(tmp_path, capsys):
    make_table().to_excel(tmp_path / "good.xlsx", index=False)
    (tmp_path / "broken.xlsx").write_text("this is not an Excel file")
    tables = merger.read_files(tmp_path)
    assert [name for name, _ in tables] == ["good.xlsx"]
    assert "Could not read broken.xlsx" in capsys.readouterr().out


def test_report_is_saved_and_not_read_back_as_input(tmp_path):
    make_table().to_excel(tmp_path / "sales.xlsx", index=False)
    merged = merger.add_total(merger.merge_tables(merger.read_files(tmp_path)))
    by_month, by_product = merger.summarize(merged)

    report = tmp_path / "report.xlsx"
    merger.save_report(merged, by_month, by_product, report)

    sheets = pd.ExcelFile(report).sheet_names
    assert sheets == ["Merged data", "By month", "By product"]
    names = [name for name, _ in merger.read_files(tmp_path, skip=report)]
    assert names == ["sales.xlsx"]