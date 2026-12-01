import random
from pathlib import Path

import pandas as pd

random.seed(42)  # same data every run

PRODUCTS = {
    "Notebook": 45,
    "Pen Pack": 30,
    "Backpack": 350,
    "Desk Lamp": 220,
    "USB Flash": 150,
}


def make_month(month, rows=15):
    """Create a fake sales table for one month."""
    data = []
    for _ in range(rows):
        product = random.choice(list(PRODUCTS))
        data.append({
            "Date": f"2026-{month:02d}-{random.randint(1, 28):02d}",
            "Product": product,
            "Quantity": random.randint(1, 10),
            "Price": PRODUCTS[product],
        })
    return pd.DataFrame(data)


def main():
    out = Path(__file__).parent / "sample_data"
    out.mkdir(exist_ok=True)

    # January: clean, but one row is duplicated
    jan = make_month(1)
    jan = pd.concat([jan, jan.iloc[[0]]], ignore_index=True)

    # February: different column names and extra spaces in product names
    feb = make_month(2)
    feb["Product"] = feb["Product"].apply(
        lambda p: p + " " if random.random() < 0.3 else p
    )
    feb = feb.rename(columns={
        "Date": "date ",
        "Product": "Product Name",
        "Quantity": "Qty",
    })

    # March: contains one completely empty row
    mar = make_month(3)
    mar.loc[len(mar)] = [None] * len(mar.columns)

    jan.to_excel(out / "sales_jan.xlsx", index=False)
    feb.to_excel(out / "sales_feb.xlsx", index=False)
    mar.to_excel(out / "sales_mar.xlsx", index=False)
    print("Created 3 sample files in", out)


if __name__ == "__main__":
    main()