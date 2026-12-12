"""Creates messy demo sales files in ./sample_data so you can try report.py."""

import random
from pathlib import Path

import pandas as pd

random.seed(42)
OUT = Path("sample_data")
OUT.mkdir(exist_ok=True)

PRODUCTS = {"Laptop": 899.0, "Monitor": 229.0, "Keyboard": 49.0, "Mouse": 25.0, "Headset": 79.0}


def rows(region: str, month: int, n: int):
    for _ in range(n):
        product = random.choice(list(PRODUCTS))
        yield {
            "date": f"2026-{month:02d}-{random.randint(1, 28):02d}",
            "region": region,
            "product": product,
            "quantity": random.randint(1, 10),
            "unit_price": PRODUCTS[product],
        }


# 1. Clean CSV
pd.DataFrame(rows("North", 9, 40)).to_csv(OUT / "north_september.csv", index=False)

# 2. Excel file with different header names and "$" prices
south = pd.DataFrame(rows("south ", 10, 40))
south["unit_price"] = south["unit_price"].map(lambda p: f"${p:,.2f}")
south.columns = ["Order Date", "Territory", "Item", "Qty", "Price"]
south.to_excel(OUT / "south_october.xlsx", index=False)

# 3. Excel file with duplicates, blank rows and bad values
east = pd.DataFrame(rows("East", 11, 40))
east = pd.concat([east, east.head(5)], ignore_index=True)  # duplicates
east.loc[len(east)] = [None, "East", "Mouse", None, None]  # blank row
east.loc[len(east)] = ["not a date", "East", "Laptop", 2, 899]  # bad date
east.to_excel(OUT / "east_november.xlsx", index=False)

# 4. A file that isn't sales data (should be skipped, not crash)
pd.DataFrame({"name": ["Ana", "Ben"], "phone": ["555-0100", "555-0101"]}).to_csv(
    OUT / "contacts.csv", index=False
)

print(f"Sample files written to {OUT.resolve()}")
