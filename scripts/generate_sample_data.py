"""Generate sample sales data for an electronics shop: 23 months, 5 regions, 12 products.

    python scripts/generate_sample_data.py

Writes:
  sample_data/sales.xlsx  clean-ish Excel export (with a few broken rows to show validation)
  sample_data/sales.csv   the same kind of data the way another system might export it:
                          different column names, ";" separator, DD/MM/YYYY dates and prices like "$1,299.00"
"""

from __future__ import annotations

import csv
import math
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

OUTPUT = Path(__file__).resolve().parent.parent / "sample_data"

PRODUCTS = [  # name, category, price, popularity
    ("Laptop Pro 14", "Computers", 1299.00, 4),
    ("Laptop Air 13", "Computers", 899.00, 6),
    ("27\" Monitor", "Computers", 249.00, 6),
    ("Mechanical Keyboard", "Accessories", 79.00, 9),
    ("Wireless Mouse", "Accessories", 29.00, 14),
    ("USB-C Charger", "Accessories", 25.00, 12),
    ("Noise-Cancelling Headphones", "Audio", 199.00, 7),
    ("Bluetooth Speaker", "Audio", 89.00, 6),
    ("Smartphone X", "Phones", 749.00, 7),
    ("Phone Case", "Phones", 19.00, 13),
    ("Tablet 11", "Tablets", 429.00, 4),
    ("Smartwatch", "Wearables", 279.00, 5),
]
REGIONS = [("North", 5), ("South", 3), ("East", 4), ("West", 4), ("Online", 6)]


def season(day: date) -> float:
    """Busier towards November/December, quieter in late summer, growing over time."""
    holiday = 1 + 0.9 * math.exp(-((day.month - 11.6) ** 2) / 1.2)
    summer_dip = 1 - 0.25 * math.exp(-((day.month - 8) ** 2) / 1.5)
    trend = 1 + 0.018 * ((day.year - 2025) * 12 + day.month)
    return holiday * summer_dip * trend


def generate(rng: random.Random, start: date, end: date) -> list[list]:
    rows = []
    day = start
    while day <= end:
        orders = max(0, round(rng.gauss(3.2, 1.2) * season(day)))
        for _ in range(orders):
            name, category, price, _ = rng.choices(PRODUCTS, weights=[p[3] for p in PRODUCTS])[0]
            region = rng.choices([r[0] for r in REGIONS], weights=[r[1] for r in REGIONS])[0]
            quantity = rng.choices([1, 2, 3, 4], weights=[70, 18, 8, 4])[0]
            discount = rng.choice([1, 1, 1, 1, 0.9, 0.95]) if day.month in (11, 12) else 1
            rows.append([day, name, category, region, quantity, round(price * discount, 2)])
        day += timedelta(days=1)
    return rows


BROKEN_ROWS = [  # what real exports look like now and then
    ["", "Wireless Mouse", "Accessories", "North", 1, 29.00],
    ["2026-31-02", "Phone Case", "Phones", "East", 2, 19.00],
    ["2026-03-14", "Smartwatch", "Wearables", "West", -1, 279.00],
    ["2026-05-02", "Bluetooth Speaker", "Audio", "Online", "two", 89.00],
    ["2026-06-20", "", "Accessories", "South", 1, 25.00],
    ["2026-07-08", "Tablet 11", "Tablets", "North", 1, "N/A"],
]


def write_excel(rows: list[list], path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales"
    sheet.append(["Order Date", "Product", "Category", "Region", "Quantity", "Unit Price"])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        sheet.append(row)
    for cells in sheet.iter_rows(min_row=2):
        cells[0].number_format = "yyyy-mm-dd"
        cells[5].number_format = "#,##0.00"
    for column, width in zip("ABCDEF", (12, 30, 14, 10, 10, 12), strict=False):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"
    workbook.save(path)


def write_csv(rows: list[list], path: Path) -> None:
    with open(path, "w", encoding="utf-8", newline="") as handle:
        writer = csv.writer(handle, delimiter=";")
        writer.writerow(["Date", "Item", "Type", "Branch", "Qty", "Price"])
        for day, name, category, region, quantity, price in rows:
            writer.writerow([f"{day:%d/%m/%Y}", name, category, region, quantity, f"${price:,.2f}"])


def main() -> None:
    rng = random.Random(42)
    OUTPUT.mkdir(exist_ok=True)

    rows = generate(rng, date(2025, 1, 1), date(2026, 11, 30))
    for broken in BROKEN_ROWS:
        rows.insert(rng.randint(10, len(rows) - 10), broken)
    rows.insert(len(rows) // 2, [None] * 6)  # an empty line in the middle
    write_excel(rows, OUTPUT / "sales.xlsx")
    print(f"wrote {len(rows):,} rows to {OUTPUT / 'sales.xlsx'}")

    csv_rows = generate(rng, date(2026, 9, 1), date(2026, 11, 30))
    write_csv(csv_rows, OUTPUT / "sales.csv")
    print(f"wrote {len(csv_rows):,} rows to {OUTPUT / 'sales.csv'}")


if __name__ == "__main__":
    main()
