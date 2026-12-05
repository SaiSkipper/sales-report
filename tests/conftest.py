from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from sales_report.loader import Sale

HEADER = ["Date", "Product", "Category", "Region", "Quantity", "Unit Price"]
ROWS = [
    [date(2026, 1, 5), "Laptop", "Computers", "North", 1, 1000.0],
    [date(2026, 1, 20), "Mouse", "Accessories", "South", 4, 25.0],
    [date(2026, 2, 3), "Laptop", "Computers", "South", 2, 950.0],
    [date(2026, 4, 9), "Mouse", "Accessories", "North", 2, 25.0],
]


def sale(day: date, product: str = "Laptop", quantity: int = 1, price: float = 100.0,
         category: str = "Computers", region: str = "North") -> Sale:
    return Sale(day, product, category, region, quantity, price, round(quantity * price, 2))


@pytest.fixture
def excel_file(tmp_path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales"
    sheet.append(HEADER)
    for row in ROWS:
        sheet.append(row)
    sheet.append(["", "Broken", "", "", 1, 5])  # no date
    path = tmp_path / "sales.xlsx"
    workbook.save(path)
    return path


@pytest.fixture
def csv_file(tmp_path: Path) -> Path:
    path = tmp_path / "export.csv"
    path.write_text(
        "Order Date;Item;Branch;Qty;Price\n"
        "05/01/2026;Laptop;North;1;$1,000.00\n"
        "20/01/2026;Mouse;South;4;25,50\n"
        ";;;;\n"
        "03/02/2026;Laptop;South;two;950\n",
        encoding="utf-8-sig",
    )
    return path
