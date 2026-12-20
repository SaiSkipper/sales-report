from datetime import date, datetime

import pytest

from sales_report.loader import (
    UNKNOWN,
    load_file,
    map_columns,
    parse_date,
    parse_number,
    rows_to_sales,
)


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (datetime(2026, 3, 14, 9, 30), date(2026, 3, 14)),
        (date(2026, 3, 14), date(2026, 3, 14)),
        ("2026-03-14", date(2026, 3, 14)),
        ("14/03/2026", date(2026, 3, 14)),
        ("14.03.2026", date(2026, 3, 14)),
        ("14 Mar 2026", date(2026, 3, 14)),
        ("March 14, 2026", date(2026, 3, 14)),
        (46095, date(2026, 3, 14)),  # Excel / Google Sheets serial number
    ],
)
def test_parse_date_accepts_common_formats(value, expected):
    assert parse_date(value) == expected


@pytest.mark.parametrize("value", ["", None, "n/a", "2026-31-02", "yesterday", 12, True])
def test_parse_date_rejects_bad_values(value):
    with pytest.raises(ValueError):
        parse_date(value)


@pytest.mark.parametrize(
    ("value", "expected"),
    [(12, 12.0), (12.5, 12.5), ("1,299.00", 1299.0), ("$1,299.00", 1299.0), ("12,5", 12.5),
     ("1,234", 1234.0), ("  45 JOD ", 45.0), ("-3", -3.0)],
)
def test_parse_number_cleans_text(value, expected):
    assert parse_number(value, "price") == expected


@pytest.mark.parametrize("value", ["", "N/A", None, "abc", True])
def test_parse_number_rejects_bad_values(value):
    with pytest.raises(ValueError, match="price"):
        parse_number(value, "price")


def test_map_columns_understands_different_header_names():
    columns = map_columns(["Order_Date", " ITEM ", "Branch", "Qty", "Line Total", "Notes"])

    assert columns == {"date": 0, "product": 1, "region": 2, "quantity": 3, "total": 4}


def test_map_columns_reads_arabic_headers():
    # Written the way people really type them: with or without hamza and taa marbuta.
    columns = map_columns(["التاريخ", "الصنف", "الفئة", "الفرع", "الكمية", "سعر الوحدة", "الإجمالي"])

    assert columns == {"date": 0, "product": 1, "category": 2, "region": 3, "quantity": 4, "unit_price": 5,
                       "total": 6}
    assert map_columns(["تاريخ", "المنتج", "الكميه", "السعر"]) == {"date": 0, "product": 1, "quantity": 2,
                                                                   "unit_price": 3}


def test_map_columns_explains_what_is_missing():
    with pytest.raises(ValueError, match=r"Missing column\(s\): quantity, unit price or total.*Columns found: Date"):
        map_columns(["Date", "Product"])


def test_rows_to_sales_validates_each_row():
    rows = [
        [None, None],  # leading empty row is skipped
        ["Date", "Product", "Qty", "Price", "Total"],
        ["2026-01-05", "Laptop", 2, 1000, None],  # total computed
        ["2026-01-06", "Gift card", 1, None, 50],  # price computed from total
        ["2026-01-07", "", 1, 10, None],
        ["2026-01-08", "Mouse", 0, 10, None],
        ["2026-01-09", "Mouse", 1.5, 10, None],
        ["2026-01-10", "Mouse", 1, -10, None],
        ["2026-01-11", "Mouse", 1, None, None],
        ["2026-01-02", "Cable", 3, "8.50", None],
    ]

    result = rows_to_sales(rows, source="test")

    assert [(s.product, s.quantity, s.unit_price, s.total) for s in result.sales] == [
        ("Cable", 3, 8.5, 25.5), ("Laptop", 2, 1000.0, 2000.0), ("Gift card", 1, 50.0, 50.0)]  # sorted by date
    assert all(s.category == UNKNOWN and s.region == UNKNOWN for s in result.sales)
    assert [(i.row, i.reason) for i in result.issues] == [
        (5, "product is missing"),
        (6, "quantity must be a positive whole number, got 0"),
        (7, "quantity must be a positive whole number, got 1.5"),
        (8, "price cannot be negative"),
        (9, "unit price is missing"),
    ]


def test_empty_input():
    with pytest.raises(ValueError, match="empty"):
        rows_to_sales([[], [None, ""]])


def test_load_excel(excel_file):
    result = load_file(excel_file)

    assert result.source == "sales.xlsx › Sales"
    assert len(result.sales) == 4
    assert result.sales[0].product == "Laptop" and result.sales[0].total == 1000.0
    assert [(i.row, i.reason) for i in result.issues] == [(6, "date is missing")]


def test_load_excel_unknown_sheet(excel_file):
    with pytest.raises(ValueError, match="No sheet named 'Nope'. Sheets: Sales"):
        load_file(excel_file, sheet="Nope")


def test_load_csv_with_semicolons_and_local_formats(csv_file):
    result = load_file(csv_file)

    assert [(s.date, s.product, s.region, s.total) for s in result.sales] == [
        (date(2026, 1, 5), "Laptop", "North", 1000.0), (date(2026, 1, 20), "Mouse", "South", 102.0)]
    assert [(i.row, i.reason) for i in result.issues] == [(5, "quantity 'two' is not a number")]


def test_unsupported_file(tmp_path):
    with pytest.raises(ValueError, match="Unsupported"):
        load_file(tmp_path / "sales.pdf")
