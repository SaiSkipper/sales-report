from datetime import date, datetime

import pytest

from sales_report.loader import (
    UNKNOWN,
    load_file,
    map_columns,
    month_comes_first,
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


@pytest.mark.parametrize("headers", [
    ["Invoice Date", "Item Description", "Qty Sold", "Unit Price (JOD)"],
    ["Transaction Date", "Product Description", "Quantity Sold", "Selling Price"],
    ["Date", "Item", "Qty.", "Price ($)"],
    ["التاريخ", "الصنف", "الكمية", "السعر (د.أ)"],
])
def test_map_columns_knows_the_headers_shop_programs_write(headers):
    assert map_columns(headers) == {"date": 0, "product": 1, "quantity": 2, "unit_price": 3}


def test_a_header_written_exactly_wins_over_one_with_a_currency():
    assert map_columns(["Date", "Item", "Qty", "Price (USD)", "Price"])["unit_price"] == 4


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


@pytest.mark.parametrize(("value", "expected"), [
    ("Rs.100", 100.0), ("د.أ 350", 350.0), ("٣٫٥", 3.5), ("1.200,50", 1200.5), ("1.200.000", 1200000.0),
    ("0,125", 0.125), ("(20)", -20.0), ("1 200,50", 1200.5),
])
def test_numbers_that_used_to_be_misread(value, expected):
    assert parse_number(value, "price") == expected


@pytest.mark.parametrize("value", ["5 m2", "10 x 5", "1e5", "50%", float("nan"), float("inf")])
def test_numbers_are_never_guessed(value):
    with pytest.raises(ValueError, match="price"):
        parse_number(value, "price")


@pytest.mark.parametrize("value", ["5/1/26", "٠٥/٠١/٢٠٢٦", "2026-01-05T10:00:00Z", "05/01/2026 10:30 PM", "5-Jan-26",
                                   "2026-01-05 10:00:00.123"])
def test_more_date_formats(value):
    assert parse_date(value) == date(2026, 1, 5)


def test_month_first_files_are_read_month_first():
    assert month_comes_first(["01/05/2026", "12/25/2026"])
    assert not month_comes_first(["01/05/2026", "05/06/2026"])
    assert not month_comes_first(["25/12/2026", "12/25/2026"])  # both ways: the odd one is reported
    rows = [["Date", "Product", "Qty", "Price"], ["01/05/2026", "A", 1, 1], ["12/25/2026", "A", 1, 1]]
    assert [s.date for s in rows_to_sales(rows).sales] == [date(2026, 1, 5), date(2026, 12, 25)]


def test_the_best_column_is_used_when_several_could_be():
    columns = map_columns(["Date", "Product", "Unit cost", "Price", "Qty", "Amount", "Line total", "City", "Region"])
    assert (columns["unit_price"], columns["total"], columns["region"]) == (3, 6, 8)
    with pytest.raises(ValueError, match="unit price or total"):  # what it cost is not what it sold for
        map_columns(["Date", "Product", "Qty", "Unit cost"])


def test_title_above_the_header():
    rows = [["Shop sales 2026"], [], ["Date", "Product", "Qty", "Price"], ["2026-01-05", "A", "x", 1]]
    assert rows_to_sales(rows).issues[0].row == 4
    with pytest.raises(ValueError, match="Missing column.*: quantity.*Columns found: Date"):
        rows_to_sales([["Shop sales"], ["Date", "Product", "Price"], ["2026-01-05", "A", 1]])


def test_decimal_comma_files_and_three_decimals(tmp_path):
    path = tmp_path / "o.csv"
    path.write_text("Date;Product;Qty;Price\n2026-01-05;A;1;12,50\n2026-01-06;B;1;1.250\n2026-01-07;C;1;0,125\n",
                    encoding="utf-8")
    assert [s.total for s in load_file(path).sales] == [12.5, 1250.0, 0.125]


def test_csv_encodings(tmp_path):
    text = "Date\tProduct\tQty\tPrice\n2026-01-05\tقهوة\t1\t10\n"
    path = tmp_path / "o.csv"
    path.write_bytes(text.encode("utf-16"))
    assert load_file(path).sales[0].product == "قهوة"
    path.write_bytes(text.encode("cp1256"))  # what an Arabic Excel saves as plain "CSV"
    assert load_file(path).sales[0].product == "قهوة"


@pytest.mark.parametrize(("name", "encoding"), [
    ("Кофе зерновой", "cp1251"), ("Καφές φίλτρου", "cp1253"), ("Kawa żółta", "cp1250"), ("Käse groß", "cp1252"),
    ("Café crème", "cp1252"), ("קפה שחור", "cp1255"),
])
def test_other_alphabets_are_refused_instead_of_read_as_arabic(tmp_path, name, encoding):
    path = tmp_path / "o.csv"
    path.write_bytes(f"Date,Product,Qty,Price\n2026-01-05,{name},1,10\n".encode(encoding))
    with pytest.raises(ValueError, match="CSV UTF-8"):
        load_file(path)


def test_cells_excel_cannot_hold_and_formula_errors():
    rows = [["Date", "Product", "Qty", "Price"], ["2026-01-05", "A\x0bB", 1, 1], ["2026-01-05", "#N/A", 1, 1],
            ["2026-01-05", 1001.0, 1, 1]]
    result = rows_to_sales(rows)
    assert [s.product for s in result.sales] == ["AB", "1001"]
    assert result.issues[0].reason == "product is an Excel error (#N/A)"


def workbook_with(path, sheets):
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        sheet = workbook.create_sheet(title)
        for row in rows:
            sheet.append(row)
    workbook.save(path)
    return path


def test_sheets_with_sales_that_were_not_read_are_named(tmp_path):
    header = ["Date", "Product", "Qty", "Price"]
    path = workbook_with(tmp_path / "year.xlsx", {
        "Notes": [["Read me"]], "Jan": [header, [date(2026, 1, 5), "A", 1, 1]],
        "Feb": [header, [date(2026, 2, 5), "B", 1, 1]], "Mar": [header]})
    result = load_file(path)
    assert (result.sheet, result.other_sheets, result.sales[0].product) == ("Jan", ["Feb"], "A")
    result = load_file(path, "Feb")
    assert (result.sheet, result.other_sheets, result.sales[0].product) == ("Feb", ["Jan"], "B")
    with pytest.raises(ValueError, match="Missing column"):
        load_file(path, "Notes")


def test_damaged_excel_file(tmp_path):
    path = tmp_path / "x.xlsx"
    path.write_text("not excel", encoding="utf-8")
    with pytest.raises(ValueError, match="could not be opened"):
        load_file(path)
