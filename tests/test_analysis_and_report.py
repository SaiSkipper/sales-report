import time
from datetime import date

import pytest
from openpyxl import load_workbook

from sales_report.analysis import filter_sales, monthly, summarize, years
from sales_report.excel_report import build_report
from sales_report.loader import Issue, Sale

from .conftest import sale

SALES = [
    sale(date(2025, 12, 30), "Mouse", 2, 25.0, "Accessories", "South"),
    sale(date(2026, 1, 5), "Laptop", 1, 1000.0),
    sale(date(2026, 1, 20), "Mouse", 4, 25.0, "Accessories", "South"),
    sale(date(2026, 3, 9), "Laptop", 2, 950.0, region="South"),
]


def test_summary_totals():
    summary = summarize(SALES)

    assert summary.revenue == 50 + 1000 + 100 + 1900
    assert summary.orders == 4
    assert summary.units == 9
    assert summary.average_order == pytest.approx(3050 / 4)
    assert (summary.first_date, summary.last_date) == (date(2025, 12, 30), date(2026, 3, 9))


def test_groups_are_sorted_by_revenue_with_shares():
    summary = summarize(SALES)

    assert [(p.name, p.orders, p.units, p.revenue, p.category) for p in summary.products] == [
        ("Laptop", 2, 3, 2900.0, "Computers"), ("Mouse", 2, 6, 150.0, "Accessories")]
    assert sum(p.share for p in summary.products) == pytest.approx(1)
    assert [r.name for r in summary.regions] == ["South", "North"]
    assert summary.top_product.name == "Laptop"


def test_monthly_includes_empty_months_and_growth():
    months = monthly(SALES)

    assert [(m.label, m.revenue) for m in months] == [
        ("Dec 2025", 50.0), ("Jan 2026", 1100.0), ("Feb 2026", 0.0), ("Mar 2026", 1900.0)]
    assert months[0].growth is None
    assert months[1].growth == pytest.approx(21.0)  # 50 -> 1100
    assert months[2].growth == pytest.approx(-1.0)
    assert months[3].growth is None  # no growth from zero
    assert summarize(SALES).best_month.label == "Mar 2026"


def test_filters():
    assert len(filter_sales(SALES, year=2026)) == 3
    assert len(filter_sales(SALES, start=date(2026, 1, 5), end=date(2026, 1, 20))) == 2  # inclusive
    assert years(SALES) == [2025, 2026]


def test_empty_summary():
    summary = summarize([])

    assert summary.revenue == 0 and summary.average_order == 0
    assert summary.best_month is None and summary.top_product is None


def test_excel_report_contents(tmp_path):
    summary = summarize(SALES)
    path = build_report(summary, SALES, [Issue(7, "date is missing")], tmp_path / "out" / "report.xlsx",
                        title="Q1 report", source="test.xlsx")

    workbook = load_workbook(path)
    assert workbook.sheetnames == ["Summary", "Monthly", "Products", "Categories", "Regions", "Data", "Issues"]

    overview = workbook["Summary"]
    assert overview["B2"].value == "Q1 report"
    assert overview["C5"].value == 3050
    assert overview["C11"].value == 1  # rows skipped

    months = workbook["Monthly"]
    assert [months.cell(row=r, column=4).value for r in range(2, 6)] == [50, 1100, 0, 1900]
    assert months["A6"].value == "Total" and months["D6"].value == "=SUM(D2:D5)"  # a real Excel formula
    assert len(months._charts) == 1

    products = workbook["Products"]
    assert products["A2"].value == "Laptop" and products["B2"].value == "Computers"
    assert len(products._charts) == 1 and len(workbook["Regions"]._charts) == 1

    data = workbook["Data"]
    assert data.max_row == 5 and "SalesData" in data.tables
    assert workbook["Issues"]["B2"].value == "date is missing"


def test_report_without_issues_or_sales(tmp_path):
    path = build_report(summarize([]), [], [], tmp_path / "empty.xlsx")

    assert "Issues" not in load_workbook(path).sheetnames


def test_text_from_the_data_never_becomes_a_formula(tmp_path):
    # A product name such as =HYPERLINK(...) in someone's sales file must stay text in the report.
    trap = '=HYPERLINK("https://evil.example","Click")'
    sales = [sale(date(2026, 3, 1), product=trap, category="=1+1", region="=2+2")]
    path = build_report(summarize(sales), sales, [Issue(3, "=3+3")], tmp_path / "report.xlsx", title="=4+4")

    workbook = load_workbook(path)
    data_values = {trap, "=1+1", "=2+2", "=3+3", "=4+4"}
    found = [(sheet.title, cell.coordinate) for sheet in workbook for row in sheet.iter_rows() for cell in row
             if cell.data_type == "f" and not str(cell.value).startswith("=SUM(")]
    texts = {cell.value for sheet in workbook for row in sheet.iter_rows() for cell in row if cell.data_type == "s"}
    assert found == []
    assert data_values <= texts


def test_names_that_differ_only_in_case_are_one_group():
    rows = summarize([sale(date(2026, 1, 5), region="Amman"), sale(date(2026, 1, 6), region="amman")]).regions
    assert [(r.name, r.orders) for r in rows] == [("Amman", 2)]


def test_a_big_file_is_written_in_time_that_grows_with_its_rows(tmp_path):
    # Looking up the last row for every sale once made 20,000 rows take minutes.
    def seconds(count):
        sales = [Sale(date(2026, 1 + i % 12, 1), f"Item {i % 50}", "C", "R", 1, 2.0, 2.0) for i in range(count)]
        start = time.perf_counter()
        build_report(summarize(sales), sales, [], tmp_path / f"{count}.xlsx")
        return time.perf_counter() - start

    seconds(100)
    assert seconds(8000) < 16 * seconds(1000) + 1
