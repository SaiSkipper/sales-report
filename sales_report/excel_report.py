"""Writes a formatted Excel workbook with summary, tables, formulas and charts (openpyxl)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from .analysis import GroupRow, Summary
from .loader import Issue, Sale

MONEY = "#,##0.00"
PRICE = "#,##0.00##"  # shows 0.125 in full
INTEGER = "#,##0"
PERCENT = "0.0%"
DATE = "yyyy-mm-dd"

BLUE = "1F4E79"
LIGHT = "DDEBF7"
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
TOTAL_FONT = Font(bold=True)
TOTAL_BORDER = Border(top=Side(style="thin", color=BLUE), bottom=Side(style="double", color=BLUE))


def _as_text(*cells) -> None:
    """Keep text from the sales file as text: openpyxl would turn "=..." into a live formula."""
    for cell in cells:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def _header(ws: Worksheet, row: int, titles: list[str]) -> None:
    for column, title in enumerate(titles, start=1):
        cell = ws.cell(row=row, column=column, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 22


def _fit_columns(ws: Worksheet, minimum: int = 10, maximum: int = 45) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and not str(cell.value).startswith("="):
                widths[cell.column] = max(widths.get(cell.column, 0), len(str(cell.value)))
    for column, width in widths.items():
        ws.column_dimensions[get_column_letter(column)].width = max(minimum, min(maximum, width + 3))


def _total_row(ws: Worksheet, row: int, first: int, last: int, sum_columns: dict[int, str]) -> None:
    """A TOTAL row that uses real Excel formulas, so it stays right if someone edits the numbers."""
    ws.cell(row=row, column=1, value="Total")
    for column, number_format in sum_columns.items():
        letter = get_column_letter(column)
        ws.cell(row=row, column=column, value=f"=SUM({letter}{first}:{letter}{last})").number_format = number_format
    for column in range(1, ws.max_column + 1):
        cell = ws.cell(row=row, column=column)
        cell.font = TOTAL_FONT
        cell.border = TOTAL_BORDER


def _summary_sheet(ws: Worksheet, summary: Summary, title: str, source: str, issues: int) -> None:
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws["B2"] = title
    _as_text(ws["B2"])
    ws["B2"].font = Font(size=20, bold=True, color=BLUE)
    period = (f"{summary.first_date:%d %b %Y} – {summary.last_date:%d %b %Y}"
              if summary.first_date and summary.last_date else "no data")
    ws["B3"] = f"Period: {period}   ·   Source: {source}"
    _as_text(ws["B3"])
    ws["B3"].font = Font(italic=True, color="595959")

    best = summary.best_month
    top = summary.top_product
    kpis = [
        ("Total revenue", summary.revenue, MONEY),
        ("Orders", summary.orders, INTEGER),
        ("Units sold", summary.units, INTEGER),
        ("Average order value", summary.average_order, MONEY),
        ("Best month", f"{best.label}  ({best.revenue:,.2f})" if best else "-", None),
        ("Top product", f"{top.name}  ({top.share:.1%} of revenue)" if top else "-", None),
        ("Rows skipped (see Issues)", issues, INTEGER),
    ]
    for offset, (label, value, number_format) in enumerate(kpis):
        row = 5 + offset
        label_cell = ws.cell(row=row, column=2, value=label)
        value_cell = ws.cell(row=row, column=3, value=value)
        _as_text(value_cell)
        label_cell.font = Font(color="595959")
        value_cell.font = Font(size=13, bold=True)
        value_cell.alignment = Alignment(horizontal="left")
        if number_format:
            value_cell.number_format = number_format
        for cell in (label_cell, value_cell):
            cell.fill = PatternFill("solid", fgColor=LIGHT if offset % 2 == 0 else "FFFFFF")
        ws.row_dimensions[row].height = 24

    ws.cell(row=13, column=2, value=f"Generated {datetime.now():%Y-%m-%d %H:%M}").font = Font(size=9, color="808080")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 44


def _monthly_sheet(ws: Worksheet, summary: Summary) -> None:
    _header(ws, 1, ["Month", "Orders", "Units", "Revenue", "Growth vs previous month"])
    for index, month in enumerate(summary.months, start=2):
        ws.cell(row=index, column=1, value=month.month).number_format = "mmm yyyy"
        ws.cell(row=index, column=2, value=month.orders).number_format = INTEGER
        ws.cell(row=index, column=3, value=month.units).number_format = INTEGER
        ws.cell(row=index, column=4, value=month.revenue).number_format = MONEY
        ws.cell(row=index, column=5, value=month.growth).number_format = PERCENT
    last = len(summary.months) + 1
    _total_row(ws, last + 1, 2, last, {2: INTEGER, 3: INTEGER, 4: MONEY})

    if summary.months:  # green for growth, red for decline
        growth_range = f"E2:E{last}"
        ws.conditional_formatting.add(growth_range, CellIsRule(operator="greaterThan", formula=["0"],
                                                               font=Font(color="006100")))
        ws.conditional_formatting.add(growth_range, CellIsRule(operator="lessThan", formula=["0"],
                                                               font=Font(color="9C0006")))
    ws.freeze_panes = "A2"
    _fit_columns(ws)
    ws.column_dimensions["A"].width = 12

    if summary.months:
        chart = LineChart()
        chart.title = "Revenue by month"
        chart.y_axis.title = "Revenue"
        chart.y_axis.numFmt = INTEGER
        chart.height, chart.width = 9, 22
        chart.legend = None
        chart.add_data(Reference(ws, min_col=4, min_row=1, max_row=last), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=last))
        chart.x_axis.number_format = "mmm yy"
        chart.series[0].smooth = False
        chart.series[0].graphicalProperties.line.width = 28_000
        ws.add_chart(chart, "G2")


def _group_sheet(ws: Worksheet, rows: list[GroupRow], name: str, with_category: bool, chart_kind: str,
                 chart_limit: int = 10) -> None:
    titles = [name] + (["Category"] if with_category else []) + ["Orders", "Units", "Revenue", "Share of revenue"]
    _header(ws, 1, titles)
    offset = 1 if with_category else 0
    for index, row in enumerate(rows, start=2):
        values = [row.name] + ([row.category] if with_category else []) + [row.orders, row.units, row.revenue,
                                                                           row.share]
        formats = [None] * (1 + offset) + [INTEGER, INTEGER, MONEY, PERCENT]
        for column, (value, number_format) in enumerate(zip(values, formats, strict=False), start=1):
            cell = ws.cell(row=index, column=column, value=value)
            _as_text(cell)
            if number_format:
                cell.number_format = number_format
    last = len(rows) + 1
    revenue_column = 4 + offset
    _total_row(ws, last + 1, 2, last, {2 + offset: INTEGER, 3 + offset: INTEGER, revenue_column: MONEY,
                                       5 + offset: PERCENT})
    ws.freeze_panes = "A2"
    _fit_columns(ws)
    if not rows:
        return

    chart_rows = min(len(rows), chart_limit) + 1
    data = Reference(ws, min_col=revenue_column, min_row=1, max_row=chart_rows)
    labels = Reference(ws, min_col=1, min_row=2, max_row=chart_rows)
    if chart_kind == "pie":
        chart = PieChart()
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showPercent = True
    else:
        chart = BarChart()
        chart.type = "bar"  # horizontal bars are easier to read with long names
        chart.y_axis.numFmt = INTEGER
        chart.legend = None
        chart.x_axis.scaling.orientation = "maxMin"  # biggest at the top
    chart.title = f"Revenue by {name.lower()}" + (f" (top {chart_limit})" if len(rows) > chart_limit else "")
    chart.height, chart.width = 9, 16
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)
    ws.add_chart(chart, f"{get_column_letter(len(titles) + 2)}2")


def _data_sheet(ws: Worksheet, sales: list[Sale]) -> None:
    titles = ["Date", "Product", "Category", "Region", "Quantity", "Unit price", "Total"]
    ws.append(titles)
    for sale in sales:
        ws.append([sale.date, sale.product, sale.category, sale.region, sale.quantity, sale.unit_price, sale.total])
        _as_text(*ws[ws.max_row][1:4])
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = DATE
        row[4].number_format = INTEGER
        row[5].number_format = PRICE
        row[6].number_format = MONEY
    if sales:  # an Excel "Table" gives filter buttons and banded rows
        table = Table(displayName="SalesData", ref=f"A1:G{len(sales) + 1}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)
    else:
        _header(ws, 1, titles)
    ws.freeze_panes = "A2"
    _fit_columns(ws)


def _issues_sheet(ws: Worksheet, issues: list[Issue]) -> None:
    _header(ws, 1, ["Row in source", "Problem"])
    for index, issue in enumerate(issues, start=2):
        ws.cell(row=index, column=1, value=issue.row)
        _as_text(ws.cell(row=index, column=2, value=issue.reason))
    ws.freeze_panes = "A2"
    _fit_columns(ws, maximum=80)


def build_report(summary: Summary, sales: list[Sale], issues: list[Issue], path: Path,
                 title: str = "Sales report", source: str = "") -> Path:
    workbook = Workbook()
    _summary_sheet(workbook.active, summary, title, source, len(issues))
    _monthly_sheet(workbook.create_sheet("Monthly"), summary)
    _group_sheet(workbook.create_sheet("Products"), summary.products, "Product", True, "bar")
    _group_sheet(workbook.create_sheet("Categories"), summary.categories, "Category", False, "pie")
    _group_sheet(workbook.create_sheet("Regions"), summary.regions, "Region", False, "pie")
    _data_sheet(workbook.create_sheet("Data"), sales)
    if issues:
        _issues_sheet(workbook.create_sheet("Issues"), issues)

    if path.suffix.lower() != ".xlsx":
        path = path.with_name(path.name + ".xlsx")  # Excel opens nothing else
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path
