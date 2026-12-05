"""Google Sheets support: read sales from a spreadsheet and write the summary back.

Uses a Google Cloud *service account* (see the README for the 5-minute setup).
The spreadsheet must be shared with the service account's e-mail address.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .analysis import Summary
from .loader import LoadResult, rows_to_sales

SUMMARY_SHEET = "Report summary"


def connect(credentials: Path) -> Any:
    try:
        import gspread
    except ImportError:
        raise RuntimeError('Google Sheets support needs an extra package: pip install "sales-report[google]"') from None
    if not credentials.is_file():
        raise FileNotFoundError(f"Credentials file not found: {credentials}")
    return gspread.service_account(filename=str(credentials))


def open_spreadsheet(client: Any, url_or_key: str) -> Any:
    url_or_key = url_or_key.strip()
    if url_or_key.startswith("http"):
        return client.open_by_url(url_or_key)
    return client.open_by_key(url_or_key)


def load_google_sheet(client: Any, url_or_key: str, worksheet: str | None = None) -> tuple[LoadResult, Any]:
    """Return the parsed sales and the spreadsheet (to publish the summary into later)."""
    spreadsheet = open_spreadsheet(client, url_or_key)
    sheet = spreadsheet.worksheet(worksheet) if worksheet else spreadsheet.sheet1
    # Unformatted values give real numbers and date serial numbers, whatever the sheet's locale.
    rows = sheet.get_all_values(value_render_option="UNFORMATTED_VALUE")
    result = rows_to_sales(rows, source=f"Google Sheets › {spreadsheet.title} › {sheet.title}")
    return result, spreadsheet


def summary_rows(summary: Summary) -> list[list[Any]]:
    """The summary as a grid of plain values, ready to be written to a sheet."""
    rows: list[list[Any]] = [
        ["Sales report"],
        ["Total revenue", round(summary.revenue, 2)],
        ["Orders", summary.orders],
        ["Units sold", summary.units],
        ["Average order value", round(summary.average_order, 2)],
        [],
        ["Month", "Orders", "Revenue", "Growth"],
    ]
    rows += [[m.label, m.orders, m.revenue, "" if m.growth is None else round(m.growth, 4)] for m in summary.months]
    rows += [[], ["Product", "Units", "Revenue", "Share"]]
    rows += [[p.name, p.units, p.revenue, round(p.share, 4)] for p in summary.products]
    return rows


def publish_summary(spreadsheet: Any, summary: Summary, title: str = SUMMARY_SHEET) -> str:
    """Write the summary to its own tab (replaced on every run). Returns the tab's name."""
    rows = summary_rows(summary)
    existing = {sheet.title: sheet for sheet in spreadsheet.worksheets()}
    if title in existing:
        sheet = existing[title]
        sheet.clear()
    else:
        sheet = spreadsheet.add_worksheet(title=title, rows=max(len(rows) + 10, 50), cols=6)
    width = max(len(row) for row in rows)
    sheet.update(range_name="A1", values=[row + [""] * (width - len(row)) for row in rows])
    return title
