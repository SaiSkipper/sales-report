"""Reads raw sales data from Excel or CSV and turns it into clean, validated records.

Real spreadsheets are messy: column names vary, dates come in several formats,
prices contain currency symbols and some rows are simply wrong. Bad rows are not
fatal: they are skipped and reported as issues with their row number.
"""

from __future__ import annotations

import csv
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

# Accepted header names for each field, compared after normalizing case, spaces and _ / -.
# Arabic names are written folded (ا for أ إ آ, ه for ة, ي for ى), as normalize_header folds them.
COLUMN_ALIASES: dict[str, set[str]] = {
    "date": {"date", "order date", "sale date", "invoice date", "day",
             "التاريخ", "تاريخ", "تاريخ البيع", "تاريخ الفاتوره", "اليوم"},
    "product": {"product", "item", "product name", "item name", "description",
                "المنتج", "منتج", "الصنف", "صنف", "اسم المنتج", "اسم الصنف", "البيان", "الوصف"},
    "category": {"category", "product category", "group", "type",
                 "الفئه", "فئه", "التصنيف", "تصنيف", "المجموعه", "النوع"},
    "region": {"region", "city", "branch", "store", "location", "area",
               "المنطقه", "منطقه", "المدينه", "مدينه", "الفرع", "فرع", "المتجر", "الموقع"},
    "quantity": {"quantity", "qty", "units", "units sold", "count",
                 "الكميه", "كميه", "العدد", "عدد", "الوحدات المباعه"},
    "unit_price": {"unit price", "price", "price per unit", "unit cost",
                   "السعر", "سعر", "سعر الوحده", "سعر القطعه", "السعر الافرادي"},
    "total": {"total", "revenue", "sales", "amount", "line total", "total price",
              "الاجمالي", "اجمالي", "المجموع", "المبلغ", "الايراد", "المبيعات", "قيمه البيع"},
}
REQUIRED = ("date", "product", "quantity")

DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d", "%d %b %Y", "%d %B %Y",
                "%b %d, %Y", "%B %d, %Y", "%Y-%m-%d %H:%M:%S")
EXCEL_EPOCH = date(1899, 12, 30)  # Excel and Google Sheets count days from here
MISSING = {"", "-", "n/a", "na", "null", "none", "?"}
UNKNOWN = "Unknown"


@dataclass(frozen=True)
class Sale:
    date: date
    product: str
    category: str
    region: str
    quantity: int
    unit_price: float
    total: float


@dataclass(frozen=True)
class Issue:
    row: int  # row number as shown in the spreadsheet (header = row 1 in most files)
    reason: str


@dataclass
class LoadResult:
    sales: list[Sale] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    source: str = ""


# --------------------------------------------------------------------------- value parsing


_ARABIC_FOLD = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي", "ـ": None})


def normalize_header(value: Any) -> str:
    return re.sub(r"[\s_\-]+", " ", str(value or "").strip().lower().translate(_ARABIC_FOLD))


def is_missing(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip().lower() in MISSING)


def parse_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20_000 <= value <= 80_000:  # an Excel serial number (years 1954-2119)
            return EXCEL_EPOCH + timedelta(days=int(value))
        raise ValueError(f"{value!r} is not a date")
    if is_missing(value):
        raise ValueError("date is missing")
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"{text!r} is not a valid date (use YYYY-MM-DD or DD/MM/YYYY)")


def parse_number(value: Any, name: str) -> float:
    if isinstance(value, bool):
        raise ValueError(f"{name} is not a number")
    if isinstance(value, (int, float)):
        return float(value)
    if is_missing(value):
        raise ValueError(f"{name} is missing")
    text = re.sub(r"[^\d.,\-]", "", str(value))  # drop currency symbols, spaces, letters like "JOD"
    if "," in text and "." in text:
        text = text.replace(",", "")  # 1,234.50
    elif text.count(",") == 1 and len(text.split(",")[1]) != 3:
        text = text.replace(",", ".")  # 12,5 (decimal comma)
    else:
        text = text.replace(",", "")  # 1,234
    try:
        return float(text)
    except ValueError:
        raise ValueError(f"{name} {str(value).strip()!r} is not a number") from None


def clean_text(value: Any, default: str = "") -> str:
    return default if is_missing(value) else re.sub(r"\s+", " ", str(value)).strip()


# --------------------------------------------------------------------------- rows


def map_columns(headers: Sequence[Any]) -> dict[str, int]:
    """Find which column holds which field. Raises ValueError naming what is missing."""
    found: dict[str, int] = {}
    for index, header in enumerate(headers):
        name = normalize_header(header)
        for field_name, aliases in COLUMN_ALIASES.items():
            if name in aliases and field_name not in found:
                found[field_name] = index
                break

    missing = [name for name in REQUIRED if name not in found]
    if "unit_price" not in found and "total" not in found:
        missing.append("unit price or total")
    if missing:
        readable = ", ".join(str(h) for h in headers if not is_missing(h)) or "none"
        raise ValueError(f"Missing column(s): {', '.join(missing)}. Columns found: {readable}")
    return found


def parse_row(row: Sequence[Any], columns: dict[str, int]) -> Sale:
    def cell(name: str) -> Any:
        index = columns.get(name)
        return row[index] if index is not None and index < len(row) else None

    product = clean_text(cell("product"))
    if not product:
        raise ValueError("product is missing")
    sale_date = parse_date(cell("date"))

    quantity = parse_number(cell("quantity"), "quantity")
    if quantity <= 0 or quantity != int(quantity):
        raise ValueError(f"quantity must be a positive whole number, got {quantity:g}")
    quantity = int(quantity)

    has_price = "unit_price" in columns and not is_missing(cell("unit_price"))
    has_total = "total" in columns and not is_missing(cell("total"))
    if has_price:
        unit_price = parse_number(cell("unit_price"), "unit price")
        total = parse_number(cell("total"), "total") if has_total else unit_price * quantity
    elif has_total:
        total = parse_number(cell("total"), "total")
        unit_price = total / quantity
    else:
        raise ValueError("unit price is missing")
    if unit_price < 0 or total < 0:
        raise ValueError("price cannot be negative")

    return Sale(
        date=sale_date,
        product=product,
        category=clean_text(cell("category"), UNKNOWN),
        region=clean_text(cell("region"), UNKNOWN),
        quantity=quantity,
        unit_price=round(unit_price, 2),
        total=round(total, 2),
    )


def rows_to_sales(rows: Iterable[Sequence[Any]], source: str = "") -> LoadResult:
    """Turn raw rows (the first non-empty one being the header) into sales and issues."""
    result = LoadResult(source=source)
    columns: dict[str, int] | None = None
    for number, row in enumerate(rows, start=1):
        if all(is_missing(value) for value in row):
            continue
        if columns is None:
            columns = map_columns(row)
            continue
        try:
            result.sales.append(parse_row(row, columns))
        except ValueError as error:
            result.issues.append(Issue(number, str(error)))

    if columns is None:
        raise ValueError("The file is empty")
    result.sales.sort(key=lambda sale: sale.date)
    return result


# --------------------------------------------------------------------------- files


def load_csv(path: Path) -> LoadResult:
    with open(path, encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return rows_to_sales(csv.reader(handle, dialect), source=path.name)


def load_excel(path: Path, sheet: str | None = None) -> LoadResult:
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet and sheet not in workbook.sheetnames:
            raise ValueError(f"No sheet named {sheet!r}. Sheets: {', '.join(workbook.sheetnames)}")
        worksheet = workbook[sheet] if sheet else workbook.active
        source = f"{path.name} › {worksheet.title}"
        return rows_to_sales(worksheet.iter_rows(values_only=True), source=source)
    finally:
        workbook.close()


def load_file(path: Path, sheet: str | None = None) -> LoadResult:
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return load_excel(path, sheet)
    if suffix in (".csv", ".tsv", ".txt"):
        return load_csv(path)
    raise ValueError(f"Unsupported file type {suffix or '(none)'}: use .xlsx or .csv")
