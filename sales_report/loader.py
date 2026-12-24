"""Reads raw sales data from Excel or CSV and turns it into clean, validated records.

Real spreadsheets are messy: column names vary, dates come in several formats,
prices contain currency symbols and some rows are simply wrong. Bad rows are not
fatal: they are skipped and reported as issues with their row number.
"""

from __future__ import annotations

import csv
import io
import math
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from .numbers import parse_decimal, uses_decimal_comma

# Accepted header names for each field, compared after normalizing case, spaces and _ / -.
# When a file has several of them ("Amount" and "Line total"), the one listed first here is used.
# Arabic names are written folded (ا for أ إ آ, ه for ة, ي for ى), as normalize_header folds them.
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "date": ("sale date", "date of sale", "sales date", "order date", "date", "invoice date", "transaction date", "day",
             "تاريخ البيع", "التاريخ", "تاريخ", "تاريخ الفاتوره", "اليوم"),
    "product": ("product", "product name", "item", "item name", "product description", "item description", "description",
                "المنتج", "منتج", "اسم المنتج", "الصنف", "صنف", "اسم الصنف", "البيان", "الوصف"),
    "category": ("category", "product category", "item category", "group", "type",
                 "الفئه", "فئه", "التصنيف", "تصنيف", "المجموعه", "النوع"),
    "region": ("region", "city", "branch", "store", "location", "area",
               "المنطقه", "منطقه", "المدينه", "مدينه", "الفرع", "فرع", "المتجر", "الموقع"),
    "quantity": ("quantity", "qty", "quantity sold", "qty sold", "units sold", "units", "quantity ordered",
                 "qty ordered", "count",
                 "الكميه", "كميه", "الوحدات المباعه", "العدد", "عدد"),
    "unit_price": ("unit price", "price per unit", "price each", "item price", "selling price", "price",
                   "سعر الوحده", "سعر القطعه", "السعر الافرادي", "السعر", "سعر"),
    "total": ("line total", "total", "total price", "total amount", "total sales", "sales amount", "total revenue",
              "revenue", "amount", "sales",
              "الاجمالي", "اجمالي", "المجموع", "قيمه البيع", "المبلغ", "الايراد", "المبيعات"),
}
REQUIRED = ("date", "product", "quantity")
_CURRENCY_NOTE = re.compile(r"\s*[(\[]\s*(?:[a-z]{2,3}|[$€£¥₪₺]|د\.?ا\.?|ر\.?س\.?|ج\.?م\.?|دينار|ريال|درهم|جنيه|دولار)\s*[)\]]$")

DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%d %b %Y", "%d %B %Y", "%d-%b-%Y", "%d-%b-%y",
                "%b %d, %Y", "%B %d, %Y")
_TIME = re.compile(r"[T\s,]+\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?\s*([AaPp][Mm])?\s*(Z|[+-]\d{2}:?\d{2})?$")
_NUMERIC_DATE = re.compile(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})")
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")  # Excel files cannot hold these
EXCEL_ERRORS = {"#N/A", "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}
HEADER_SEARCH = 20  # a title or an address may stand above the header row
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
    sheet: str = ""  # the Excel sheet that was read
    other_sheets: list[str] = field(default_factory=list)  # sheets that also hold sales, and were not read


# --------------------------------------------------------------------------- value parsing


_ARABIC_FOLD = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي", "ـ": None})


def normalize_header(value: Any) -> str:
    return re.sub(r"[\s_\-]+", " ", str(value or "").strip().lower().translate(_ARABIC_FOLD))


def _short_header(value: Any) -> str:
    """The header without a closing full stop or a currency in brackets: "Unit Price (JOD)", "Qty."."""
    return _CURRENCY_NOTE.sub("", normalize_header(value)).rstrip(" .:")


def is_missing(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip().lower() in MISSING)


def _digits(value: Any) -> str:
    """Text with Arabic digits as plain ones."""
    return "".join(str(int(ch)) if ch.isdecimal() else ch for ch in str(value).strip())


def month_comes_first(values: Iterable[Any]) -> bool:
    """Whether a file writes 12/25/2026: some date can only be read that way and none the other way."""
    month_first = False
    for value in values:
        if isinstance(value, str) and (match := _NUMERIC_DATE.match(_digits(value))):
            if int(match[1]) > 12:
                return False
            month_first = month_first or int(match[2]) > 12
    return month_first


def parse_date(value: Any, month_first: bool = False) -> date:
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
    day = _TIME.sub("", _digits(value))
    if match := _NUMERIC_DATE.fullmatch(day):
        first, second, year = (int(part) for part in match.groups())
        year += 2000 if len(match[3]) == 2 else 0
        try:
            return date(year, first, second) if month_first else date(year, second, first)
        except ValueError:
            pass
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(day, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"{text!r} is not a valid date (use YYYY-MM-DD or DD/MM/YYYY)")


def parse_number(value: Any, name: str, decimal_comma: bool = False) -> float:
    """decimal_comma: how to read 1,250 and 1.250, which alone can mean either."""
    if isinstance(value, bool):
        raise ValueError(f"{name} is not a number")
    if is_missing(value):
        raise ValueError(f"{name} is missing")
    number = float(value) if isinstance(value, (int, float)) else float(parse_decimal(value, name, decimal_comma))
    if not math.isfinite(number):
        raise ValueError(f"{name} is not a number")
    return number


def clean_text(value: Any, default: str = "", name: str = "text") -> str:
    if is_missing(value):
        return default
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # a product code typed as a number: 1001, not 1001.0
    text = re.sub(r"\s+", " ", _CONTROL.sub("", str(value))).strip()
    if text in EXCEL_ERRORS:
        raise ValueError(f"{name} is an Excel error ({text})")
    return text or default


# --------------------------------------------------------------------------- rows


def map_columns(headers: Sequence[Any]) -> dict[str, int]:
    """Find which column holds which field. Raises ValueError naming what is missing."""
    found: dict[str, int] = {}
    for names in ([normalize_header(header) for header in headers], [_short_header(header) for header in headers]):
        for field_name, aliases in COLUMN_ALIASES.items():  # a header written exactly as listed wins
            alias = next((alias for alias in aliases if alias in names), None)
            if alias is not None:
                found.setdefault(field_name, names.index(alias))

    missing = [name for name in REQUIRED if name not in found]
    if "unit_price" not in found and "total" not in found:
        missing.append("unit price or total")
    if missing:
        readable = ", ".join(str(h) for h in headers if not is_missing(h)) or "none"
        raise ValueError(f"Missing column(s): {', '.join(missing)}. Columns found: {readable}")
    return found


def parse_row(row: Sequence[Any], columns: dict[str, int], decimal_comma: bool = False,
              month_first: bool = False) -> Sale:
    def cell(name: str) -> Any:
        index = columns.get(name)
        return row[index] if index is not None and index < len(row) else None

    product = clean_text(cell("product"), name="product")
    if not product:
        raise ValueError("product is missing")
    sale_date = parse_date(cell("date"), month_first)

    quantity = parse_number(cell("quantity"), "quantity", decimal_comma)
    if quantity <= 0 or quantity != int(quantity):
        raise ValueError(f"quantity must be a positive whole number, got {quantity:g}")
    quantity = int(quantity)

    has_price = "unit_price" in columns and not is_missing(cell("unit_price"))
    has_total = "total" in columns and not is_missing(cell("total"))
    if has_price:
        unit_price = parse_number(cell("unit_price"), "unit price", decimal_comma)
        total = parse_number(cell("total"), "total", decimal_comma) if has_total else unit_price * quantity
    elif has_total:
        total = parse_number(cell("total"), "total", decimal_comma)
        unit_price = total / quantity
    else:
        raise ValueError("unit price is missing")
    if unit_price < 0 or total < 0:
        raise ValueError("price cannot be negative")

    return Sale(
        date=sale_date,
        product=product,
        category=clean_text(cell("category"), UNKNOWN, "category"),
        region=clean_text(cell("region"), UNKNOWN, "region"),
        quantity=quantity,
        unit_price=round(unit_price, 4),
        total=round(total, 3),  # a dinar has three decimals
    )


def find_header(rows: Sequence[Sequence[Any]]) -> tuple[int, dict[str, int]]:
    """The first row near the top that names the columns. The error is about the row that came closest."""
    best: tuple[int, ValueError] | None = None
    for position, row in enumerate(rows[:HEADER_SEARCH]):
        try:
            return position, map_columns(row)
        except ValueError as error:
            names = {_short_header(value) for value in row}
            known = sum(not names.isdisjoint(aliases) for aliases in COLUMN_ALIASES.values())
            if best is None or known > best[0]:
                best = (known, error)
    raise best[1] if best else ValueError("The file is empty")


def rows_to_sales(rows: Iterable[Sequence[Any]], source: str = "") -> LoadResult:
    """Turn raw rows (a header somewhere near the top, then one sale per row) into sales and issues."""
    result = LoadResult(source=source)
    filled = [(number, row) for number, row in enumerate(rows, start=1) if not all(is_missing(v) for v in row)]
    if not filled:
        raise ValueError("The file is empty")
    position, columns = find_header([row for _, row in filled])
    filled = filled[position + 1:]

    def column(name: str) -> list[Any]:
        index = columns.get(name)
        return [] if index is None else [row[index] for _, row in filled if index < len(row)]

    decimal_comma = uses_decimal_comma(
        value for name in ("quantity", "unit_price", "total") for value in column(name) if isinstance(value, str))
    month_first = month_comes_first(column("date"))
    for number, row in filled:
        try:
            result.sales.append(parse_row(row, columns, decimal_comma, month_first))
        except ValueError as error:
            result.issues.append(Issue(number, str(error)))

    result.sales.sort(key=lambda sale: sale.date)
    return result


# --------------------------------------------------------------------------- files


_ACCENTED_WORD = re.compile(r"[^\W\d_]*[^\W\d_a-zA-Z][^\W\d_]*")  # a word with a letter outside plain English
_ARABIC_WORD = re.compile(r"[\u0621-\u064A\u067E\u0686\u0698\u06AF\u06A9\u0640]+")


def _arabic_windows_text(data: bytes) -> str | None:
    """Text saved by an Arabic Excel as plain "CSV" (Windows-1256), or None when it is some other alphabet.

    Any bytes can be read as Windows-1256, so it only counts when every such word comes out fully Arabic: Russian
    or Greek read this way gives words that mix Arabic and French letters.
    """
    try:
        text = data.decode("cp1256")
    except UnicodeDecodeError:
        return None
    words = _ACCENTED_WORD.findall(text)
    long_enough = any(len(word) > 2 for word in words)
    return text if long_enough and all(_ARABIC_WORD.fullmatch(word) for word in words) else None


def load_csv(path: Path) -> LoadResult:
    data = path.read_bytes()
    try:  # Excel's "Unicode Text" is UTF-16, its "CSV UTF-8" starts with a mark
        text = data.decode("utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")
    except UnicodeDecodeError:
        text = _arabic_windows_text(data)
    if text is None:
        raise ValueError(f"{path.name} is not saved as UTF-8, so names could come out wrong. In Excel, choose "
                         "Save As and the type \"CSV UTF-8\", or open the .xlsx file directly")

    def read(delimiter: str) -> list[list[str]]:
        return list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))

    def known_headers(rows: list[list[str]]) -> int:
        every_alias = {alias for aliases in COLUMN_ALIASES.values() for alias in aliases}
        return max((sum(_short_header(cell) in every_alias for cell in row) for row in rows[:HEADER_SEARCH]),
                   default=0)

    try:
        return rows_to_sales(max((read(mark) for mark in ",;\t|"), key=known_headers), source=path.name)
    except csv.Error as error:
        raise ValueError(f"{path.name} could not be read as a CSV file ({error})") from None


def _holds_sales(worksheet: Any) -> bool:
    """Whether a sheet has the columns of a sales list and at least one row under them."""
    worksheet.reset_dimensions()
    rows = [row for row in worksheet.iter_rows(max_row=HEADER_SEARCH + 1, values_only=True)
            if not all(is_missing(value) for value in row)]
    try:
        return find_header(rows)[0] < len(rows) - 1
    except ValueError:
        return False


def load_excel(path: Path, sheet: str | None = None) -> LoadResult:
    from openpyxl import load_workbook

    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except OSError:
        raise
    except Exception as error:  # openpyxl raises several kinds for damaged or non-Excel files
        raise ValueError(f"{path.name} could not be opened as an Excel file ({error})") from None
    try:
        if sheet and sheet not in workbook.sheetnames:
            raise ValueError(f"No sheet named {sheet!r}. Sheets: {', '.join(workbook.sheetnames)}")
        chosen: LoadResult | None = None
        others: list[str] = []
        problem: ValueError | None = None
        for worksheet in workbook.worksheets:
            if sheet and chosen is None and worksheet.title != sheet:
                if _holds_sales(worksheet):
                    others.append(worksheet.title)
                continue
            if chosen is not None:
                if _holds_sales(worksheet):
                    others.append(worksheet.title)
                continue
            worksheet.reset_dimensions()  # some programs write a wrong size, which would hide rows
            try:
                chosen = rows_to_sales(worksheet.iter_rows(values_only=True), f"{path.name} › {worksheet.title}")
                chosen.sheet = worksheet.title
            except ValueError as error:  # a cover page or notes: the sales may be on the next sheet
                if sheet:
                    raise
                if problem is None or str(problem) == "The file is empty":
                    problem = error
        if chosen is None:
            raise problem or ValueError("The file is empty")
        chosen.other_sheets = others
        return chosen
    finally:
        workbook.close()


def load_file(path: Path, sheet: str | None = None) -> LoadResult:
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return load_excel(path, sheet)
    if suffix in (".csv", ".tsv", ".txt"):
        return load_csv(path)
    raise ValueError(f"Unsupported file type {suffix or '(none)'}: use .xlsx or .csv")
