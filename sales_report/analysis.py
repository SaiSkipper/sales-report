"""Turns a list of sales into the numbers shown in the report."""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
from datetime import date

from .loader import UNKNOWN, Sale


@dataclass(frozen=True)
class GroupRow:
    name: str
    orders: int
    units: int
    revenue: float
    share: float  # of total revenue, 0..1
    category: str = ""  # only filled in for products


@dataclass(frozen=True)
class MonthRow:
    month: date  # first day of the month
    orders: int
    units: int
    revenue: float
    growth: float | None  # compared with the previous month, None for the first month

    @property
    def label(self) -> str:
        return self.month.strftime("%b %Y")


@dataclass
class Summary:
    revenue: float = 0.0
    orders: int = 0
    units: int = 0
    first_date: date | None = None
    last_date: date | None = None
    months: list[MonthRow] = field(default_factory=list)
    products: list[GroupRow] = field(default_factory=list)
    categories: list[GroupRow] = field(default_factory=list)
    regions: list[GroupRow] = field(default_factory=list)

    @property
    def average_order(self) -> float:
        return self.revenue / self.orders if self.orders else 0.0

    @property
    def best_month(self) -> MonthRow | None:
        return max(self.months, key=lambda m: m.revenue, default=None)

    @property
    def top_product(self) -> GroupRow | None:
        return self.products[0] if self.products else None


def filter_sales(sales: Iterable[Sale], start: date | None = None, end: date | None = None,
                 year: int | None = None) -> list[Sale]:
    """Keep sales with start <= date <= end (both inclusive) and in the given year."""
    return [
        sale for sale in sales
        if (start is None or sale.date >= start)
        and (end is None or sale.date <= end)
        and (year is None or sale.date.year == year)
    ]


def years(sales: Iterable[Sale]) -> list[int]:
    return sorted({sale.date.year for sale in sales})


def group_by(sales: list[Sale], key: Callable[[Sale], str], with_category: bool = False) -> list[GroupRow]:
    totals: dict[str, list[float]] = defaultdict(lambda: [0, 0, 0.0])  # orders, units, revenue
    categories: dict[str, str] = {}
    names: dict[str, str] = {}
    for sale in sales:
        # "Amman" and "amman" are one group, shown the way it was written first
        name = names.setdefault(key(sale).casefold(), key(sale))
        bucket = totals[name]
        bucket[0] += 1
        bucket[1] += sale.quantity
        bucket[2] += sale.total
        if categories.get(name, UNKNOWN) == UNKNOWN:
            categories[name] = sale.category

    grand_total = sum(bucket[2] for bucket in totals.values()) or 1.0
    rows = [
        GroupRow(name, int(orders), int(units), round(revenue, 3), revenue / grand_total,
                 categories[name] if with_category else "")
        for name, (orders, units, revenue) in totals.items()
    ]
    rows.sort(key=lambda row: (-row.revenue, row.name))
    return rows


def monthly(sales: list[Sale]) -> list[MonthRow]:
    """One row per calendar month between the first and last sale, empty months included."""
    if not sales:
        return []
    totals: dict[date, list[float]] = defaultdict(lambda: [0, 0, 0.0])
    for sale in sales:
        bucket = totals[sale.date.replace(day=1)]
        bucket[0] += 1
        bucket[1] += sale.quantity
        bucket[2] += sale.total

    rows: list[MonthRow] = []
    month, last = min(totals), max(totals)
    previous: float | None = None
    while month <= last:
        orders, units, revenue = totals.get(month, (0, 0, 0.0))
        growth = (revenue - previous) / previous if previous else None
        rows.append(MonthRow(month, int(orders), int(units), round(revenue, 3), growth))
        previous = revenue
        month = date(month.year + month.month // 12, month.month % 12 + 1, 1)
    return rows


def summarize(sales: list[Sale]) -> Summary:
    if not sales:
        return Summary()
    return Summary(
        revenue=round(sum(sale.total for sale in sales), 3),
        orders=len(sales),
        units=sum(sale.quantity for sale in sales),
        first_date=min(sale.date for sale in sales),
        last_date=max(sale.date for sale in sales),
        months=monthly(sales),
        products=group_by(sales, lambda s: s.product, with_category=True),
        categories=group_by(sales, lambda s: s.category),
        regions=group_by(sales, lambda s: s.region),
    )
