"""Command line: sales-report FILE [-o report.xlsx]  or  sales-report --google URL --credentials key.json"""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from . import __version__
from .analysis import filter_sales, summarize
from .excel_report import build_report
from .loader import LoadResult, load_file

EXIT_OK = 0
EXIT_ERROR = 1


def _date(value: str) -> date:
    try:
        return date.fromisoformat(value)
    except ValueError:
        raise argparse.ArgumentTypeError(f"invalid date {value!r}, use YYYY-MM-DD") from None


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sales-report",
        description="Turn raw sales data (Excel, CSV or Google Sheets) into a formatted Excel report with charts.",
        epilog="Examples:\n"
               "  sales-report sample_data/sales.xlsx\n"
               "  sales-report sales.csv --year 2026 -o reports/2026.xlsx\n"
               "  sales-report --google https://docs.google.com/spreadsheets/d/... --credentials key.json --publish",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("file", nargs="?", type=Path, help="an .xlsx or .csv file with one sale per row")
    parser.add_argument("--sheet", help="Excel sheet (or Google worksheet) to read; default: the first one")
    parser.add_argument("-o", "--output", type=Path, help="Excel report to write (default: <input> report.xlsx)")
    parser.add_argument("--year", type=int, help="only include this year")
    parser.add_argument("--from", dest="start", type=_date, help="only sales on or after this date")
    parser.add_argument("--to", dest="end", type=_date, help="only sales on or before this date")
    parser.add_argument("--title", default="Sales report", help="title shown in the report")

    google = parser.add_argument_group("Google Sheets")
    google.add_argument("--google", metavar="URL", help="read from a Google spreadsheet (URL or key)")
    google.add_argument("--credentials", type=Path, help="service account JSON key file")
    google.add_argument("--publish", action="store_true",
                        help="also write the summary back to a 'Report summary' tab in the spreadsheet")
    parser.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def print_summary(result: LoadResult, sales_count: int, summary, top: int = 5) -> None:
    print(f"\n  {result.source}")
    if summary.first_date:
        print(f"  {summary.first_date:%d %b %Y} – {summary.last_date:%d %b %Y}\n")
    print(f"  {'Revenue':<22}{summary.revenue:>14,.2f}")
    print(f"  {'Orders':<22}{summary.orders:>14,}")
    print(f"  {'Units sold':<22}{summary.units:>14,}")
    print(f"  {'Average order':<22}{summary.average_order:>14,.2f}")

    if summary.months:
        print("\n  Revenue by month")
        biggest = max(m.revenue for m in summary.months) or 1
        for month in summary.months:
            growth = "" if month.growth is None else f"{month.growth:+.0%}"
            bar = "█" * round(30 * month.revenue / biggest)
            print(f"    {month.label:<10}{month.revenue:>13,.2f} {growth:>6}  {bar}")

    if summary.products:
        print(f"\n  Top {min(top, len(summary.products))} products")
        for row in summary.products[:top]:
            print(f"    {row.name:<24}{row.revenue:>13,.2f}  {row.share:>6.1%}")
    if summary.regions:
        print("\n  Regions")
        for row in summary.regions:
            print(f"    {row.name:<24}{row.revenue:>13,.2f}  {row.share:>6.1%}")

    if result.issues:
        print(f"\n  {len(result.issues)} row(s) skipped:")
        for issue in result.issues[:10]:
            print(f"    row {issue.row}: {issue.reason}")
        if len(result.issues) > 10:
            print(f"    … and {len(result.issues) - 10} more (see the Issues sheet)")


def other_sheets_note(result: LoadResult) -> str:
    return (f"Only the sheet {result.sheet!r} was read. These hold sales too: {', '.join(result.other_sheets)} "
            "(choose one with --sheet)")


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if bool(args.file) == bool(args.google):
        parser.error("give either a FILE or --google URL")
    if args.google and not args.credentials:
        parser.error("--google needs --credentials (a service account JSON key)")
    if args.publish and not args.google:
        parser.error("--publish needs --google: it writes the summary to that spreadsheet")
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    spreadsheet = None
    try:
        if args.google:
            from .sheets import connect, load_google_sheet

            result, spreadsheet = load_google_sheet(connect(args.credentials), args.google, args.sheet)
            default_output = Path("google_sheet report.xlsx")
        else:
            if not args.file.is_file():
                print(f"sales-report: no such file: {args.file}", file=sys.stderr)
                return EXIT_ERROR
            if args.output and args.output.resolve() == args.file.resolve():
                print("sales-report: the report would replace the sales file; choose another --output", file=sys.stderr)
                return EXIT_ERROR
            result = load_file(args.file, args.sheet)
            default_output = args.file.with_name(f"{args.file.stem} report.xlsx")

        sales = filter_sales(result.sales, args.start, args.end, args.year)
        summary = summarize(sales)
        print_summary(result, len(sales), summary)
        if result.other_sheets:
            print(f"\n  Note: {other_sheets_note(result)}")
        if not sales:
            where = "in the chosen dates" if (args.start or args.end or args.year) else "in the file"
            print(f"\nsales-report: No sales {where}, so the report is empty.", file=sys.stderr)

        output = build_report(summary, sales, result.issues, args.output or default_output, args.title, result.source)
        print(f"\nExcel report saved to {output}")

        if args.publish and spreadsheet is not None:
            from .sheets import publish_summary

            print(f"Summary written to the '{publish_summary(spreadsheet, summary)}' tab of the spreadsheet")
        return EXIT_OK
    except PermissionError as error:
        print(f"sales-report: cannot write {error.filename} (is it open in Excel?)", file=sys.stderr)
        return EXIT_ERROR
    except (ValueError, OSError, RuntimeError) as error:
        print(f"sales-report: {error}", file=sys.stderr)
        return EXIT_ERROR
