# Sales Report

[![tests](https://github.com/SaiSkipper/sales-report/actions/workflows/tests.yml/badge.svg)](https://github.com/SaiSkipper/sales-report/actions/workflows/tests.yml)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
![openpyxl](https://img.shields.io/badge/openpyxl-3.1-green)

Turns raw sales data — an Excel export, a CSV file or a Google Sheet — into a clean, formatted
**Excel report with charts**, the kind many teams still put together by hand every month.

![Monthly view](docs/screenshots/monthly.png)

## What it does

1. **Reads messy data.** Column names are recognized in many variations, in English or Arabic (`Qty`, `Units`, `الكمية`…),
   dates in several formats (`2026-03-14`, `14/03/2026`, `14 Mar 2026`, Excel serial numbers),
   and prices like `$1,299.00`, `1.299,00`-style decimal commas, `45 JOD` or `٣٥٠`. Text with two numbers in it
   (`10 x 5`) is reported, never guessed. A file with dates like `12/25/2026` is read month first throughout.
2. **Validates every row.** Broken rows (missing product, `"two"` as a quantity, `31/02`, negative amounts…)
   are left out and listed with their row number, instead of crashing or silently corrupting the totals.
3. **Analyzes**: revenue, orders, units, average order value, month-by-month trend with growth,
   best month, and breakdowns by product, category and region.
4. **Writes an Excel report** with these sheets:

| Sheet | Contents |
|---|---|
| Summary | Key figures at a glance |
| Monthly | Month table with growth (green/red), `=SUM()` total row and a line chart |
| Products | Revenue per product with share of total and a bar chart of the top 10 |
| Categories, Regions | Breakdown tables with pie charts |
| Data | The cleaned rows as an Excel *Table* (filter buttons, banded rows) |
| Issues | Rows that were skipped and why |

The totals are real Excel formulas, so the workbook stays correct if someone edits it afterwards.

| Products | Data issues |
|---|---|
| ![Products tab](docs/screenshots/products.png) | ![Issues tab](docs/screenshots/issues.png) |

## Download for Windows

**[Download SalesReport-windows.zip](https://github.com/SaiSkipper/sales-report/releases/latest/download/SalesReport-windows.zip)**,
extract it and start `SalesReport.exe`. Python is not needed.

The program is built from this code by [GitHub Actions](.github/workflows/release.yml), but it is not signed with a
paid certificate. Windows may warn about it, and Smart App Control refuses to start it. If so, use Python as below.

## Installation

```bash
git clone https://github.com/SaiSkipper/sales-report.git
cd sales-report
pip install -e ".[google]"     # leave out [google] if you only need Excel and CSV
```

## Desktop app

```bash
sales-report-app              # or: python -m sales_report.gui   (or double-click app.pyw on Windows)
```

Click **Try the sample data**, **Open Excel / CSV…** or **Google Sheets…**. Use **Show** to pick a year,
browse the tabs, then **Save Excel report…**.

## Command line

```bash
sales-report sample_data/sales.xlsx                       # writes "sales report.xlsx" next to the input
sales-report sample_data/sales.csv -o reports/q4.xlsx     # CSV with ";" and DD/MM/YYYY dates works too
sales-report sales.xlsx --sheet "2026" --year 2026 --title "Sales 2026"
sales-report sales.xlsx --from 2026-10-01 --to 2026-12-31
```

The command also prints a summary in the terminal, including a small revenue-by-month chart.

### Expected input

One row per sale. The header row can stand below a title, the column order does not matter, and in a workbook
the first sheet with these columns is read (the others are named, and you can choose one):

| Field | Required | Accepted header names |
|---|---|---|
| Date | yes | Date, Order Date, Sale Date, Invoice Date, Transaction Date · التاريخ، تاريخ البيع |
| Product | yes | Product, Item, Product Name, Description, Item Description · المنتج، الصنف، البيان |
| Quantity | yes | Quantity, Qty, Units, Units Sold, Qty Sold · الكمية، العدد |
| Unit price **or** total | one of them | Unit Price, Price · Total, Revenue, Amount, Line Total · السعر، سعر الوحدة · الإجمالي، المبلغ |
| Category | no | Category, Group, Type · الفئة، التصنيف |
| Region | no | Region, City, Branch, Store, Location · المنطقة، المدينة، الفرع |

A currency in brackets is fine: "Unit Price (JOD)" is read as "Unit Price". CSV files can be UTF-8, Excel's
"Unicode Text", or the plain CSV that an Arabic Excel saves (Windows-1256).

## Google Sheets

The app reads a spreadsheet through a Google Cloud **service account** (a robot account with its own
e-mail address). It takes about five minutes to set up, once:

1. Open the [Google Cloud console](https://console.cloud.google.com/), create a project
   and enable the **Google Sheets API** and the **Google Drive API** for it.
2. Go to *IAM & Admin → Service accounts → Create service account*. No roles are needed.
3. Open the new account, go to *Keys → Add key → JSON*. A `.json` key file downloads. Keep it private:
   it is ignored by this repository's `.gitignore` and must never be committed.
4. Open your spreadsheet in Google Sheets and **share** it with the `client_email` address found in the key file.

Then:

```bash
sales-report --google "https://docs.google.com/spreadsheets/d/…" --credentials key.json
sales-report --google "https://docs.google.com/spreadsheets/d/…" --credentials key.json --publish
```

`--publish` also writes the summary back into a **Report summary** tab of the same spreadsheet
(this needs *Editor* access). In the desktop app use **Google Sheets…**.

## Project structure

```text
sales_report/
├── numbers.py       # reading prices and quantities as people type them
├── loader.py        # reading Excel/CSV, header matching, date/number parsing, row validation
├── analysis.py      # totals, monthly trend, group-by product/category/region
├── excel_report.py  # the formatted workbook: styles, formulas, conditional formatting, charts
├── sheets.py        # Google Sheets in and out (gspread)
├── cli.py           # command line
└── gui.py           # desktop app (Tkinter)
scripts/generate_sample_data.py   # creates sample_data/ (23 months of an electronics shop)
```

Each step only depends on the one before it: `loader` produces a list of `Sale` records,
`analysis` turns them into a `Summary`, and `excel_report`, `sheets`, `cli` and `gui` only present it.
Google Sheets rows go through exactly the same validation as Excel and CSV rows.

## Running the tests

```bash
pip install -e ".[dev,google]"
pytest
```

The Google Sheets code is tested with small fake objects that behave like gspread's, so the tests need
no internet connection or Google account. They run on GitHub Actions on Linux and Windows.

## Ideas for later

- Compare two periods side by side (this year vs last year)
- Send the report by e-mail on a schedule
- Currency setting for the number formats

## License

MIT, see [LICENSE](LICENSE).
