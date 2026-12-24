"""Google Sheets is tested with small fake objects that behave like gspread's, so no account is needed."""

from datetime import date

import pytest
from openpyxl import load_workbook

from sales_report.analysis import summarize
from sales_report.cli import EXIT_ERROR, EXIT_OK, main
from sales_report.gui import ALL_YEARS, default_report_name, short_money, summary_cards
from sales_report.sheets import SUMMARY_SHEET, load_google_sheet, publish_summary, summary_rows

from .conftest import sale


class FakeWorksheet:
    def __init__(self, title, rows=None):
        self.title = title
        self.rows = rows or []
        self.render_option = None

    def get_all_values(self, value_render_option=None):
        self.render_option = value_render_option
        return self.rows

    def clear(self):
        self.rows = []

    def update(self, range_name, values):
        assert range_name == "A1"
        self.rows = values


class FakeSpreadsheet:
    title = "Shop sales"

    def __init__(self, sheets):
        self.sheets = sheets

    @property
    def sheet1(self):
        return self.sheets[0]

    def worksheet(self, title):
        return next(s for s in self.sheets if s.title == title)

    def worksheets(self):
        return self.sheets

    def add_worksheet(self, title, rows, cols):
        sheet = FakeWorksheet(title)
        self.sheets.append(sheet)
        return sheet


class FakeClient:
    def __init__(self, spreadsheet):
        self.spreadsheet = spreadsheet
        self.opened = None

    def open_by_url(self, url):
        self.opened = ("url", url)
        return self.spreadsheet

    def open_by_key(self, key):
        self.opened = ("key", key)
        return self.spreadsheet


GOOGLE_ROWS = [["Date", "Product", "Qty", "Price"], [46027, "Laptop", 1, 999.5], ["", "", "", ""],
               [46028, "Mouse", "x", 20]]


def test_load_google_sheet_by_url():
    sheet = FakeWorksheet("Sheet1", GOOGLE_ROWS)
    client = FakeClient(FakeSpreadsheet([sheet]))

    result, spreadsheet = load_google_sheet(client, "https://docs.google.com/spreadsheets/d/abc/edit")

    assert client.opened[0] == "url"
    assert sheet.render_option == "UNFORMATTED_VALUE"
    assert [(s.date, s.product, s.total) for s in result.sales] == [(date(2026, 1, 5), "Laptop", 999.5)]
    assert result.issues[0].row == 4
    assert result.source == "Google Sheets › Shop sales › Sheet1"


def test_load_google_sheet_by_key_and_worksheet():
    client = FakeClient(FakeSpreadsheet([FakeWorksheet("Notes"), FakeWorksheet("2026", GOOGLE_ROWS)]))

    result, _ = load_google_sheet(client, "  abc123 ", worksheet="2026")

    assert client.opened == ("key", "abc123")
    assert len(result.sales) == 1


def test_publish_summary_creates_then_replaces_tab():
    spreadsheet = FakeSpreadsheet([FakeWorksheet("Sheet1", GOOGLE_ROWS)])
    summary = summarize([sale(date(2026, 1, 5), price=200.0)])

    publish_summary(spreadsheet, summary)
    publish_summary(spreadsheet, summary)

    tabs = [s.title for s in spreadsheet.sheets]
    assert tabs == ["Sheet1", SUMMARY_SHEET]
    written = spreadsheet.worksheet(SUMMARY_SHEET).rows
    assert written[1] == ["Total revenue", 200.0, "", ""]
    assert len({len(row) for row in written}) == 1  # a clean rectangle
    assert summary_rows(summary)[7] == ["Jan 2026", 1, 200.0, ""]


def test_cli_writes_report(excel_file, tmp_path, capsys):
    output = tmp_path / "report.xlsx"

    assert main([str(excel_file), "-o", str(output), "--year", "2026"]) == EXIT_OK

    out = capsys.readouterr().out
    assert "Revenue" in out and "3,050.00" in out and "1 row(s) skipped" in out
    assert load_workbook(output)["Summary"]["C5"].value == 3050


def test_cli_default_output_name(csv_file, capsys):
    assert main([str(csv_file)]) == EXIT_OK
    assert (csv_file.parent / "export report.xlsx").exists()


def test_cli_says_when_no_sales_match(csv_file, tmp_path, capsys):
    assert main([str(csv_file), "--from", "2099-01-01", "-o", str(tmp_path / "r.xlsx")]) == EXIT_OK
    assert "No sales" in capsys.readouterr().err


def test_cli_never_replaces_the_sales_file(excel_file, capsys):
    before = excel_file.read_bytes()
    assert main([str(excel_file), "-o", str(excel_file)]) == EXIT_ERROR
    assert "would replace the sales file" in capsys.readouterr().err and excel_file.read_bytes() == before


def test_cli_adds_the_file_ending(excel_file, tmp_path):
    assert main([str(excel_file), "-o", str(tmp_path / "january.2026")]) == EXIT_OK
    assert (tmp_path / "january.2026.xlsx").exists()


def test_cli_errors(tmp_path, capsys):
    assert main([str(tmp_path / "missing.xlsx")]) == EXIT_ERROR
    bad = tmp_path / "bad.csv"
    bad.write_text("a,b\n1,2\n", encoding="utf-8")
    assert main([str(bad)]) == EXIT_ERROR
    assert "Missing column" in capsys.readouterr().err


@pytest.mark.parametrize("args", [[], ["x.xlsx", "--google", "url"], ["--google", "url"],
                                  ["x.xlsx", "--publish"]])
def test_cli_usage_errors(args):
    with pytest.raises(SystemExit) as error:
        main(args)
    assert error.value.code == 2


def test_gui_helpers():
    cards = summary_cards(summarize([sale(date(2026, 1, 5), price=1234.5)]))

    assert [(c.title, c.value) for c in cards][:3] == [("Revenue", "1,234.50"), ("Orders", "1"),
                                                       ("Average order", "1,234.50")]
    assert cards[3].value == "Jan 2026" and cards[4].note == "100.0% of revenue"
    assert short_money(1_250_000) == "1.2M" and short_money(45_000) == "45K" and short_money(980) == "980"
    assert default_report_name("sales.xlsx › Sales", "2026").startswith("sales 2026 report ")
    assert default_report_name("Google Sheets › Shop sales › Sheet1", ALL_YEARS).startswith("Shop sales report ")


def test_window_shows_data(excel_file):
    tk = pytest.importorskip("tkinter")
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display available")
    root.withdraw()

    from sales_report.gui import App
    from sales_report.loader import load_file

    try:
        app = App(root)
        app.set_result(load_file(excel_file))
        assert app.card_widgets[0][1].cget("text") == "3,050.00"
        assert len(app.months_table.tree.get_children()) == 4  # Jan-Apr, March empty
        assert len(app.issues_table.tree.get_children()) == 1
        assert app.year_box.cget("values")[0] == ALL_YEARS
        assert not app.sheet_box.winfo_manager()

        result = load_file(excel_file)
        result.other_sheets = ["Feb"]
        app.set_result(result)
        assert app.sheet_box.winfo_manager() and app.sheet_box.cget("values") == ("Sales", "Feb")
        assert "1 more hold sales" in app.status.get()
    finally:
        root.destroy()


def test_an_unexpected_error_is_shown_once(monkeypatch):
    import types

    from sales_report import gui as module

    shown = []
    window = types.SimpleNamespace()
    module.show_errors(window)
    error = ValueError("odd file")

    def showerror(title, text):
        shown.append(text)
        window.report_callback_exception(ValueError, error, None)  # it repeats while the message is open

    monkeypatch.setattr(module.messagebox, "showerror", showerror)
    window.report_callback_exception(ValueError, error, None)
    assert len(shown) == 1 and "ValueError: odd file" in shown[0]
