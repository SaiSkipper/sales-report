"""Desktop app for Sales Report, built with Tkinter.

Start it with:  sales-report-app   or   python -m sales_report.gui
"""

from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
import traceback
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

from .analysis import Summary, filter_sales, summarize, years
from .excel_report import build_report
from .loader import LoadResult, load_file

SAMPLE_FILE = Path(__file__).resolve().parent.parent / "sample_data" / "sales.xlsx"
ALL_YEARS = "All years"

COLORS = {
    "bg": "#f3f4f6", "card": "#ffffff", "border": "#e5e7eb", "text": "#111827", "muted": "#6b7280",
    "accent": "#2563eb", "good": "#16a34a", "bad": "#dc2626", "bar": "#3b82f6", "bar_best": "#1d4ed8",
}
FONT = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 8)
FONT_BOLD = ("Segoe UI Semibold", 10)
FONT_TITLE = ("Segoe UI Semibold", 16)
FONT_VALUE = ("Segoe UI Semibold", 18)


# --------------------------------------------------------------------------- pure helpers


@dataclass(frozen=True)
class Card:
    title: str
    value: str
    note: str = ""


def money(value: float) -> str:
    return f"{value:,.2f}"


def short_money(value: float) -> str:
    """Compact amounts for chart labels: 1,234,567 -> 1.2M, 45,300 -> 45K."""
    for limit, suffix in ((1_000_000, "M"), (1_000, "K")):
        if abs(value) >= limit:
            return f"{value / limit:.1f}{suffix}".replace(".0", "")
    return f"{value:.0f}"


def summary_cards(summary: Summary) -> list[Card]:
    best = summary.best_month
    top = summary.top_product
    return [
        Card("Revenue", money(summary.revenue)),
        Card("Orders", f"{summary.orders:,}", f"{summary.units:,} units"),
        Card("Average order", money(summary.average_order)),
        Card("Best month", best.label if best else "-", money(best.revenue) if best else ""),
        Card("Top product", top.name if top else "-", f"{top.share:.1%} of revenue" if top else ""),
    ]


def default_report_name(source: str, year: str) -> str:
    parts = source.split(" › ")
    if parts[0] == "Google Sheets" and len(parts) > 1:
        base = parts[1]  # the spreadsheet's title
    else:
        base = parts[0].rsplit(".", 1)[0] or "sales"
    suffix = "" if year == ALL_YEARS else f" {year}"
    return f"{base}{suffix} report {datetime.now():%Y-%m-%d}.xlsx"


# --------------------------------------------------------------------------- widgets


class BarChart(tk.Canvas):
    def __init__(self, master: tk.Misc, title: str) -> None:
        super().__init__(master, bg=COLORS["card"], highlightthickness=1, highlightbackground=COLORS["border"],
                         height=260)
        self.title = title
        self.data: list[tuple[str, float]] = []
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_data(self, data: list[tuple[str, float]]) -> None:
        self.data = data
        self.redraw()

    def redraw(self) -> None:
        self.delete("all")
        width, height = self.winfo_width(), self.winfo_height()
        self.create_text(16, 14, text=self.title, anchor="nw", font=FONT_BOLD, fill=COLORS["text"])
        if not self.data or width < 80:
            return
        top, bottom, side = 60, 34, 18
        biggest = max(value for _, value in self.data) or 1
        slot = (width - 2 * side) / len(self.data)
        bar_width = max(4.0, slot * 0.66)
        baseline = height - bottom
        label_every = max(1, round(46 / slot))
        self.create_line(side, baseline, width - side, baseline, fill=COLORS["border"])
        for index, (label, value) in enumerate(self.data):
            x0 = side + index * slot + (slot - bar_width) / 2
            middle = x0 + bar_width / 2
            bar_height = (baseline - top) * value / biggest
            color = COLORS["bar_best"] if value == biggest else COLORS["bar"]
            self.create_rectangle(x0, baseline - bar_height, x0 + bar_width, baseline, fill=color, width=0)
            if slot >= 30 or value == biggest:
                self.create_text(middle, baseline - bar_height - 4, text=short_money(value), anchor="s",
                                 font=FONT_SMALL, fill=COLORS["muted"])
            if index % label_every == 0:
                self.create_text(middle, baseline + 6, text=label, anchor="n", font=FONT_SMALL, fill=COLORS["muted"])


class Table(ttk.Frame):
    def __init__(self, master: tk.Misc, columns: list[tuple[str, int, str]], height: int = 10) -> None:
        super().__init__(master)
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings", height=height)
        for name, width, anchor in columns:
            self.tree.heading(name, text=name)
            self.tree.column(name, width=width, anchor=anchor, stretch=anchor == "w")
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def set_rows(self, rows: list[tuple], tag_for: Callable[[tuple], str | None] = lambda _r: None) -> None:
        self.tree.delete(*self.tree.get_children())
        for row in rows:
            tag = tag_for(row)
            self.tree.insert("", "end", values=row, tags=(tag,) if tag else ())


class GoogleDialog(tk.Toplevel):
    """Asks for the spreadsheet URL and the service account key file."""

    def __init__(self, master: tk.Tk, on_load: Callable[[str, Path, str], None]) -> None:
        super().__init__(master)
        self.title("Load from Google Sheets")
        self.configure(bg=COLORS["bg"], padx=20, pady=16)
        self.resizable(False, False)
        self.transient(master)
        self.on_load = on_load
        self.url, self.key, self.worksheet = tk.StringVar(), tk.StringVar(), tk.StringVar()

        ttk.Label(self, text="Spreadsheet link").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(self, textvariable=self.url, width=60).grid(row=0, column=1, columnspan=2, sticky="ew", pady=4)
        ttk.Label(self, text="Service account key").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(self, textvariable=self.key, width=48).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(self, text="Browse…", command=self._browse).grid(row=1, column=2, padx=(6, 0))
        ttk.Label(self, text="Worksheet (optional)").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(self, textvariable=self.worksheet, width=24).grid(row=2, column=1, sticky="w", pady=4)
        ttk.Label(self, style="Muted.TLabel", wraplength=520, justify="left", text=(
            "Share the spreadsheet with the e-mail address inside the key file (client_email). "
            "See the README for how to create a key.")).grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 12))
        buttons = ttk.Frame(self)
        buttons.grid(row=4, column=0, columnspan=3, sticky="e")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(buttons, text="Load", style="Accent.TButton", command=self._load).pack(side="right", padx=8)
        self.grab_set()

    def _browse(self) -> None:
        chosen = filedialog.askopenfilename(parent=self, title="Service account key",
                                            filetypes=[("JSON key", "*.json"), ("All files", "*.*")])
        if chosen:
            self.key.set(chosen)

    def _load(self) -> None:
        if not self.url.get().strip() or not self.key.get().strip():
            messagebox.showwarning("Google Sheets", "Fill in the spreadsheet link and the key file.", parent=self)
            return
        self.on_load(self.url.get().strip(), Path(self.key.get().strip()), self.worksheet.get().strip())
        self.destroy()


# --------------------------------------------------------------------------- main window


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.result: LoadResult | None = None
        self.summary: Summary | None = None
        self.sales = []
        self.path: Path | None = None  # the file on screen, None for a Google Sheet
        self._loading = False
        self._jobs: queue.Queue = queue.Queue()

        root.title("Sales Report")
        root.geometry("1200x820")
        root.minsize(980, 680)
        root.configure(bg=COLORS["bg"])
        self._setup_style()
        self._build()
        self._show(self.welcome)

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=FONT, background=COLORS["bg"], foreground=COLORS["text"])
        style.configure("Muted.TLabel", foreground=COLORS["muted"])
        style.configure("Title.TLabel", font=FONT_TITLE)
        style.configure("TButton", padding=(12, 6))
        style.configure("Accent.TButton", background=COLORS["accent"], foreground="white", borderwidth=0)
        style.map("Accent.TButton", background=[("active", "#1d4ed8"), ("disabled", "#93c5fd")],
                  foreground=[("disabled", "#eff6ff")])
        style.configure("Treeview", rowheight=26, background=COLORS["card"], fieldbackground=COLORS["card"])
        style.configure("Treeview.Heading", font=FONT_BOLD, background="#f9fafb", relief="flat")
        style.map("Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", COLORS["text"])])
        style.configure("TNotebook.Tab", padding=(16, 8), font=FONT_BOLD)
        style.map("TNotebook.Tab", background=[("selected", COLORS["card"])])

    def _build(self) -> None:
        header = ttk.Frame(self.root, padding=(16, 12, 16, 4))
        header.pack(fill="x")
        ttk.Label(header, text="Sales Report", style="Title.TLabel").pack(side="left")
        self.save_button = ttk.Button(header, text="Save Excel report…", style="Accent.TButton",
                                      command=self.save_report, state="disabled")
        self.save_button.pack(side="right")
        ttk.Button(header, text="Google Sheets…", command=self.open_google).pack(side="right", padx=8)
        ttk.Button(header, text="Open Excel / CSV…", command=self.open_file).pack(side="right")

        self.status = tk.StringVar(value="Open a sales file to start")
        ttk.Label(self.root, textvariable=self.status, style="Muted.TLabel", padding=(16, 4)).pack(side="bottom",
                                                                                                  fill="x")
        self.body = ttk.Frame(self.root, padding=(16, 0, 16, 8))
        self.body.pack(fill="both", expand=True)
        self._build_welcome()
        self._build_dashboard()

    def _build_welcome(self) -> None:
        self.welcome = ttk.Frame(self.body)
        inner = ttk.Frame(self.welcome)
        inner.place(relx=0.5, rely=0.42, anchor="center")
        ttk.Label(inner, text="Turn raw sales data into a report", style="Title.TLabel").pack()
        ttk.Label(inner, style="Muted.TLabel", justify="center", text=(
            "Open an Excel or CSV file with one sale per row (date, product, quantity, price…)\n"
            "or a Google Sheet. You get totals, trends and a formatted Excel report with charts."
        )).pack(pady=(6, 18))
        buttons = ttk.Frame(inner)
        buttons.pack()
        ttk.Button(buttons, text="Open Excel / CSV…", style="Accent.TButton", command=self.open_file).pack(side="left")
        if SAMPLE_FILE.is_file():
            ttk.Button(buttons, text="Try the sample data", command=lambda: self.load_path(SAMPLE_FILE)).pack(
                side="left", padx=8)

    def _build_dashboard(self) -> None:
        self.dashboard = ttk.Frame(self.body)

        bar = ttk.Frame(self.dashboard)
        bar.pack(fill="x", pady=(0, 8))
        self.source_label = ttk.Label(bar, style="Muted.TLabel")
        self.source_label.pack(side="left")
        self.year_var = tk.StringVar(value=ALL_YEARS)
        self.year_box = ttk.Combobox(bar, textvariable=self.year_var, state="readonly", width=12)
        self.year_box.pack(side="right")
        self.year_box.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        ttk.Label(bar, text="Show").pack(side="right", padx=6)
        self.sheet_var = tk.StringVar()  # only shown for a workbook with sales on several sheets
        self.sheet_box = ttk.Combobox(bar, textvariable=self.sheet_var, state="readonly", width=16)
        self.sheet_box.bind("<<ComboboxSelected>>", lambda _e: self.load_path(self.path, self.sheet_var.get()))
        self.sheet_label = ttk.Label(bar, text="Sheet")

        cards = ttk.Frame(self.dashboard)
        cards.pack(fill="x", pady=(0, 12))
        self.card_widgets = []
        for column in range(5):
            cards.columnconfigure(column, weight=1, uniform="cards")
            frame = tk.Frame(cards, bg=COLORS["card"], highlightthickness=1, highlightbackground=COLORS["border"],
                             padx=14, pady=10)
            frame.grid(row=0, column=column, sticky="nsew", padx=(0 if column == 0 else 10, 0))
            widgets = (tk.Label(frame, bg=COLORS["card"], fg=COLORS["muted"], font=FONT),
                       tk.Label(frame, bg=COLORS["card"], fg=COLORS["text"], font=FONT_VALUE, anchor="w"),
                       tk.Label(frame, bg=COLORS["card"], fg=COLORS["muted"], font=FONT_SMALL))
            for widget in widgets:
                widget.pack(anchor="w")
            self.card_widgets.append(widgets)

        self.tabs = ttk.Notebook(self.dashboard)
        self.tabs.pack(fill="both", expand=True)

        monthly = ttk.Frame(self.tabs, padding=12)
        self.chart = BarChart(monthly, "Revenue by month")
        self.chart.pack(fill="x")
        self.months_table = Table(monthly, [("Month", 120, "w"), ("Orders", 90, "e"), ("Units", 90, "e"),
                                            ("Revenue", 140, "e"), ("Growth", 100, "e")], height=8)
        self.months_table.tree.tag_configure("up", foreground=COLORS["good"])
        self.months_table.tree.tag_configure("down", foreground=COLORS["bad"])
        self.months_table.pack(fill="both", expand=True, pady=(12, 0))
        self.tabs.add(monthly, text="Monthly")

        group_columns = [("Name", 260, "w"), ("Orders", 90, "e"), ("Units", 90, "e"), ("Revenue", 140, "e"),
                         ("Share", 90, "e")]
        products = ttk.Frame(self.tabs, padding=12)
        self.products_table = Table(products, [("Product", 280, "w"), ("Category", 140, "w")] + group_columns[1:])
        self.products_table.pack(fill="both", expand=True)
        self.tabs.add(products, text="Products")

        groups = ttk.Frame(self.tabs, padding=12)
        groups.columnconfigure(0, weight=1)
        groups.columnconfigure(1, weight=1)
        groups.rowconfigure(0, weight=1)
        self.categories_table = Table(groups, [("Category", 200, "w")] + group_columns[1:])
        self.categories_table.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        self.regions_table = Table(groups, [("Region", 200, "w")] + group_columns[1:])
        self.regions_table.grid(row=0, column=1, sticky="nsew")
        self.tabs.add(groups, text="Categories & regions")

        issues = ttk.Frame(self.tabs, padding=12)
        ttk.Label(issues, style="Muted.TLabel", text="These rows could not be read and are left out of the report. "
                                                     "Fix them in the source file and open it again.").pack(anchor="w")
        self.issues_table = Table(issues, [("Row", 80, "e"), ("Problem", 700, "w")])
        self.issues_table.pack(fill="both", expand=True, pady=(8, 0))
        self.tabs.add(issues, text="Data issues")

    def _show(self, frame: ttk.Frame) -> None:
        for child in (self.welcome, self.dashboard):
            child.pack_forget()
        frame.pack(fill="both", expand=True)

    # ------------------------------------------------------------------ loading

    def open_file(self) -> None:
        chosen = filedialog.askopenfilename(title="Open sales data", filetypes=[
            ("Excel or CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")])
        if chosen:
            self.load_path(Path(chosen))

    def load_path(self, path: Path, sheet: str | None = None) -> None:
        self._run(lambda: load_file(path, sheet), f"Reading {path.name}…", path)

    def open_google(self) -> None:
        GoogleDialog(self.root, self.load_google)

    def load_google(self, url: str, key: Path, worksheet: str) -> None:
        def job() -> LoadResult:
            from .sheets import connect, load_google_sheet

            result, _spreadsheet = load_google_sheet(connect(key), url, worksheet or None)
            return result

        self._run(job, "Connecting to Google Sheets…")

    def _run(self, job: Callable[[], Any], message: str, path: Path | None = None) -> None:
        """Run slow work (reading files, network) in a thread so the window stays responsive."""
        if self._loading:  # one file at a time, or the slower one would win
            return
        self._loading, self._next_path = True, path
        self.status.set(message)
        self.root.config(cursor="watch")

        def worker() -> None:
            try:
                self._jobs.put(("ok", job()))
            except Exception as error:  # shown to the user instead of crashing the app
                self._jobs.put(("error", error))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self._check_job)

    def _check_job(self) -> None:
        try:
            outcome, payload = self._jobs.get_nowait()
        except queue.Empty:
            self.root.after(100, self._check_job)
            return
        self.root.config(cursor="")
        self._loading = False
        if outcome == "error":
            self.status.set("Could not load the data")
            if self.result:
                self.sheet_var.set(self.result.sheet)
            messagebox.showerror("Sales Report", f"Could not load the data:\n\n{payload}")
            return
        self.path = self._next_path
        self.set_result(payload)

    def set_result(self, result: LoadResult) -> None:
        self.result = result
        options = [ALL_YEARS] + [str(y) for y in reversed(years(result.sales))]
        self.year_box.configure(values=options)
        self.year_var.set(ALL_YEARS)
        self.sheet_label.pack_forget()
        self.sheet_box.pack_forget()
        if result.other_sheets:
            self.sheet_box.configure(values=[result.sheet, *result.other_sheets])
            self.sheet_var.set(result.sheet)
            self.sheet_box.pack(side="right", padx=(0, 10))
            self.sheet_label.pack(side="right", padx=6)
        self.save_button.configure(state="normal")
        self._show(self.dashboard)
        self.refresh()

    # ------------------------------------------------------------------ display

    def refresh(self) -> None:
        if self.result is None:
            return
        year = self.year_var.get()
        self.sales = filter_sales(self.result.sales, year=None if year == ALL_YEARS else int(year))
        self.summary = summary = summarize(self.sales)

        period = (f"{summary.first_date:%d %b %Y} – {summary.last_date:%d %b %Y}" if summary.first_date else "no data")
        self.source_label.configure(text=f"{self.result.source}   ·   {period}")
        for (title, value, note), card in zip(self.card_widgets, summary_cards(summary), strict=False):
            title.configure(text=card.title)
            value.configure(text=card.value)
            note.configure(text=card.note)

        self.chart.set_data([(m.month.strftime("%b %y"), m.revenue) for m in summary.months])
        self.months_table.set_rows(
            [(m.label, f"{m.orders:,}", f"{m.units:,}", money(m.revenue),
              "" if m.growth is None else f"{m.growth:+.1%}") for m in summary.months],
            tag_for=lambda row: "up" if row[4].startswith("+") else "down" if row[4].startswith("-") else None)

        def group_rows(rows):
            return [(r.name, f"{r.orders:,}", f"{r.units:,}", money(r.revenue), f"{r.share:.1%}") for r in rows]

        self.products_table.set_rows([(r.name, r.category, f"{r.orders:,}", f"{r.units:,}", money(r.revenue),
                                       f"{r.share:.1%}") for r in summary.products])
        self.categories_table.set_rows(group_rows(summary.categories))
        self.regions_table.set_rows(group_rows(summary.regions))
        self.issues_table.set_rows([(issue.row, issue.reason) for issue in self.result.issues])
        self.tabs.tab(3, text=f"Data issues ({len(self.result.issues)})")

        skipped = f" · {len(self.result.issues)} rows skipped (see Data issues)" if self.result.issues else ""
        if self.result.other_sheets:
            skipped += f" · only the sheet {self.result.sheet} is shown, {len(self.result.other_sheets)} more hold sales"
        self.status.set(f"{len(self.sales):,} sales loaded{skipped}")

    # ------------------------------------------------------------------ saving

    def save_report(self) -> None:
        if self.result is None or self.summary is None:
            return
        target = filedialog.asksaveasfilename(
            title="Save Excel report", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
            initialfile=default_report_name(self.result.source, self.year_var.get()))
        if not target:
            return
        if self.path and Path(target).resolve() == self.path.resolve():
            messagebox.showerror("Sales Report", "That is the sales file itself. Choose another name for the report.")
            return
        try:
            path = build_report(self.summary, self.sales, self.result.issues, Path(target),
                                source=self.result.source)
        except PermissionError:
            messagebox.showerror("Sales Report", "Could not save the file. Is it open in Excel? Close it and try again.")
            return
        except (OSError, ValueError) as error:
            messagebox.showerror("Sales Report", f"Could not save the report:\n\n{error}")
            return
        self.status.set(f"Report saved to {path}")
        if hasattr(os, "startfile") and messagebox.askyesno("Sales Report", "Report saved. Open it now?"):
            try:
                os.startfile(path)  # opens with Excel or whatever program handles .xlsx
            except OSError:
                messagebox.showinfo("Sales Report", f"No program to open .xlsx files was found.\nThe report is at:\n{path}")


def show_errors(root: tk.Tk) -> None:
    """Show an unexpected error in the window: the Windows download has no console to print one to."""
    showing = False

    def show(_kind: type[BaseException], error: BaseException, _trace: object) -> None:
        nonlocal showing
        if sys.stderr:
            traceback.print_exception(error)
        if not showing:  # an error that repeats must not pile up windows
            showing = True
            messagebox.showerror("Something went wrong",
                                 f"That did not work because of an unexpected error:\n\n{type(error).__name__}: {error}")
            showing = False

    root.report_callback_exception = show


def main() -> None:
    try:  # sharp text on high-DPI Windows screens; must happen before the window exists
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except (ImportError, AttributeError, OSError):
        pass
    root = tk.Tk()
    if getattr(sys, "frozen", False):
        root.iconbitmap(default=sys.executable)
    show_errors(root)
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
