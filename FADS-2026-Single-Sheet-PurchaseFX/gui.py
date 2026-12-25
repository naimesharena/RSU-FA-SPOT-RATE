#!/usr/bin/env python3
"""Tkinter GUI for the simplified single-sheet FADS 2026 report.

Same layout as the previous FADS GUI (holder/output, stock and
exchange-rate sources, source-worksheet mapping, transaction file tabs),
but only for the single-sheet version and only using this folder.
There is no source-folder field: the files listed/selected in the
Transaction & statement files tabs are exactly what gets read.
Launch with ``python run_app.py`` (or double-click Run-GUI.bat).
"""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent / "code"))
import openpyxl

from build_report import BASE, BUNDLED_INPUTS, DEFAULT_HOLDER, MARKET_FILES, ReportError, _valid_ticker, build_report, field, normalize, sheet_data, _lot_sheet_mode

DEFAULT_OUTPUT = BASE / "output" / "FADS_2026_Single_Sheet_Report.xlsx"
BUNDLED_MARKET = BUNDLED_INPUTS / "market"
TABS = {
    "gl": ("G&L Sales", "G&L Expanded — sale transactions", "Add G&L workbook(s)"),
    "holdings": ("ByStatus Holdings", "ByStatus Expanded — Sellable holdings lots", "Add ByStatus workbook(s)"),
    "pdf": ("PDF Statements", "PDF statements — kept for reference; not read by the generator", "Add PDF statement(s)"),
    "prior": ("Prior workbook", "Optional prior FA workbook — column AE reference only", "Add prior workbook(s)"),
    "other": ("Other / lots", "Other broker workbooks", "Add broker workbook(s)"),
}
MARKETS = {"stock": "Stock / market-data workbook", "rbi": "RBI USD reference workbook", "sbi": "SBI TT BUY workbook (historical)"}
EXCEL_TYPES = [("Excel workbooks", "*.xlsx *.xlsm")]
PDF_TYPES = [("PDF statements", "*.pdf"), ("Excel workbooks", "*.xlsx *.xlsm")]
BROKER_TABS = ("gl", "holdings", "other")


def _sheetnames(path):
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return []
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _classify(path):
    if path.suffix.lower() == ".pdf":
        return "pdf"
    names = {"".join(ch for ch in name.lower() if ch.isalnum()) for name in _sheetnames(path)}
    if any("gl" in name or name in {"sales", "transactions"} for name in names):
        return "gl"
    if any("sellable" in name or "holding" in name or "bystatus" in name for name in names):
        return "holdings"
    return "other"


def _tickers_from_broker_files(broker_paths, stock_sheets):
    """Actual tickers in the selected broker workbooks (Symbol/Ticker column)."""
    found = []
    for raw in broker_paths:
        path = Path(raw)
        if path.suffix.lower() not in {".xlsx", ".xlsm"} or not path.is_file():
            continue
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception:
            continue
        try:
            for ws in wb.worksheets:
                index, rows = sheet_data(ws)
                mode, _relaxed = _lot_sheet_mode(normalize(ws.title), index)
                if mode is None:
                    continue
                for values in rows:
                    ticker = str(field(values, index, "Symbol", "Ticker", "Stock") or "").strip().upper()
                    if _valid_ticker(ticker) and ticker not in found:
                        found.append(ticker)
        finally:
            wb.close()
    if not found:
        found = [sheet.strip().upper() for sheet in stock_sheets if _valid_ticker(sheet.strip().upper())]
    return found


def refresh_mappings(broker_paths, stock_path=None):
    """Tickers + stock sheets implied by the selected broker files and stock workbook."""
    stock_file = Path(stock_path).expanduser() if stock_path else BUNDLED_MARKET / MARKET_FILES["stock"]
    if not stock_file.is_file():
        stock_file = BUNDLED_MARKET / MARKET_FILES["stock"]
    stock_sheets = _sheetnames(stock_file)
    tickers = _tickers_from_broker_files(broker_paths, stock_sheets)
    ticker_sheets = {ticker: "" for ticker in tickers}  # no prefilled mapping in this variant; blank = auto (sheet named after ticker)
    return {"tickers": tickers, "stock_sheets": stock_sheets, "ticker_sheets": ticker_sheets}


def scan_bundled():
    """Preload the bundled file lists/market defaults (initial GUI state only)."""
    files = {key: [] for key in TABS}
    broker_dir = BUNDLED_INPUTS / "broker"
    if broker_dir.is_dir():
        for path in sorted(broker_dir.iterdir()):
            if path.is_file() and not path.name.startswith("~$") and path.suffix.lower() in {".xlsx", ".xlsm", ".pdf"}:
                files[_classify(path)].append(str(path))
    prior_dir = BUNDLED_INPUTS / "previous"
    if prior_dir.is_dir():
        for path in sorted(prior_dir.glob("*.xlsx")) + sorted(prior_dir.glob("*.xlsm")):
            if not path.name.startswith("~$"):
                files["prior"].append(str(path))
    market = {key: str(BUNDLED_MARKET / filename) if (BUNDLED_MARKET / filename).is_file() else ""
              for key, filename in MARKET_FILES.items()}
    broker_paths = [p for key in BROKER_TABS for p in files[key]]
    return {"files": files, "market": market, **refresh_mappings(broker_paths, market["stock"])}


def generate_report(payload):
    """Validate GUI payload values and build the workbook (shared by GUI/tests).

    The broker/prior files listed in the GUI tabs are passed explicitly;
    there is no source-folder input.
    """
    holder = str(payload.get("holder") or "").strip()
    if not holder:
        raise ReportError("Enter the full holder name (no name is prefilled in this variant).")
    output = str(payload.get("output") or "").strip()
    if output and Path(output).suffix.lower() != ".xlsx":
        raise ReportError("Output must end in .xlsx.")
    broker_files = payload.get("broker_files")
    if broker_files is not None:
        broker_files = [str(p) for p in broker_files if p]
    prior_files = payload.get("prior_files")
    if prior_files is not None:
        prior_files = [str(p) for p in prior_files if p]
    market_files = {}
    market = payload.get("market")
    if isinstance(market, dict):
        for key in MARKET_FILES:
            value = market.get(key)
            if value and Path(value).is_file():
                market_files[key] = str(Path(value).expanduser().resolve())
    return build_report(
        holder=holder,
        output=Path(output) if output else None,
        market_dir=str(payload.get("market_dir") or "").strip() or None,
        market_files=market_files or None,
        broker_files=broker_files,
        prior_files=prior_files,
    )


class SingleSheetApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FADS 2026 – Form 1 Stock Report | Single-Sheet (Purchase-Date FX)")
        self.geometry("1080x800")
        self.minsize(920, 700)
        self.configure(bg="#f3f6fa")
        self.state = scan_bundled()
        self.files = {key: list(value) for key, value in self.state["files"].items()}
        self.holder = tk.StringVar(value="")  # no prefilled holder name in this variant
        self.output = tk.StringVar(value=str(DEFAULT_OUTPUT))
        self.market = {key: tk.StringVar(value=self.state["market"].get(key, "")) for key in MARKET_FILES}
        self.trees = {}
        self.tab_frames = {}
        self.map_rows = []
        self.result = None
        self.busy = False
        self.events = queue.Queue()
        self._style()
        self._build()
        self._render_files()
        self._render_maps()
        self.status.configure(text="Ready — bundled broker files are loaded in the tabs below. Add/remove files there; there is no source folder to set.")
        self.after(100, self._poll)

    def _style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background="#f3f6fa")
        style.configure("Card.TFrame", background="#ffffff", relief="flat")
        style.configure("TLabel", background="#f3f6fa", foreground="#243247", font=("", 10))
        style.configure("Title.TLabel", font=("", 21, "bold"), foreground="#17365d")
        style.configure("Sub.TLabel", font=("", 10), foreground="#607086")
        style.configure("Section.TLabel", font=("", 12, "bold"), foreground="#17365d", background="#ffffff")
        style.configure("Card.TLabel", background="#ffffff", foreground="#243247")
        style.configure("Hint.TLabel", background="#ffffff", foreground="#607086", font=("", 9))
        style.configure("TButton", font=("", 10), padding=(9, 6))
        style.configure("Accent.TButton", font=("", 10, "bold"), background="#1769aa", foreground="white", padding=(12, 8))
        style.map("Accent.TButton", background=[("active", "#12588f"), ("disabled", "#9bb3c7")], foreground=[("disabled", "#ffffff")])
        style.configure("Treeview", font=("", 9), rowheight=25)
        style.configure("Treeview.Heading", font=("", 9, "bold"))

    def _build(self):
        actionbar = ttk.Frame(self, padding=(18, 8))
        actionbar.pack(side="bottom", fill="x")
        ttk.Separator(actionbar, orient="horizontal").pack(side="top", fill="x", pady=(0, 7))
        self.status = ttk.Label(actionbar, text="Ready", wraplength=630)
        self.status.pack(side="left", fill="x", expand=True)
        self.generate_button = ttk.Button(actionbar, text="Generate new Excel working file", command=self._generate)
        self.generate_button.pack(side="right")
        self.open_button = ttk.Button(actionbar, text="Open report", command=self._open_report, state="disabled")
        self.open_button.pack(side="right", padx=(0, 8))

        main = ttk.Frame(self, padding=(24, 18))
        main.pack(fill="both", expand=True)
        ttk.Label(main, text="FADS 2026 – Form 1 Stock Report", style="Title.TLabel").pack(anchor="w")
        ttk.Label(main, text="Foreign Assets & Income Tax Working Tool • 31 March 2026 • simplified single-sheet report — one Form 1 Stocks worksheet.", style="Sub.TLabel", wraplength=980).pack(anchor="w", pady=(3, 13))

        top = ttk.Frame(main)
        top.pack(fill="x", pady=(0, 13))
        top.columnconfigure(0, weight=1, uniform="top")
        top.columnconfigure(1, weight=1, uniform="top")
        left = ttk.Frame(top, style="Card.TFrame", padding=14)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right = ttk.Frame(top, style="Card.TFrame", padding=14)
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))

        ttk.Label(left, text="1  Reporting period & holder", style="Section.TLabel").pack(anchor="w")
        ttk.Label(left, text="Single-sheet simplified, purchase-date FX variant (only mode in this folder). Enter the holder name and select input files in section 4 below — there is no source folder and no prefilled name or sheet mapping.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(7, 2))
        self._path_row(left, "Full holder name", self.holder, None)
        self._path_row(left, "Output Excel file", self.output, self._choose_output)
        ttk.Label(left, text="Fixed: 31-Mar-2026  |  RBI 30-Mar-2026 ₹94.6543 by default.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(8, 0))
        ttk.Label(left, text="The broker workbooks listed in the G&L Sales, ByStatus Holdings and Other/lots tabs are the files read for generation. Use Add/Remove there to change them; bundled files are preloaded.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(4, 0))

        ttk.Label(right, text="2  Stock and exchange-rate sources", style="Section.TLabel").pack(anchor="w")
        ttk.Label(right, text="Required valuation data: the stock workbook gives low/high per ticker (average = Rule 3 price) and the RBI workbook gives the \u20b9 rate; SBI is historical only. Bundled files are loaded — Browse to replace them with updated files containing your tickers (e.g. an ADBE sheet).", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(7, 2))
        for key, title in MARKETS.items():
            self._path_row(right, title, self.market[key], lambda key=key: self._choose_market(key), readonly=True)
        reset = ttk.Button(right, text="Reset to bundled market files", command=self._reset_market)
        reset.pack(anchor="w", pady=(8, 0))
        ttk.Label(right, text="Default RBI: 30-Mar-2026 • ₹94.6543", style="Hint.TLabel").pack(anchor="w", pady=(6, 0))

        middle = ttk.Frame(main)
        middle.pack(fill="both", expand=True)
        middle.columnconfigure(0, weight=1, uniform="middle")
        middle.columnconfigure(1, weight=1, uniform="middle")
        middle.rowconfigure(0, weight=1)
        mleft = ttk.Frame(middle, style="Card.TFrame", padding=14)
        mleft.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        mright = ttk.Frame(middle, style="Card.TFrame", padding=14)
        mright.grid(row=0, column=1, sticky="nsew", padx=(8, 0))

        ttk.Label(mleft, text="3  Choose source worksheets", style="Section.TLabel").pack(anchor="w")
        ttk.Label(mleft, text="Tickers are discovered from the broker workbooks selected in section 4. A matching stock sheet is selected automatically.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
        map_frame = ttk.Frame(mleft, style="Card.TFrame")
        map_frame.pack(fill="both", expand=True)
        self.map_canvas = tk.Canvas(map_frame, bg="white", highlightthickness=0)
        scroll = ttk.Scrollbar(map_frame, orient="vertical", command=self.map_canvas.yview)
        self.map_inner = ttk.Frame(self.map_canvas, style="Card.TFrame")
        self.map_inner.bind("<Configure>", lambda event: self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all")))
        self.map_canvas.bind("<Configure>", lambda event: self.map_canvas.itemconfigure(self.map_window, width=event.width))
        self.map_window = self.map_canvas.create_window((0, 0), window=self.map_inner, anchor="nw")
        self.map_canvas.configure(yscrollcommand=scroll.set)
        self.map_canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.refresh_button = ttk.Button(mleft, text="Refresh ticker mappings", command=self._refresh)
        self.refresh_button.pack(anchor="w", pady=(8, 0))

        ttk.Label(mright, text="4  Transaction & statement files", style="Section.TLabel").pack(anchor="w")
        ttk.Label(mright, text="These selected files are the inputs — there is no source folder. Broker workbooks in the G&L/ByStatus/Other tabs are read for generation; add or remove them here. Prior workbook (optional) only fills column AE.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
        self.notebook = ttk.Notebook(mright)
        self.notebook.pack(fill="both", expand=True)
        for key, (title, heading, add_label) in TABS.items():
            tab = ttk.Frame(self.notebook, padding=8)
            self.tab_frames[key] = tab
            self.notebook.add(tab, text=f"{title} (0)")
            self.trees[key] = self._file_tab(tab, key, heading, add_label)

        ttk.Label(main, text="Important: calculation working paper only. Review source completeness, residential status, cost basis and applicable FADS rules with a qualified tax professional before filing.", style="Sub.TLabel", wraplength=1000).pack(anchor="w", pady=(12, 0))

    def _path_row(self, parent, title, variable, command, readonly=False):
        row = ttk.Frame(parent, style="Card.TFrame")
        row.pack(fill="x", pady=(7, 0))
        ttk.Label(row, text=title, style="Card.TLabel", width=27).pack(side="left")
        entry = ttk.Entry(row, textvariable=variable, state="readonly" if readonly else "normal")
        entry.pack(side="left", fill="x", expand=True, padx=6)
        if command is not None:
            ttk.Button(row, text="Browse", command=command).pack(side="left")
        return entry

    def _file_tab(self, parent, key, heading, add_label):
        ttk.Label(parent, text=heading, style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        controls = ttk.Frame(parent, style="Card.TFrame")
        controls.pack(fill="x", pady=(0, 6))
        ttk.Button(controls, text=add_label, command=lambda: self._add_files(key)).pack(side="left")
        ttk.Button(controls, text="Remove selected", command=lambda: self._remove_files(key)).pack(side="left", padx=6)
        tree_frame = ttk.Frame(parent, style="Card.TFrame")
        tree_frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(tree_frame, columns=("file", "folder"), show="headings", height=7, selectmode="extended")
        tree.heading("file", text="Selected file")
        tree.heading("folder", text="Folder / relative path")
        tree.column("file", width=240, anchor="w")
        tree.column("folder", width=180, anchor="w")
        scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        return tree

    def _broker_paths(self):
        return [p for key in BROKER_TABS for p in self.files[key]]

    def _render_files(self):
        for key, tree in self.trees.items():
            for item in tree.get_children():
                tree.delete(item)
            for path in self.files[key]:
                path_obj = Path(path)
                if not tree.exists(path):
                    tree.insert("", "end", iid=path, values=(path_obj.name, str(path_obj.parent)))
            self.notebook.tab(self.tab_frames[key], text=f"{TABS[key][0]} ({len(self.files[key])})")

    def _render_maps(self):
        for child in self.map_inner.winfo_children():
            child.destroy()
        self.map_rows = []
        if not self.state["tickers"]:
            ttk.Label(self.map_inner, text="No ticker detected yet. Add broker workbooks in section 4 and refresh.", style="Hint.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=7)
            return
        ttk.Label(self.map_inner, text="Symbol", style="Section.TLabel").grid(row=0, column=0, sticky="w", padx=4, pady=3)
        ttk.Label(self.map_inner, text="Price history sheet", style="Section.TLabel").grid(row=0, column=1, sticky="w", padx=4, pady=3)
        names = list(self.state["stock_sheets"])
        for index, symbol in enumerate(self.state["tickers"], 1):
            symbol_var = tk.StringVar(value=symbol)
            sheet_var = tk.StringVar(value=self.state["ticker_sheets"].get(symbol, ""))
            symbol_entry = ttk.Entry(self.map_inner, textvariable=symbol_var, width=13, state="disabled")
            symbol_entry.grid(row=index, column=0, sticky="ew", padx=4, pady=3)
            combo = ttk.Combobox(self.map_inner, textvariable=sheet_var, values=names, width=30, state="disabled")
            combo.grid(row=index, column=1, sticky="ew", padx=4, pady=3)
            self.map_rows.append((symbol, symbol_var, symbol_entry, combo))
        self.map_inner.columnconfigure(1, weight=1)

    def _mapping(self):
        output = {}
        for original, variable, _, combo in self.map_rows:
            output[variable.get().strip().upper() or original] = combo.get().strip()
        return output

    def _refresh(self):
        try:
            self.state.update(refresh_mappings(self._broker_paths(), self.market["stock"].get()))
            self._render_maps()
            self.status.configure(text=f"Found {len(self.state['tickers'])} ticker(s) and {len(self.state['stock_sheets'])} stock worksheet(s).")
        except (OSError, ValueError) as exc:
            self.status.configure(text=str(exc))
            messagebox.showerror("Could not refresh sources", str(exc), parent=self)

    def _add_files(self, key):
        paths = filedialog.askopenfilenames(title=f"Select {TABS[key][0]} files", filetypes=PDF_TYPES if key == "pdf" else EXCEL_TYPES, parent=self)
        if not paths:
            return
        if isinstance(paths, str):
            paths = self.tk.splitlist(paths)
        for path in paths:
            if path and str(path) not in self.files[key]:
                self.files[key].append(str(Path(path).expanduser().resolve()))
        self._render_files()
        if key in BROKER_TABS:
            self._refresh()
        self.notebook.select(self.tab_frames[key])
        self.status.configure(text="Files selected. They are read in place; no copying or renaming is required.")

    def _remove_files(self, key):
        selected = set(self.trees[key].selection())
        if not selected:
            return
        self.files[key] = [item for item in self.files[key] if item not in selected]
        self._render_files()
        if key in BROKER_TABS:
            self._refresh()
        self.status.configure(text="Selected files removed from this run; source files were not changed.")

    def _choose_market(self, key):
        selected = filedialog.askopenfilename(title=f"Select {MARKETS[key]}", filetypes=EXCEL_TYPES, parent=self)
        if selected:
            self.market[key].set(selected)
            if key == "stock":
                self._refresh()
            self.status.configure(text=f"{key.upper()} workbook selected. Missing files fall back to the bundled market workbooks.")

    def _reset_market(self):
        for key, filename in MARKET_FILES.items():
            candidate = BUNDLED_MARKET / filename
            self.market[key].set(str(candidate) if candidate.is_file() else "")
        self._refresh()
        self.status.configure(text="Bundled stock, RBI and SBI workbooks restored.")

    def _choose_output(self):
        selected = filedialog.asksaveasfilename(title="Save new FADS Excel working file", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")], initialfile=Path(self.output.get()).name if self.output.get() else DEFAULT_OUTPUT.name, parent=self)
        if selected:
            self.output.set(selected)

    def _payload(self):
        return {"holder": self.holder.get(), "output": self.output.get(),
                "broker_files": list(self._broker_paths()),
                "prior_files": list(self.files["prior"]),
                "market": {key: var.get() for key, var in self.market.items()},
                "ticker_sheets": self._mapping()}

    def _generate(self):
        if self.busy:
            return
        payload = self._payload()
        if not payload["holder"].strip():
            messagebox.showerror("Holder required", "Enter the full holder name (no name is prefilled in this variant).", parent=self)
            return
        if not payload["broker_files"]:
            messagebox.showerror("No broker files selected", "Add broker workbooks in the G&L Sales / ByStatus Holdings / Other tabs (section 4), then generate.", parent=self)
            return
        output_path = Path(payload["output"]).expanduser() if payload["output"] else None
        if output_path is not None and output_path.suffix.lower() != ".xlsx":
            messagebox.showerror("Output must be .xlsx", "Choose an output path ending in .xlsx.", parent=self)
            return
        if output_path is not None and output_path.is_file() and not messagebox.askyesno(
                "Replace existing workbook?", f"{output_path}\n\nReplace this existing Excel file?", parent=self):
            return
        self.busy = True
        self.generate_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.status.configure(text="Generating workbook from selected files…")

        def worker():
            try:
                self.events.put((True, generate_report(payload)))
            except Exception as exc:
                self.events.put((False, (exc, traceback.format_exc())))

        threading.Thread(target=worker, name="fads-single-sheet", daemon=True).start()

    def _poll(self):
        try:
            success, result = self.events.get_nowait()
        except queue.Empty:
            self.after(100, self._poll)
            return
        self.busy = False
        self.generate_button.configure(state="normal")
        if success:
            self.result = result
            self.open_button.configure(state="normal")
            total = sum(group.get("asset") or 0 for group in result["groups"])
            warnings = result.get("warnings", [])
            self.status.configure(text=f"Created {result['output'].name} — {len(result['lots'])} lots; {sum(lot['scope'] != 'Acquired after valuation' for lot in result['lots'])} in scope; {len(warnings)} input warning(s).")
            messagebox.showinfo("Working file created", f"Saved new workbook:\n{result['output']}\n\nHolder: {result['holder']}\nLots: {len(result['lots'])}; total \u20b9{total:,.2f}\nInput warnings: {len(warnings)}\n\nReview the single Form 1 Stocks sheet, including transaction-wise details and AO:AS verify formulas (Cost I at purchase-date RBI rate in AR/AS), before filing.", parent=self)
        else:
            exc, _ = result
            self.status.configure(text=f"Generation stopped — {exc}")
            messagebox.showerror("Could not generate workbook", str(exc), parent=self)
        self.after(100, self._poll)

    def _open_report(self):
        if not self.result:
            return
        path = str(self.result["output"])
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except OSError as exc:
            messagebox.showerror("Could not open report", f"{exc}\n\nOpen this file manually:\n{path}", parent=self)


def main():
    SingleSheetApp().mainloop()


if __name__ == "__main__":
    main()
