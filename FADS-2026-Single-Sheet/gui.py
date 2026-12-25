#!/usr/bin/env python3
"""Tkinter GUI for the simplified single-sheet FADS 2026 report.

Same layout as the previous FADS GUI (holder/source/output, stock and
exchange-rate sources, source-worksheet mapping, transaction file tabs),
but only for the single-sheet version and only using this folder:
``python run_app.py`` (or double-click Run-GUI.bat).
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

from build_report import BASE, BUNDLED_INPUTS, DEFAULT_HOLDER, MARKET_FILES, ReportError, build_report

DEFAULT_OUTPUT = BASE / "output" / "FADS_2026_Single_Sheet_Report.xlsx"
TABS = {
    "gl": ("G&L Sales", "G&L Expanded — sale transactions"),
    "holdings": ("ByStatus Holdings", "ByStatus Expanded — Sellable holdings lots"),
    "pdf": ("PDF Statements", "PDF statements — not used by the single-sheet generator"),
    "prior": ("Prior workbook", "Optional prior FA workbook — column AE reference only"),
    "other": ("Other / lots", "Other broker workbooks found in the input folder"),
}
MARKETS = {"stock": "Stock / market-data workbook", "rbi": "RBI USD reference workbook", "sbi": "SBI TT BUY workbook (historical)"}
EXCEL_TYPES = [("Excel workbooks", "*.xlsx *.xlsm")]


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


def _tickers_from_files(files, stock_sheets):
    found = []
    haystack = " ".join(path.name.upper() for group in files.values() for path in group)
    from build_report import ISSUERS

    for ticker, (issuer, *_rest) in ISSUERS.items():
        first = issuer.split()[0].upper()
        if ticker in haystack or first in haystack:
            found.append(ticker)
    if not found:
        found = [sheet for sheet in stock_sheets if sheet.upper() in ISSUERS]
    return found


def scan_inputs(root):
    """Discover broker/market/prior files in an existing-layout input folder."""
    root = Path(root).expanduser().resolve()
    files = {key: [] for key in TABS}
    broker_dir = root / "broker"
    if broker_dir.is_dir():
        for path in sorted(broker_dir.iterdir()):
            if not path.is_file() or path.name.startswith("~$"):
                continue
            if path.suffix.lower() in {".xlsx", ".xlsm", ".pdf"}:
                files[_classify(path)].append(path)
    prior_dir = root / "previous"
    if prior_dir.is_dir():
        for path in sorted(prior_dir.glob("*.xlsx")) + sorted(prior_dir.glob("*.xlsm")):
            if not path.name.startswith("~$"):
                files["prior"].append(path)
    market = {}
    for key, filename in MARKET_FILES.items():
        candidate = root / "market" / filename
        market[key] = str(candidate) if candidate.is_file() else ""
    stock_path = Path(market["stock"]) if market["stock"] else None
    stock_sheets = _sheetnames(stock_path) if stock_path else []
    tickers = _tickers_from_files(files, stock_sheets)
    ticker_sheets = {ticker: ticker if ticker in stock_sheets else "" for ticker in tickers}
    return {"source_dir": str(root), "files": files, "market": market,
            "tickers": tickers, "stock_sheets": stock_sheets, "ticker_sheets": ticker_sheets}


def generate_report(payload):
    """Validate GUI payload values and build the workbook (shared by GUI/tests)."""
    holder = str(payload.get("holder") or "").strip() or DEFAULT_HOLDER
    input_dir = str(payload.get("input_dir") or payload.get("source_dir") or "").strip()
    market_dir = str(payload.get("market_dir") or "").strip() or None
    output = str(payload.get("output") or "").strip()
    if output and Path(output).suffix.lower() != ".xlsx":
        raise ReportError("Output must end in .xlsx.")
    if input_dir and not Path(input_dir).is_dir():
        raise ReportError(f"Input folder does not exist: {input_dir}")
    market_files = {}
    market = payload.get("market")
    if isinstance(market, dict):
        for key in MARKET_FILES:
            value = market.get(key)
            if value and Path(value).is_file():
                market_files[key] = str(Path(value).expanduser().resolve())
    return build_report(
        holder=holder,
        input_dir=Path(input_dir) if input_dir else None,
        output=Path(output) if output else None,
        market_dir=Path(market_dir) if market_dir else None,
        market_files=market_files or None,
    )


class SingleSheetApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FADS 2026 – Form 1 Stock Report | Single-Sheet (Simplified)")
        self.geometry("1080x800")
        self.minsize(920, 700)
        self.configure(bg="#f3f6fa")
        self.state = scan_inputs(BUNDLED_INPUTS)
        self.holder = tk.StringVar(value=DEFAULT_HOLDER)
        self.source = tk.StringVar(value=str(BUNDLED_INPUTS))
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
        self.status.configure(text="Ready — bundled inputs are loaded. Single-sheet mode reads the expanded broker workbooks in the source folder.")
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
        ttk.Label(left, text="Single-sheet simplified (only mode in this folder).", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(7, 2))
        self._path_row(left, "Full holder name", self.holder, None)
        self._path_row(left, "Source folder", self.source, self._choose_source, readonly=True)
        self._path_row(left, "Output Excel file", self.output, self._choose_output)
        ttk.Label(left, text="Fixed: 31-Mar-2026  |  RBI 30-Mar-2026 ₹94.6543 by default.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(8, 0))
        ttk.Label(left, text="Single-sheet mode creates one Form 1 Stocks sheet (summary + transaction-wise details + AO:AQ verify formulas). Files are read from the source folder; file selections and mappings are shown for review and are not used to change inputs.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(4, 0))

        ttk.Label(right, text="2  Stock and exchange-rate sources", style="Section.TLabel").pack(anchor="w")
        ttk.Label(right, text="Bundled market workbooks are loaded automatically; overrides are optional. Stock: average low/high. RBI is for FADS; SBI is historical only.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(7, 2))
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
        ttk.Label(mleft, text="Tickers are discovered from the broker files in the source folder. A matching stock sheet is selected automatically.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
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
        ttk.Label(mright, text="Existing files are preloaded from the source folder; no renaming or reorganization is required. In single-sheet mode these are read automatically.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
        self.notebook = ttk.Notebook(mright)
        self.notebook.pack(fill="both", expand=True)
        for key, (title, heading) in TABS.items():
            tab = ttk.Frame(self.notebook, padding=8)
            self.tab_frames[key] = tab
            self.notebook.add(tab, text=f"{title} (0)")
            self.trees[key] = self._file_tab(tab, heading)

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

    def _file_tab(self, parent, heading):
        ttk.Label(parent, text=heading, style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        controls = ttk.Frame(parent, style="Card.TFrame")
        controls.pack(fill="x", pady=(0, 6))
        # Single-sheet mode reads the source folder automatically; selection editing is disabled.
        ttk.Button(controls, text="Add files", state="disabled").pack(side="left")
        ttk.Button(controls, text="Remove selected", state="disabled").pack(side="left", padx=6)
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

    def _render_files(self):
        for key, tree in self.trees.items():
            for item in tree.get_children():
                tree.delete(item)
            for path in self.state["files"][key]:
                if not tree.exists(str(path)):
                    tree.insert("", "end", iid=str(path), values=(path.name, str(path.parent)))
            self.notebook.tab(self.tab_frames[key], text=f"{TABS[key][0]} ({len(self.state['files'][key])})")

    def _render_maps(self):
        for child in self.map_inner.winfo_children():
            child.destroy()
        self.map_rows = []
        if not self.state["tickers"]:
            ttk.Label(self.map_inner, text="No ticker detected yet. Choose a source folder and refresh.", style="Hint.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=7)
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

    def _apply_state(self, state):
        self.state = state
        self.source.set(state["source_dir"])
        for key, variable in self.market.items():
            variable.set(state["market"].get(key, ""))
        self._render_files()
        self._render_maps()

    def _refresh(self):
        try:
            self._apply_state(scan_inputs(self.source.get() or BUNDLED_INPUTS))
            self.status.configure(text=f"Found {len(self.state['tickers'])} ticker(s) and {len(self.state['stock_sheets'])} stock worksheet(s).")
        except (OSError, ValueError) as exc:
            self.status.configure(text=str(exc))
            messagebox.showerror("Could not refresh sources", str(exc), parent=self)

    def _choose_source(self):
        selected = filedialog.askdirectory(title="Choose existing source folder (no restructuring required)", initialdir=self.source.get() or str(BUNDLED_INPUTS), parent=self)
        if not selected:
            return
        try:
            self._apply_state(scan_inputs(selected))
            self.status.configure(text="Source folder loaded — existing broker and market files were discovered.")
        except (OSError, ValueError) as exc:
            self.status.configure(text=str(exc))
            messagebox.showerror("Could not load source folder", str(exc), parent=self)

    def _choose_market(self, key):
        selected = filedialog.askopenfilename(title=f"Select {MARKETS[key]}", filetypes=EXCEL_TYPES, parent=self)
        if selected:
            self.market[key].set(selected)
            if key == "stock":
                self._refresh()
            self.status.configure(text=f"{key.upper()} workbook selected. Missing files fall back to the source/bundled market workbooks.")

    def _reset_market(self):
        self._refresh()
        self.status.configure(text="Bundled stock, RBI and SBI workbooks restored.")

    def _choose_output(self):
        selected = filedialog.asksaveasfilename(title="Save new FADS Excel working file", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")], initialfile=Path(self.output.get()).name if self.output.get() else DEFAULT_OUTPUT.name, parent=self)
        if selected:
            self.output.set(selected)

    def _payload(self):
        return {"holder": self.holder.get(), "input_dir": self.source.get(), "source_dir": self.source.get(),
                "market_dir": "", "output": self.output.get(),
                "market": {key: var.get() for key, var in self.market.items()},
                "ticker_sheets": self._mapping()}

    def _generate(self):
        if self.busy:
            return
        payload = self._payload()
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
        self.status.configure(text="Generating workbook from selected sources…")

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
            messagebox.showinfo("Working file created", f"Saved new workbook:\n{result['output']}\n\nHolder: {result['holder']}\nLots: {len(result['lots'])}; total \u20b9{total:,.2f}\nInput warnings: {len(warnings)}\n\nReview the single Form 1 Stocks sheet, including transaction-wise details and AO:AQ verify formulas, before filing.", parent=self)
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
