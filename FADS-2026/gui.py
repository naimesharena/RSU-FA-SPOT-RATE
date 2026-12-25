#!/usr/bin/env python3
"""Tkinter interface for the existing FADS 2026 report and source layout."""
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

import gui_service as service
from client_inputs import InputError, MARKET_FILES, SOURCE, ticker


TABS = {
    "gl": ("G&L Sales", "G&L Expanded — sale transactions", "Add G&L workbook(s)"),
    "holdings": ("ByStatus Holdings", "ByStatus Expanded — Sellable holdings lots", "Add ByStatus workbook(s)"),
    "pdf": ("PDF Statements", "PDF statements — balances and position controls", "Add PDF statement(s)"),
    "prior": ("Prior workbook", "Optional prior FA workbook — comparison only", "Add prior workbook(s)"),
    "other": ("Other / lots", "Standard lots CSV / other broker workbooks", "Add lots workbook(s)"),
}
MARKETS = {"stock": "Stock / market-data workbook", "rbi": "RBI USD reference workbook", "sbi": "SBI TT BUY workbook (historical)"}
EXCEL_TYPES = [("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("Excel workbooks", "*.xlsx *.xlsm"), ("CSV files", "*.csv")]
PDF_TYPES = [("PDF statements", "*.pdf"), ("Statement CSV / Excel", "*.csv *.xlsx *.xlsm")]


class FADSApp(tk.Tk):
    def __init__(self, initial_mode="original"):
        super().__init__()
        self.title("FADS 2026 – Form 1 Stock Report | Foreign Assets & Income Tax Working Tool")
        self.geometry("1080x800")
        self.minsize(920, 700)
        self.configure(bg="#f3f6fa")
        if initial_mode not in {"original", "single", "client"}:
            initial_mode = "original"
        self.state = service.initial_state(initial_mode)
        self.report_type = tk.StringVar(value=self.state.get("report_type", initial_mode))
        self.original = tk.BooleanVar(value=self.report_type.get() == "original")
        self.single = tk.BooleanVar(value=self.report_type.get() == "single")
        self.holder = tk.StringVar(value=self.state["holder"])
        self.source = tk.StringVar(value=self.state["source_dir"])
        self.output = tk.StringVar(value=self.state["output"])
        self.market = {key: tk.StringVar(value=self.state["market"].get(key, "")) for key in MARKET_FILES}
        self.trees = {}
        self.tab_frames = {}
        self.file_buttons = {}
        self.market_buttons = {}
        self.map_rows = []
        self.result = None
        self.busy = False
        self._mode_original = None
        self._current_mode = None
        self._output_custom = False
        self.events = queue.Queue()
        self._style()
        self._build()
        self._set_mode()
        self._render_files()
        self._render_maps()
        self.status.configure(text=self.state["status"])
        self.after(100, self._poll)

    def _style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background="#f3f6fa")
        style.configure("Card.TFrame", background="#ffffff", relief="flat")
        style.configure("TLabel", background="#f3f6fa", foreground="#243247", font=("Segoe UI", 10))
        style.configure("Title.TLabel", font=("Segoe UI", 21, "bold"), foreground="#17365d")
        style.configure("Sub.TLabel", font=("Segoe UI", 10), foreground="#607086")
        style.configure("Section.TLabel", font=("Segoe UI", 12, "bold"), foreground="#17365d", background="#ffffff")
        style.configure("Card.TLabel", background="#ffffff", foreground="#243247")
        style.configure("Hint.TLabel", background="#ffffff", foreground="#607086", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 10), padding=(9, 6))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), background="#1769aa", foreground="white", padding=(12, 8))
        style.map("Accent.TButton", background=[("active", "#12588f"), ("disabled", "#9bb3c7")], foreground=[("disabled", "#ffffff")])
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("Card.TRadiobutton", background="#ffffff", foreground="#243247")

    def _mode(self):
        value = str(self.report_type.get() or "original").lower()
        return value if value in {"original", "single", "client"} else "original"

    def _is_original(self):
        return self._mode() == "original"

    def _is_single(self):
        return self._mode() == "single"

    def _is_client(self):
        return self._mode() == "client"

    def _build(self):
        actionbar = ttk.Frame(self, padding=(18, 8))
        actionbar.pack(side="bottom", fill="x")
        ttk.Separator(actionbar, orient="horizontal").pack(side="top", fill="x", pady=(0, 7))
        self.status = ttk.Label(actionbar, text="Ready", style="Sub.TLabel", wraplength=630)
        self.status.pack(side="left", fill="x", expand=True)
        self.generate_button = ttk.Button(actionbar, text="Generate new Excel working file", style="Accent.TButton", command=self._generate)
        self.generate_button.pack(side="right")
        self.open_button = ttk.Button(actionbar, text="Open report", command=self._open_report, state="disabled")
        self.open_button.pack(side="right", padx=(0, 8))

        main = ttk.Frame(self, padding=(24, 18))
        main.pack(fill="both", expand=True)
        ttk.Label(main, text="FADS 2026 – Form 1 Stock Report", style="Title.TLabel").pack(anchor="w")
        ttk.Label(main, text="Foreign Assets & Income Tax Working Tool • 31 March 2026 • original workbook, simplified single-sheet report, or another client — one GUI.", style="Sub.TLabel", wraplength=980).pack(anchor="w", pady=(3, 13))
        top = ttk.Frame(main)
        top.pack(fill="x", pady=(0, 13))
        top.columnconfigure(0, weight=1, uniform="top")
        top.columnconfigure(1, weight=1, uniform="top")
        left = ttk.Frame(top, style="Card.TFrame", padding=14)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right = ttk.Frame(top, style="Card.TFrame", padding=14)
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ttk.Label(left, text="1  Reporting period & holder", style="Section.TLabel").pack(anchor="w")
        mode = ttk.Frame(left, style="Card.TFrame")
        mode.pack(fill="x", pady=(9, 3))
        ttk.Radiobutton(mode, text="Original supplied report", variable=self.report_type, value="original", style="Card.TRadiobutton", command=self._set_mode).pack(side="left")
        ttk.Radiobutton(mode, text="Single-sheet simplified", variable=self.report_type, value="single", style="Card.TRadiobutton", command=self._set_mode).pack(side="left", padx=(10, 0))
        ttk.Radiobutton(mode, text="Another client / selected inputs", variable=self.report_type, value="client", style="Card.TRadiobutton", command=self._set_mode).pack(side="left", padx=(10, 0))
        holder_row = ttk.Frame(left, style="Card.TFrame")
        holder_row.pack(fill="x", pady=(8, 0))
        ttk.Label(holder_row, text="Full holder name", style="Card.TLabel", width=20).pack(side="left")
        self.holder_entry = ttk.Entry(holder_row, textvariable=self.holder)
        self.holder_entry.pack(side="left", fill="x", expand=True)
        self.holder.trace_add("write", self._holder_changed)
        self._path_row(left, "Source folder", self.source, self._choose_source, readonly=True, attr="source_button")
        self._path_row(left, "Output Excel file", self.output, self._choose_output, attr="output_entry")
        self.output_entry.bind("<KeyRelease>", lambda event: setattr(self, "_output_custom", True))
        ttk.Label(left, text="Fixed: 31-Mar-2026  |  RBI 30-Mar-2026 ₹94.6543 by default. Original workbook is preserved; GUI creates a separate file.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(8, 0))
        self.mode_hint = ttk.Label(left, text="", style="Hint.TLabel", wraplength=465)
        self.mode_hint.pack(anchor="w", pady=(4, 0))

        ttk.Label(right, text="2  Stock and exchange-rate sources", style="Section.TLabel").pack(anchor="w")
        ttk.Label(right, text="Bundled market workbooks are loaded automatically; overrides are optional. Stock: average low/high. RBI is for FADS; SBI is historical only.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(7, 2))
        for key, title in MARKETS.items():
            self._path_row(right, title, self.market[key], lambda key=key: self._choose_market(key), readonly=True, attr=key, market=True)
        reset = ttk.Button(right, text="Reset to bundled market files", command=self._reset_market)
        reset.pack(anchor="w", pady=(8, 0))
        self.market_buttons["reset"] = reset

        middle = ttk.Frame(main)
        middle.pack(fill="both", expand=True)
        middle.columnconfigure(0, weight=1, uniform="middle")
        middle.columnconfigure(1, weight=1, uniform="middle")
        middle.rowconfigure(0, weight=1)
        left = ttk.Frame(middle, style="Card.TFrame", padding=14)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right = ttk.Frame(middle, style="Card.TFrame", padding=14)
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ttk.Label(left, text="3  Choose source worksheets", style="Section.TLabel").pack(anchor="w")
        ttk.Label(left, text="Tickers are discovered from broker files. A matching stock sheet is selected automatically; for a custom workbook, choose its sheet. Blank means auto (flat ticker rows or bundled sheets).", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
        map_frame = ttk.Frame(left, style="Card.TFrame")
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
        self.refresh_button = ttk.Button(left, text="Refresh ticker mappings", command=self._refresh)
        self.refresh_button.pack(anchor="w", pady=(8, 0))

        ttk.Label(right, text="4  Transaction & statement files", style="Section.TLabel").pack(anchor="w")
        ttk.Label(right, text="Existing files are preloaded; no renaming or reorganization is required. Select Another client to add or remove files. Prior and statements are optional.", style="Hint.TLabel", wraplength=465).pack(anchor="w", pady=(6, 7))
        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill="both", expand=True)
        for key, (title, heading, add_label) in TABS.items():
            tab = ttk.Frame(self.notebook, padding=8)
            self.tab_frames[key] = tab
            self.notebook.add(tab, text=f"{title} (0)")
            self.trees[key] = self._file_tab(tab, key, heading, add_label)

        ttk.Label(main, text="Important: calculation working paper only. Review source completeness, residential status, cost basis and applicable FADS rules with a qualified tax professional before filing.", style="Sub.TLabel", wraplength=1000).pack(anchor="w", pady=(12, 0))

    def _path_row(self, parent, title, variable, command, readonly=False, attr=None, market=False):
        row = ttk.Frame(parent, style="Card.TFrame")
        row.pack(fill="x", pady=(7, 0))
        ttk.Label(row, text=title, style="Card.TLabel", width=27).pack(side="left")
        entry = ttk.Entry(row, textvariable=variable, state="readonly" if readonly else "normal")
        entry.pack(side="left", fill="x", expand=True, padx=6)
        button = ttk.Button(row, text="Browse", command=command)
        button.pack(side="left")
        if attr:
            if market:
                self.market_buttons[attr] = button
            else:
                setattr(self, attr, button if readonly else entry)

    def _file_tab(self, parent, key, heading, add_label):
        ttk.Label(parent, text=heading, style="Section.TLabel").pack(anchor="w", pady=(0, 6))
        controls = ttk.Frame(parent, style="Card.TFrame")
        controls.pack(fill="x", pady=(0, 6))
        add = ttk.Button(controls, text=add_label, command=lambda: self._add_files(key))
        add.pack(side="left")
        remove = ttk.Button(controls, text="Remove selected", command=lambda: self._remove_files(key))
        remove.pack(side="left", padx=6)
        self.file_buttons[key] = (add, remove)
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

    def _set_mode(self):
        mode = self._mode()
        original = mode == "original"
        client = mode == "client"
        self.original.set(original)
        self.single.set(mode == "single")
        if self._current_mode is not None and mode != self._current_mode:
            self._output_custom = False
        if mode in {"original", "single"}:
            if self._current_mode == "client":
                try:
                    state = service.scan_source(SOURCE)
                    self.state.update(state)
                    self.source.set(state["source_dir"])
                    for key, variable in self.market.items():
                        variable.set(state["market"][key])
                    self._render_files()
                    self._render_maps()
                except (OSError, ValueError) as exc:
                    messagebox.showerror("Could not load original sources", str(exc), parent=self)
            self.holder.set(service.ORIGINAL_HOLDER)
        elif self.holder.get() == service.ORIGINAL_HOLDER:
            self.holder.set("")
        self._current_mode = mode
        self._mode_original = original
        if not self._output_custom:
            self._suggest_output()
        self.holder_entry.configure(state="readonly" if original else "normal")
        self.source_button.configure(state="disabled" if original else "normal")
        self.refresh_button.configure(state="normal" if client else "disabled")
        for button in self.market_buttons.values():
            button.configure(state="disabled" if original else "normal")
        for add, remove in self.file_buttons.values():
            add.configure(state="normal" if client else "disabled")
            remove.configure(state="normal" if client else "disabled")
        for _, _, symbol_entry, combo in self.map_rows:
            symbol_entry.configure(state="normal" if client else "disabled")
            combo.configure(state="readonly" if client else "disabled")
        if original:
            hint = "Original mode uses supplied source/ files and the original holder; select Another client to change them."
        elif mode == "single":
            hint = "Single-sheet mode creates one Form 1 Stocks sheet (summary + transaction-wise details + AO:AQ verify formulas). Holder defaults to the original holder; select a source folder if needed. File selections and mappings are ignored."
        else:
            hint = "Enter a holder, then add/remove files or select a source folder. No folder or filename changes are required."
        self.mode_hint.configure(text=hint)

    def _suggest_output(self):
        holder = self.holder.get().strip()
        if self._is_single():
            self.output.set(str(service.suggested_output(holder or service.ORIGINAL_HOLDER, single=True)))
        elif self._is_original():
            self.output.set(str(service.suggested_output(service.ORIGINAL_HOLDER, True)))
        elif holder:
            try:
                self.output.set(str(service.suggested_output(holder, source_dir=self.source.get())))
            except InputError:
                self.output.set("")
        else:
            self.output.set("")

    def _holder_changed(self, *_):
        if self._is_client() and not self._output_custom:
            self._suggest_output()

    def _render_files(self):
        for key, tree in self.trees.items():
            for item in tree.get_children():
                tree.delete(item)
            for file in self.state["files"][key]:
                path = file["path"]
                if not tree.exists(path):
                    tree.insert("", "end", iid=path, values=(file["name"], file["relative"]))
            self.notebook.tab(self.tab_frames[key], text=f"{TABS[key][0]} ({len(self.state['files'][key])})")

    def _render_maps(self):
        for child in self.map_inner.winfo_children():
            child.destroy()
        self.map_rows = []
        if not self.state["tickers"]:
            ttk.Label(self.map_inner, text="No ticker detected yet. Add broker files and refresh.", style="Hint.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=7)
            return
        ttk.Label(self.map_inner, text="Symbol", style="Section.TLabel").grid(row=0, column=0, sticky="w", padx=4, pady=3)
        ttk.Label(self.map_inner, text="Price history sheet", style="Section.TLabel").grid(row=0, column=1, sticky="w", padx=4, pady=3)
        names = [sheet["name"] for sheet in self.state["stock_sheets"]]
        for index, symbol in enumerate(self.state["tickers"], 1):
            symbol_var = tk.StringVar(value=symbol)
            sheet_var = tk.StringVar(value=self.state["ticker_sheets"].get(symbol, ""))
            symbol_entry = ttk.Entry(self.map_inner, textvariable=symbol_var, width=13, state="normal" if self._is_client() else "disabled")
            symbol_entry.grid(row=index, column=0, sticky="ew", padx=4, pady=3)
            combo = ttk.Combobox(self.map_inner, textvariable=sheet_var, values=names, width=30, state="readonly" if self._is_client() else "disabled")
            combo.grid(row=index, column=1, sticky="ew", padx=4, pady=3)
            self.map_rows.append((symbol, symbol_var, symbol_entry, combo))
        self.map_inner.columnconfigure(1, weight=1)

    def _mapping(self):
        output = {}
        for original, variable, _, combo in self.map_rows:
            symbol = ticker(variable.get()) or original
            output[symbol] = combo.get().strip()
        return output

    def _refresh(self):
        try:
            details = service.refresh_files(self.state["files"], self.market["stock"].get(), self._mapping())
            self.state.update(details)
            self._render_maps()
            self.status.configure(text=f"Found {len(self.state['tickers'])} ticker(s) and {len(self.state['stock_sheets'])} stock worksheet(s).")
        except (OSError, ValueError) as exc:
            self.status.configure(text=str(exc))
            messagebox.showerror("Could not refresh sources", str(exc), parent=self)

    def _choose_source(self):
        if self._is_original():
            return
        selected = filedialog.askdirectory(title="Choose existing source folder (no restructuring required)", initialdir=self.source.get() or str(SOURCE), parent=self)
        if not selected:
            return
        try:
            state = service.scan_source(selected)
            self.state.update(state)
            self.source.set(state["source_dir"])
            for key, variable in self.market.items():
                variable.set(state["market"][key])
            if not self._output_custom:
                self._suggest_output()
            self._render_files()
            self._render_maps()
            self.status.configure(text="Source folder loaded — existing broker, prior and statement files were discovered.")
        except (OSError, ValueError) as exc:
            self.status.configure(text=str(exc))
            messagebox.showerror("Could not load source folder", str(exc), parent=self)

    def _add_files(self, key):
        if not self._is_client():
            return
        paths = filedialog.askopenfilenames(title=f"Select {TABS[key][0]} files", filetypes=PDF_TYPES if key == "pdf" else EXCEL_TYPES, parent=self)
        if not paths:
            return
        if isinstance(paths, str):
            paths = self.tk.splitlist(paths)
        for path in paths:
            if not path:
                continue
            file = service.file_item(path)
            if file["path"] not in {item["path"] for item in self.state["files"][key]}:
                self.state["files"][key].append(file)
        self._render_files()
        if key in {"gl", "holdings", "other"}:
            self._refresh()
        self.notebook.select(self.tab_frames[key])
        self.status.configure(text="Files selected. They are read in place; no copying or renaming is required.")

    def _remove_files(self, key):
        if not self._is_client():
            return
        selected = self.trees[key].selection()
        if not selected:
            return
        self.state["files"][key] = [item for item in self.state["files"][key] if item["path"] not in selected]
        self._render_files()
        if key in {"gl", "holdings", "other"}:
            self._refresh()
        self.status.configure(text="Selected files removed from this run; source files were not changed.")

    def _choose_market(self, key):
        if self._is_original():
            return
        selected = filedialog.askopenfilename(title=f"Select {MARKETS[key]}", filetypes=EXCEL_TYPES, parent=self)
        if not selected:
            return
        self.market[key].set(selected)
        if key == "stock" and self._is_client():
            self._refresh()
        note = "This override also applies in single-sheet mode; missing files fall back to the selected source/bundled market workbooks."
        self.status.configure(text=f"{key.upper()} workbook selected. {note}")

    def _reset_market(self):
        if self._is_original():
            return
        for key, variable in self.market.items():
            variable.set(str(service.BUNDLED_MARKET / MARKET_FILES[key]))
        if self._is_client():
            self._refresh()
        self.status.configure(text="Bundled stock, RBI and SBI workbooks restored.")

    def _choose_output(self):
        default_name = "FADS_2026_Single_Sheet_Report.xlsx" if self._is_single() else "FADS_2026_Form_1_Stock_Report.xlsx"
        selected = filedialog.asksaveasfilename(title="Save new FADS Excel working file", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")], initialfile=Path(self.output.get()).name if self.output.get() else default_name, parent=self)
        if selected:
            self._output_custom = True
            self.output.set(selected)

    def _payload(self):
        mode = self._mode()
        return {"report_type": mode, "mode": mode, "single": mode == "single", "original": mode == "original",
                "holder": self.holder.get(), "source_dir": self.source.get(), "output": self.output.get(),
                "files": self.state["files"], "market": {key: var.get() for key, var in self.market.items()}, "ticker_sheets": self._mapping()}

    def _generate(self):
        if self.busy:
            return
        if self._is_client() and not self.holder.get().strip():
            messagebox.showerror("Holder required", "Enter the full holder name for another client.", parent=self)
            self.holder_entry.focus_set()
            return
        if not self.output.get():
            self._choose_output()
            if not self.output.get():
                return
        path = Path(self.output.get()).expanduser().resolve()
        if path == service.ORIGINAL_REPORT.resolve() or path.is_relative_to(SOURCE.resolve()):
            messagebox.showerror("Output protected", "The original workbook and source folders are protected. Choose a different output path.", parent=self)
            return
        if path.is_file() and not messagebox.askyesno("Replace existing workbook?", f"{path}\n\nReplace this existing Excel file? The original committed report is never overwritten by the GUI.", parent=self):
            return
        self.busy = True
        self.generate_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.status.configure(text="Generating workbook from selected sources…")
        payload = self._payload()
        def worker():
            try:
                self.events.put((True, service.generate(payload)))
            except Exception as exc:
                self.events.put((False, (exc, traceback.format_exc())))
        threading.Thread(target=worker, name="fads-report", daemon=True).start()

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
            self.status.configure(text=f"Created {result['filename']} — {result['lots']} lots; {result['in_scope']} in scope; {len(result['warnings'])} input warning(s).")
            review = "Review the single Form 1 Stocks sheet, including transaction-wise details and AO:AQ verify formulas, before filing." if result.get("report_type") == "single" or result.get("single") else "Open Guide and Reconciliation and validate before filing."
            messagebox.showinfo("Working file created", f"Saved new workbook:\n{result['output']}\n\nHolder: {result['holder']}\nLots: {result['lots']} ({result['in_scope']} in scope)\nInput warnings: {len(result['warnings'])}\n\n{review}", parent=self)
        else:
            exc, _ = result
            self.status.configure(text=f"Generation stopped — {exc}")
            messagebox.showerror("Could not generate workbook", str(exc), parent=self)
        self.after(100, self._poll)

    def _open_report(self):
        if not self.result:
            return
        path = self.result["output"]
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except OSError as exc:
            messagebox.showerror("Could not open report", f"{exc}\n\nOpen this file manually:\n{path}", parent=self)


def main(argv=None, initial_mode=None):
    if argv is not None:
        import argparse

        parser = argparse.ArgumentParser(description="Open the FADS 2026 desktop GUI.")
        parser.add_argument("--single", "--single-sheet", dest="single", action="store_true", help="Open in simplified single-sheet mode")
        parser.add_argument("--client", action="store_true", help="Open in another-client mode")
        args = parser.parse_args(argv)
        initial_mode = "single" if args.single else ("client" if args.client else "original")
    FADSApp(initial_mode or "original").mainloop()


if __name__ == "__main__":
    main()
