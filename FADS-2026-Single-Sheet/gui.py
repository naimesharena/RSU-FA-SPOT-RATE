#!/usr/bin/env python3
"""Tkinter GUI for the simplified single-sheet FADS 2026 report.

This folder only: the GUI calls ``code/build_report.py`` in this same
folder. Launch it with ``python run_app.py`` (or double-click Run-GUI.bat).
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
from build_report import BASE, BUNDLED_INPUTS, DEFAULT_HOLDER, ReportError, build_report

DEFAULT_OUTPUT = BASE / "output" / "FADS_2026_Single_Sheet_Report.xlsx"


def generate_report(payload):
    """Validate GUI payload values and build the workbook (shared by GUI/tests)."""
    holder = str(payload.get("holder") or "").strip() or DEFAULT_HOLDER
    input_dir = str(payload.get("input_dir") or "").strip()
    market_dir = str(payload.get("market_dir") or "").strip() or None
    output = str(payload.get("output") or "").strip()
    if output and Path(output).suffix.lower() != ".xlsx":
        raise ReportError("Output must end in .xlsx.")
    if input_dir and not Path(input_dir).is_dir():
        raise ReportError(f"Input folder does not exist: {input_dir}")
    return build_report(
        holder=holder,
        input_dir=Path(input_dir) if input_dir else None,
        output=Path(output) if output else None,
        market_dir=Path(market_dir) if market_dir else None,
    )


class SingleSheetApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("FADS 2026 – Single-Sheet Stock Report")
        self.geometry("780x440")
        self.minsize(660, 380)
        self.configure(bg="#f3f6fa")

        self.holder = tk.StringVar(value=DEFAULT_HOLDER)
        self.input_dir = tk.StringVar(value=str(BUNDLED_INPUTS))
        self.market_dir = tk.StringVar(value="")
        self.output = tk.StringVar(value=str(DEFAULT_OUTPUT))
        self.result = None
        self.busy = False
        self.events = queue.Queue()

        self._build()
        self.after(100, self._poll)

    def _build(self):
        main = ttk.Frame(self, padding=18)
        main.pack(fill="both", expand=True)
        ttk.Label(main, text="FADS 2026 – Simplified Single-Sheet Report", font=("", 16, "bold")).pack(anchor="w")
        ttk.Label(
            main,
            text="One worksheet (Form 1 Stocks): summary at top, transaction-wise details below, "
                 "AO:AQ Rule 3 verify formulas. Valuation date 31 March 2026.",
            wraplength=720,
        ).pack(anchor="w", pady=(4, 12))

        self._text_row(main, "Holder name", self.holder)
        self._path_row(main, "Input folder", self.input_dir, self._choose_input_dir)
        self._path_row(main, "Market override folder (optional)", self.market_dir, self._choose_market_dir)
        self._path_row(main, "Output Excel file", self.output, self._choose_output)

        ttk.Label(
            main,
            text="Input folder must contain broker/ (expanded G&L + ByStatus workbooks) and market/ "
                 "(US_Stock_History.xlsx, RBI_USD.xlsx, SBI_TT_BUY_USD.xlsx). Leave the market override "
                 "blank to use the input folder's market files. Column AE stays blank unless an optional "
                 "prior workbook is placed in inputs/previous/.",
            wraplength=720,
        ).pack(anchor="w", pady=(10, 0))

        buttons = ttk.Frame(main)
        buttons.pack(fill="x", pady=(14, 0))
        self.generate_button = ttk.Button(buttons, text="Generate single-sheet report", command=self._generate)
        self.generate_button.pack(side="left")
        self.open_button = ttk.Button(buttons, text="Open report", command=self._open_report, state="disabled")
        self.open_button.pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="Use bundled inputs", command=self._use_bundled).pack(side="right")

        self.status = ttk.Label(main, text="Ready — bundled inputs are selected.", wraplength=720)
        self.status.pack(anchor="w", pady=(12, 0))

    def _text_row(self, parent, title, variable):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=title, width=34).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True, padx=6)

    def _path_row(self, parent, title, variable, command):
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=4)
        ttk.Label(row, text=title, width=34).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Browse", command=command).pack(side="left")

    def _use_bundled(self):
        self.input_dir.set(str(BUNDLED_INPUTS))
        self.market_dir.set("")
        self.status.configure(text="Bundled inputs selected (inputs/broker + inputs/market in this folder).")

    def _choose_input_dir(self):
        selected = filedialog.askdirectory(title="Choose input folder (broker/ and market/ subfolders)", initialdir=self.input_dir.get() or str(BASE), parent=self)
        if selected:
            self.input_dir.set(selected)

    def _choose_market_dir(self):
        selected = filedialog.askdirectory(title="Choose market override folder (optional)", initialdir=self.market_dir.get() or str(BUNDLED_INPUTS / "market"), parent=self)
        if selected:
            self.market_dir.set(selected)

    def _choose_output(self):
        selected = filedialog.asksaveasfilename(
            title="Save single-sheet report", defaultextension=".xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
            initialfile=Path(self.output.get()).name or DEFAULT_OUTPUT.name, parent=self)
        if selected:
            self.output.set(selected)

    def _payload(self):
        return {"holder": self.holder.get(), "input_dir": self.input_dir.get(),
                "market_dir": self.market_dir.get(), "output": self.output.get()}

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
        self.status.configure(text="Generating single-sheet report…")

        def worker():
            try:
                self.events.put((True, generate_report(payload)))
            except Exception as exc:  # surfaced in the GUI, not swallowed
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
            self.status.configure(
                text=f"Created {result['output'].name} — {len(result['groups'])} group(s), "
                     f"{len(result['lots'])} lots, total \u20b9{total:,.2f}, {len(warnings)} warning(s).")
            messagebox.showinfo(
                "Report created",
                f"Saved:\n{result['output']}\n\nGroups: {len(result['groups'])}; lots: {len(result['lots'])}; "
                f"total \u20b9{total:,.2f}.\nWarnings: {len(warnings)}\n\n"
                "Review the single Form 1 Stocks sheet before filing.",
                parent=self)
        else:
            exc, _ = result
            self.status.configure(text=f"Generation stopped — {exc}")
            messagebox.showerror("Could not generate report", str(exc), parent=self)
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
