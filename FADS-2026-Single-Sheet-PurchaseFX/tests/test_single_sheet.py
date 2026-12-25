import hashlib
import importlib.util
import io
import sys
import tempfile
import types
import unittest
import zipfile
from contextlib import redirect_stdout
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

sys.dont_write_bytecode = True

import openpyxl
from openpyxl.formula import Tokenizer

BASE = Path(__file__).resolve().parents[1]
ROOT = BASE.parent
CODE = BASE / "code"
sys.path.insert(0, str(CODE))
from build_report import SHEET, ReportError, build_report, market_path


class SimplifiedSingleSheetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix="fads-simple-test-")
        cls.path = Path(cls.temp.name) / "simple.xlsx"
        cls.result = build_report(holder="DEEPAK KUMAR SINGH", output=cls.path)  # no prefilled holder in this variant
        cls.values = openpyxl.load_workbook(cls.path, data_only=True)
        cls.formulas = openpyxl.load_workbook(cls.path, data_only=False)
        cls.ws = cls.values[SHEET]
        cls.fws = cls.formulas[SHEET]
        cls.original_path = ROOT / "FADS-2026" / "FADS_2026_Form_1_Stock_Report.xlsx"
        cls.original = openpyxl.load_workbook(cls.original_path, data_only=True)
        cls.delivered = BASE / "output" / "FADS_2026_Single_Sheet_Report.xlsx"

    @classmethod
    def tearDownClass(cls):
        cls.values.close(); cls.formulas.close(); cls.original.close(); cls.temp.cleanup()

    def assert_number(self, actual, expected, places=6):
        if expected is None:
            self.assertIsNone(actual)
        else:
            self.assertIsInstance(actual, (int, float))
            self.assertAlmostEqual(actual, expected, places=places)

    def test_one_sheet_same_rows_columns_and_local_formulas(self):
        self.assertEqual(self.values.sheetnames, [SHEET])
        self.assertEqual(self.ws.sheet_state, "visible")
        # Form 1 summary remains rows 1-13; transaction-wise detail expands below it.
        # Columns AO:AS are the added Rule 3 / purchase-date FX verify workings.
        self.assertEqual(self.ws.dimensions, "A1:AS37")
        self.assertEqual((self.ws.max_row, self.ws.max_column), (37, 45))
        self.assertEqual(self.fws.freeze_panes, "D7")
        self.assertEqual(self.fws.auto_filter.ref, "A6:AS10")
        self.assertEqual(list(self.fws.tables), [])
        self.assertEqual(len(self.formulas._external_links), 0)
        with zipfile.ZipFile(self.path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any(name.startswith("xl/externalLinks/") for name in archive.namelist()))
        self.assertTrue(all(self.ws.cell(11, col).value in (None, "") for col in range(1, 46)))
        self.assertTrue(str(self.ws["A13"].value).startswith("Default (ix) is the sum of per-lot higher-of values"))
        self.assertTrue(str(self.ws["A15"].value).startswith("TRANSACTION-WISE DETAILS"))
        self.assertEqual(self.ws.cell(16, 11).value, self.ws.cell(6, 11).value)  # repeated year header
        self.assertEqual(self.ws["AO5"].value, "VERIFY • RULE 3 WORKINGS")
        self.assertTrue(str(self.ws["AO6"].value).startswith("VERIFY • Cost basis"))
        formulas = 0
        for row in self.fws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formulas += 1
                    self.assertNotIn("!", cell.value, (cell.coordinate, cell.value))
                    self.assertNotIn("[", cell.value, (cell.coordinate, cell.value))
                    self.assertTrue(Tokenizer(cell.value).items)
        self.assertGreater(formulas, 20)

    def test_values_dates_and_prices_match_original_form1(self):
        main = self.original["Form 1 Stocks"]
        for row in range(7, 13):
            for col in range(1, 41):
                if col == 31:  # AE: prior-workbook reference only; bundled folder has no prior workbook, so AE stays blank
                    continue
                if col == 9:  # I: Purchase Date FMV basis converted at purchase-date RBI in this variant (not valuation-date RBI)
                    continue
                if col in (15, 16, 29, 30, 36) and row in (7, 9, 12):  # O/P/AC/AD/AJ follow cost where cost > Rule 3 M; purchase-date FX lowers those lots
                    continue
                if col in (13, 15, 16, 24, 25, 26, 29, 30, 36) and row in (8, 12):  # sold group: M/O/P/X/Y/Z/AC/AD/AJ at sale-date RBI, not valuation-date RBI
                    continue
                expected = main.cell(row, col).value
                actual = self.ws.cell(row, col).value
                if isinstance(expected, (int, float)) and not isinstance(expected, bool):
                    self.assert_number(actual, expected)
                elif isinstance(expected, (date, datetime)):
                    actual_date = actual.date() if isinstance(actual, datetime) else actual
                    expected_date = expected.date() if isinstance(expected, datetime) else expected
                    self.assertEqual(actual_date, expected_date, (row, col))
        self.assertEqual([self.ws.cell(r, 1).value for r in (7, 8, 9)], ["AMD-H", "AMD-S", "QCOM-H"])
        self.assertEqual([self.ws.cell(r, 4).value for r in (7, 8, 9)], [669, 41, 152])
        self.assertEqual([self.ws.cell(r, 17).value for r in (7, 8, 9)], ["AMD", "AMD", "QCOM"])
        self.assertEqual([self.ws.cell(r, 18).value.date() if isinstance(self.ws.cell(r, 18).value, datetime) else self.ws.cell(r, 18).value for r in (7, 8, 9)],
                         [date(2026, 3, 31), date(2025, 8, 13), date(2026, 3, 31)])
        self.assertEqual([self.ws.cell(r, 24).value.date() if isinstance(self.ws.cell(r, 24).value, datetime) else self.ws.cell(r, 24).value for r in (7, 8, 9)],
                         [date(2026, 3, 30), date(2025, 8, 13), date(2026, 3, 30)])
        self.assertEqual([self.ws.cell(r, 25).value for r in (7, 8, 9)], [94.6543, 87.6956, 94.6543])  # row 8 (AMD-S, sold) uses sale-date RBI 87.6956 on 2025-08-13
        self.assertEqual((self.ws["T7"].value, self.ws["U7"].value, self.ws["V7"].value), (196.41, 204.0, 203.43))
        self.assert_number(self.ws["W7"].value, 200.205)
        self.assertEqual((self.ws["T9"].value, self.ws["U9"].value, self.ws["V9"].value), (125.78, 129.29, 128.78))
        self.assert_number(self.ws["W9"].value, 127.535)
        self.assert_number(self.ws["AH8"].value, 7633.590002)
        self.assert_number(self.ws["W8"].value, 186.185122)
        self.assert_number(self.ws["P12"].value, 15293092.072894562)
        self.assert_number(self.ws["M8"].value, 669432.2553793911)    # sale proceeds x sale-date RBI (row 8 X/Y)
        self.assert_number(self.ws["O8"].value, 669432.2553793911)
        self.assert_number(self.ws["O7"].value, 12743065.062007999)
        self.assert_number(self.ws["O9"].value, 1880594.7555071719)
        self.assert_number(self.ws["AD7"].value, 65338.35803449899)  # O minus M on the purchase-date FX basis
        # Cost (I) uses Purchase Date FMV only, converted at each lot's original purchase-date RBI rate
        # (AR/AS verify columns); Rule 3 M still uses the valuation-date RBI rate (Y), so M is unchanged
        # while O/P fall for lots whose cost previously exceeded M.
        self.assert_number(self.ws["I7"].value, 8580863.578418)
        self.assert_number(self.ws["I8"].value, 331276.28111543437)
        self.assert_number(self.ws["I9"].value, 1647282.412551387)
        self.assert_number(self.ws["I12"].value, 10559422.272084821)
        self.assert_number(self.ws["AR7"].value, 85.45452930564328)   # weighted-average purchase-date RBI rate, AMD-H
        self.assert_number(self.ws["AR9"].value, 74.66420630219334)   # weighted-average purchase-date RBI rate, QCOM-H
        self.assertEqual(self.ws["AS7"].value.date() if hasattr(self.ws["AS7"].value, "date") else self.ws["AS7"].value, date(2023, 8, 14))
        self.assertEqual(self.ws["AS9"].value.date() if hasattr(self.ws["AS9"].value, "date") else self.ws["AS9"].value, date(2020, 8, 20))
        for row in (7, 8, 9):
            self.assertIsNone(self.ws.cell(row, 31).value)  # AE blank without a prior workbook
            self.assertEqual(self.ws.cell(row, 32).value, main.cell(row, 32).value)  # AF historical SBI dates
            self.assertEqual(self.ws.cell(row, 40).value, main.cell(row, 40).value)  # AN sources

    def test_transaction_wise_year_expansion(self):
        def as_date(value):
            return value.date() if isinstance(value, datetime) else value

        def expected_fy(value):
            start = value.year if value.month >= 4 else value.year - 1
            return f"{start}-{(start + 1) % 100:02d}"

        self.assertEqual(len(self.result["detail_lots"]), 21)
        for row in range(17, 38):
            acq = as_date(self.ws.cell(row, 10).value)
            self.assertIsNotNone(acq, row)
            # Column K (and AK) now show the previous year of that single transaction.
            self.assertEqual(self.ws.cell(row, 11).value, expected_fy(acq), row)
            self.assertEqual(self.ws.cell(row, 37).value, self.ws.cell(row, 11).value, row)
        self.assertEqual(self.ws.cell(17, 1).value, "AMD-01")
        self.assertEqual((self.ws.cell(17, 4).value, as_date(self.ws.cell(17, 10).value), self.ws.cell(17, 11).value), (150, date(2023, 8, 15), "2023-24"))
        self.assertEqual(self.ws.cell(19, 11).value, "2024-25")
        self.assertEqual(self.ws.cell(23, 11).value, "2025-26")
        # Detail order is generic (held lots first by ticker, then sold): AMD held rows 17-27,
        # QCOM held rows 28-35, the sold AMD lot row 36, excluded lot row 37.
        self.assertEqual(as_date(self.ws.cell(36, 33).value), date(2025, 8, 13))  # AMD-S sale date (AG)
        self.assert_number(self.ws.cell(36, 34).value, 7633.590002)               # sale proceeds (AH)
        self.assert_number(self.ws.cell(36, 23).value, 186.185122)                # sale price/share (W)
        self.assertEqual(self.ws.cell(28, 11).value, "2020-21")
        self.assertEqual(as_date(self.ws.cell(28, 33).value), date(2026, 5, 13))  # QCOM sale after cutoff
        self.assertIn("still held", self.ws.cell(28, 38).value)
        self.assertEqual((self.ws.cell(34, 11).value, self.ws.cell(35, 11).value), ("2022-23", "2022-23"))
        # Excluded post-cutoff acquisition is shown for completeness but has no Form 1 amounts.
        self.assertEqual((self.ws.cell(37, 1).value, self.ws.cell(37, 4).value, self.ws.cell(37, 11).value), ("AMD-21", 16, "2026-27"))
        for col in (9, 13, 15, 16):
            self.assertIsNone(self.ws.cell(37, col).value)
        self.assertIn("excluded", self.ws.cell(37, 38).value)
        # In-scope transaction rows tie back to the Form 1 summary totals.
        self.assert_number(sum(self.ws.cell(r, 4).value or 0 for r in range(17, 37)), self.ws["D12"].value)
        self.assert_number(sum(self.ws.cell(r, 16).value or 0 for r in range(17, 37)), self.ws["P12"].value)

    def test_rule3_verify_columns_and_formulas(self):
        # Verify helpers AO:AS exist in both the summary header (row 6) and detail header (row 16).
        for header_row in (6, 16):
            self.assertEqual([str(self.fws.cell(header_row, col).value).startswith("VERIFY •") for col in (41, 42, 43, 44, 45)], [True, True, True, True, True])
        # Transaction row workings: AP = D*AO, AQ = D*W, I = AP*AR (purchase-date RBI), M = AQ*Y (valuation RBI), O = MAX(I,M).
        self.assertEqual(self.fws["AP17"].value, '=IF(COUNT(D17,AO17)=2,D17*AO17,"")')
        self.assertEqual(self.fws["AQ17"].value, '=IF(COUNT(D17,W17)=2,D17*W17,"")')
        self.assertEqual(self.fws["I17"].value, '=IF(COUNT(AP17,AR17)=2,AP17*AR17,"")')
        self.assertEqual(self.fws["M17"].value, '=IF(COUNT(AQ17,Y17)=2,AQ17*Y17,"")')
        self.assertEqual(self.fws["O17"].value, '=IF(COUNT(I17,M17)=2,MAX(I17,M17),"")')
        self.assert_number(self.ws["AO17"].value, 111.35)
        self.assert_number(self.ws["AP17"].value, 16702.5)
        self.assert_number(self.ws["AQ17"].value, 30030.75)
        self.assert_number(self.ws["AR17"].value, 82.9521)  # RBI rate on/before purchase date 2023-08-15
        self.assertEqual(self.ws["AS17"].value.date() if hasattr(self.ws["AS17"].value, "date") else self.ws["AS17"].value, date(2023, 8, 14))
        self.assert_number(self.ws["I17"].value, self.ws["AP17"].value * self.ws["AR17"].value, places=2)
        self.assert_number(self.ws["M17"].value, self.ws["AQ17"].value * self.ws["Y17"].value, places=2)
        self.assert_number(self.ws["O17"].value, max(self.ws["I17"].value, self.ws["M17"].value), places=2)
        # Sold lot (now detail row 36): W is the actual sale price/share, so AQ = sale proceeds USD and M converts it at RBI Y.
        self.assertEqual(self.fws["M36"].value, '=IF(COUNT(AQ36,Y36)=2,AQ36*Y36,"")')
        self.assert_number(self.ws["AQ36"].value, 7633.590002)
        self.assert_number(self.ws["M36"].value, 669432.2553793911)  # proceeds x sale-date RBI (Y)
        self.assert_number(self.ws["Y36"].value, 87.6956)
        self.assert_number(self.ws["AR36"].value, 83.2808)  # purchase-date RBI for the 2023-11-09 lot
        # Summary M is AQ*Y on the summary row; summary I and O sum the transaction rows below.
        self.assertEqual(self.fws["M7"].value, '=IF(COUNT(AQ7,Y7)=2,AQ7*Y7,"")')
        self.assertIn("SUM(I17,I18", self.fws["I7"].value)
        self.assertIn("SUM(O17,O18", self.fws["O7"].value)
        self.assert_number(self.ws["AP7"].value, 100414.38)
        self.assert_number(self.ws["AQ7"].value, 133937.145)
        self.assert_number(self.ws["AO7"].value, 150.0962331838565)
        for row in range(17, 37):
            self.assert_number(self.ws.cell(row, 13).value, self.ws.cell(row, 43).value * self.ws.cell(row, 25).value, places=2)
            self.assert_number(self.ws.cell(row, 9).value, self.ws.cell(row, 42).value * self.ws.cell(row, 44).value, places=2)
            self.assert_number(self.ws.cell(row, 15).value, max(self.ws.cell(row, 9).value, self.ws.cell(row, 13).value), places=2)
        # Excluded lot has reference helpers only; I/M/O stay blank and are not formulas.
        for col in (9, 13, 15):
            self.assertIsNone(self.ws.cell(37, col).value)
            self.assertNotEqual(self.fws.cell(37, col).data_type, "f")

    def test_copied_inputs_simple_code_and_delivered_workbook(self):
        # Only the 7 files needed for the calculations are bundled (statement PDFs and the prior workbook excluded).
        required = {
            "broker/Amd_G&L_Expanded.xlsx",
            "broker/Qualcomm_G&L_Expanded.xlsx",
            "broker/ByStatus_expanded_amd_holding.xlsx",
            "broker/ByStatus_expanded_qualcomm_holding.xlsx",
            "market/US_Stock_History.xlsx",
            "market/RBI_USD.xlsx",
            "market/SBI_TT_BUY_USD.xlsx",
        }
        copied = {path.relative_to(BASE / "inputs").as_posix(): path for path in (BASE / "inputs").rglob("*") if path.is_file()}
        self.assertEqual(set(copied), required)
        for relative, path in copied.items():
            source_path = ROOT / "FADS-2026" / "source" / relative
            self.assertEqual(hashlib.sha256(path.read_bytes()).digest(), hashlib.sha256(source_path.read_bytes()).digest(), relative)
        self.assertEqual({path.name for path in CODE.iterdir() if path.is_file()}, {"build_report.py", "requirements.txt"})
        self.assertEqual({path.name for path in (BASE / "output").iterdir() if path.is_file()}, {"FADS_2026_Single_Sheet_Report.xlsx"})
        delivered = openpyxl.load_workbook(self.delivered, data_only=True)
        try:
            self.assertEqual(delivered.sheetnames, [SHEET])
            self.assertEqual(delivered[SHEET].dimensions, "A1:AS37")
            self.assert_number(delivered[SHEET]["P12"].value, 15293092.072894562)
        finally:
            delivered.close()

    def test_individual_market_override(self):
        # Market overrides may be individual files in different folders.
        explicit = Path(self.temp.name) / "custom-stock.xlsx"
        explicit.write_bytes(b"placeholder")
        self.assertEqual(market_path(BASE / "inputs", None, "US_Stock_History.xlsx", explicit), explicit.resolve())

    def test_gui_defaults_payload_and_generation(self):
        # run_app.py is the entry point (like the previous GUI launcher).
        run_spec = importlib.util.spec_from_file_location("fads_single_run_app", BASE / "run_app.py")
        run_module = importlib.util.module_from_spec(run_spec)
        run_spec.loader.exec_module(run_module)
        self.assertTrue(callable(run_module.main))
        with redirect_stdout(io.StringIO()), self.assertRaises(SystemExit) as caught:
            run_module.main(["--help"])
        self.assertEqual(caught.exception.code, 0)

        class Var:
            def __init__(self, value=None, **kwargs):
                self.value = value
            def get(self):
                return self.value
            def set(self, value):
                self.value = value

        class Widget:
            def __init__(self, *args, **kwargs):
                self.options = dict(kwargs); self.children = []; self.items = {}; self.tabs = {}; self.parent = None
                if args and isinstance(args[0], Widget):
                    self.parent = args[0]; self.parent.children.append(self)
            def configure(self, **kwargs):
                self.options.update(kwargs)
            def config(self, **kwargs):
                self.configure(**kwargs)
            def __getitem__(self, key):
                return self.options.get(key)
            def __setitem__(self, key, value):
                self.options[key] = value
            def pack(self, **kwargs):
                return self
            def grid(self, **kwargs):
                return self
            def bind(self, *args):
                return self
            def focus_set(self):
                return self
            def columnconfigure(self, *args, **kwargs):
                pass
            def rowconfigure(self, *args, **kwargs):
                pass
            def winfo_children(self):
                return list(self.children)
            def destroy(self):
                for child in list(self.children):
                    child.destroy()
                self.children.clear()
                if self.parent and self in self.parent.children:
                    self.parent.children.remove(self)
            def after(self, *args):
                return 1
            def title(self, value):
                self.window_title = value
            def geometry(self, value):
                self.window_geometry = value
            def minsize(self, *args):
                pass
            def mainloop(self):
                pass
            def create_window(self, *args, **kwargs):
                return 1
            def itemconfigure(self, *args, **kwargs):
                pass
            def bbox(self, *args):
                return (0, 0, 0, 0)
            def yview(self, *args):
                pass
            def add(self, tab, **kwargs):
                self.tabs[tab] = kwargs
            def tab(self, tab, **kwargs):
                if kwargs:
                    self.tabs.setdefault(tab, {}).update(kwargs)
                return self.tabs.get(tab, {})
            def select(self, tab):
                self.selected_tab = tab
            def heading(self, *args, **kwargs):
                pass
            def column(self, *args, **kwargs):
                pass
            def get_children(self):
                return list(self.items)
            def exists(self, iid):
                return iid in self.items
            def insert(self, parent, index, iid=None, values=None, **kwargs):
                self.items[iid] = values
            def delete(self, iid):
                self.items.pop(iid, None)
            def selection(self):
                return []
            def get(self):
                var = self.options.get("textvariable")
                return var.get() if var else ""
            def set(self, value):
                var = self.options.get("textvariable")
                if var:
                    var.set(value)

        class Style:
            def __init__(self, *args):
                pass
            def theme_use(self, *args):
                pass
            def configure(self, *args, **kwargs):
                pass
            def map(self, *args, **kwargs):
                pass

        tk = types.ModuleType("tkinter")
        tk.Tk = Widget
        tk.Canvas = Widget
        tk.StringVar = Var
        ttk = types.ModuleType("tkinter.ttk")
        for name in ("Frame", "Label", "Button", "Entry", "Separator", "Notebook", "Treeview", "Scrollbar", "Combobox"):
            setattr(ttk, name, Widget)
        ttk.Style = Style
        tk.ttk = ttk
        filedialog = types.ModuleType("tkinter.filedialog")
        messagebox = types.ModuleType("tkinter.messagebox")
        spec = importlib.util.spec_from_file_location("fads_single_gui_test", BASE / "gui.py")
        module = importlib.util.module_from_spec(spec)
        with patch.dict(sys.modules, {"tkinter": tk, "tkinter.ttk": ttk, "tkinter.filedialog": filedialog, "tkinter.messagebox": messagebox}):
            spec.loader.exec_module(module)
            app = module.SingleSheetApp()
        self.assertIn("Single-Sheet", app.window_title)
        self.assertEqual(app.holder.get(), "")  # no prefilled holder name in this variant
        self.assertFalse(hasattr(app, "source"))  # no source-folder field; file tabs are the inputs
        self.assertEqual(Path(app.output.get()), BASE / "output" / "FADS_2026_Single_Sheet_Report.xlsx")
        self.assertEqual(app.open_button["state"], "disabled")
        self.assertEqual(len(app.trees["gl"].get_children()), 2)
        self.assertEqual(len(app.trees["holdings"].get_children()), 2)
        self.assertEqual(len(app.trees["pdf"].get_children()), 0)
        self.assertEqual([row[0] for row in app.map_rows], ["AMD", "QCOM"])
        self.assertEqual(app._mapping(), {"AMD": "", "QCOM": ""})  # no prefilled mapping; blank = sheet named after ticker
        self.assertEqual(Path(app.market["stock"].get()).name, "US_Stock_History.xlsx")
        self.assertEqual(Path(app.market["rbi"].get()).name, "RBI_USD.xlsx")
        app.holder.set("DEEPAK KUMAR SINGH")  # user must enter the holder name; none is prefilled
        payload = app._payload()
        self.assertTrue({"holder", "output", "broker_files", "prior_files", "market"} <= set(payload))
        self.assertEqual(len(payload["broker_files"]), 4)
        self.assertEqual(payload["prior_files"], [])
        # The GUI backend generates the same one-sheet workbook.
        output = Path(self.temp.name) / "gui.xlsx"
        result = module.generate_report({**payload, "output": str(output)})
        self.assertAlmostEqual(sum(g["asset"] for g in result["groups"]), 15293092.072894562)
        # File-tab selection drives generation: AMD-only files yield only AMD groups.
        amd_files = [p for p in payload["broker_files"] if "amd" in Path(p).name.lower()]
        amd_result = module.generate_report({**payload, "broker_files": amd_files, "output": str(Path(self.temp.name) / "gui-amd.xlsx")})
        self.assertEqual([g["id"] for g in amd_result["groups"]], ["AMD-H", "AMD-S"])
        with self.assertRaisesRegex(ReportError, "No broker"):
            module.generate_report({**payload, "broker_files": [], "output": str(Path(self.temp.name) / "gui-none.xlsx")})
        wb = openpyxl.load_workbook(output, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, [SHEET])
            self.assertEqual(wb[SHEET].dimensions, "A1:AS37")
        finally:
            wb.close()

    def test_any_ticker_priced_from_provided_stock_workbook(self):
        def broker_file(name, ticker):
            path = Path(self.temp.name) / name
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sellable"
            ws.append(["Record Type", "Symbol", "Date Acquired", "Sellable Qty.", "Purchase Date FMV", "Est. Cost Basis (per share):", "Grant Number"])
            ws.append(["Grant", ticker, date(2025, 1, 15), 75.924, 300, 999, "G1"])  # fractional shares; FMV (300) must win over Est. (999)
            wb.save(path)
            wb.close()
            return path

        market = {"stock": str(BASE / "inputs" / "market" / "US_Stock_History.xlsx"),
                  "rbi": str(BASE / "inputs" / "market" / "RBI_USD.xlsx"),
                  "sbi": str(BASE / "inputs" / "market" / "SBI_TT_BUY_USD.xlsx")}
        result = build_report(holder="NEHA", broker_files=[broker_file("ByStatus_expanded.xlsx", "ADBE")],
                              prior_files=[], market_files=market, output=Path(self.temp.name) / "adbe.xlsx")
        self.assertEqual([g["id"] for g in result["groups"]], ["ADBE-H"])
        group = result["groups"][0]
        self.assertEqual(group["issuer"], "ADBE")  # fallback issuer = ticker for non-AMD/QCOM
        self.assertAlmostEqual(group["qty"], 75.924)  # fractional quantity survives rendering/KPI text
        self.assertAlmostEqual(group["cost"], 75.924 * 300 * 86.5008)  # Purchase Date FMV only, converted at purchase-date (2025-01-15) RBI rate
        self.assertIsNotNone(group["asset"])
        self.assertAlmostEqual(group["asset"], max(group["cost"], group["vii"]))
        # A ticker with no sheet in the provided stock workbook fails with guidance, not a silent skip.
        with self.assertRaisesRegex(ReportError, "has no worksheet for XYZ"):
            build_report(holder="NEHA", broker_files=[broker_file("xyz.xlsx", "XYZ")],
                         prior_files=[], market_files=market, output=Path(self.temp.name) / "xyz.xlsx")

    def test_collapsed_and_renamed_gl_sheets_counted_with_warnings(self):
        # Regression: a second G&L file (e.g. G&L_Collapsed) was silently ignored
        # because only sheets named G&L_Expanded/Sellable were read.
        def gl_file(name, sheet, qty):
            path = Path(self.temp.name) / name
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = sheet
            ws.append(["Record Type", "Symbol", "Quantity", "Date Acquired", "Adjusted Cost Basis Per Share", "Date Sold", "Total Proceeds", "Grant Number"])
            ws.append(["Sell", "AMD", qty, date(2025, 1, 15), 100, date(2025, 6, 1), qty * 200, "G1"])
            wb.save(path)
            wb.close()
            return path

        junk = Path(self.temp.name) / "notes.xlsx"
        wb = openpyxl.Workbook(); wb.active.append(["Hello"]); wb.save(junk); wb.close()
        market = {"stock": str(BASE / "inputs" / "market" / "US_Stock_History.xlsx"),
                  "rbi": str(BASE / "inputs" / "market" / "RBI_USD.xlsx"),
                  "sbi": str(BASE / "inputs" / "market" / "SBI_TT_BUY_USD.xlsx")}
        result = build_report(holder="TEST", broker_files=[gl_file("expanded.xlsx", "G&L_Expanded", 10),
                                                           gl_file("collapsed.xlsx", "G&L_Collapsed", 5),
                                                           gl_file("renamed.xlsx", "Sheet1", 2),
                                                           gl_file("expanded-copy.xlsx", "G&L_Expanded", 10),
                                                           junk],
                              prior_files=[], market_files=market, output=Path(self.temp.name) / "gl.xlsx")
        self.assertEqual(sorted((lot["file"], lot["qty"]) for lot in result["lots"]),
                         [("collapsed.xlsx", 5), ("expanded-copy.xlsx", 10), ("expanded.xlsx", 10), ("renamed.xlsx", 2)])
        self.assertTrue(any("notes.xlsx" in w and "no usable lots" in w for w in result["warnings"]))
        self.assertTrue(any("counted twice" in w for w in result["warnings"]))

    def test_existing_layout_and_original_protection(self):
        original_hash = hashlib.sha256(self.original_path.read_bytes()).digest()
        existing = Path(self.temp.name) / "existing.xlsx"
        result = build_report(input_dir=ROOT / "FADS-2026" / "source", holder="DEEPAK KUMAR SINGH", output=existing)
        wb = openpyxl.load_workbook(existing, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, [SHEET])
            self.assertEqual(wb[SHEET].dimensions, "A1:AS37")
            self.assert_number(wb[SHEET]["P12"].value, 15293092.072894562)
            self.assertEqual(len(result["lots"]), 21)
            self.assertEqual(len(result["detail_lots"]), 21)
            self.assertEqual(len(result["groups"]), 3)
        finally:
            wb.close()
        with self.assertRaisesRegex(ReportError, "must not overwrite"):
            build_report(holder="DEEPAK KUMAR SINGH", output=BASE / "inputs" / "broker" / "report.xlsx")
        self.assertEqual(hashlib.sha256(self.original_path.read_bytes()).digest(), original_hash)


if __name__ == "__main__":
    unittest.main()
