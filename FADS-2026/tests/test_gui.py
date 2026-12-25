import csv
import importlib.util
import json
import sys
import tempfile
import threading
import types
import unittest
from datetime import date
from http.client import HTTPConnection
from pathlib import Path
from unittest.mock import patch
from urllib.parse import urlencode

import openpyxl

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
import gui_service as service
import client_inputs as inputs
import web_gui


class GuiServiceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def lots(self, name, symbol):
        path = self.root / name
        with path.open("w", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(["ticker", "acquisition_date", "quantity", "cost_basis_usd"])
            writer.writerow([symbol, "2024-01-15", 1, 10])
        return path

    def test_initial_state_discovers_existing_layout_and_preserves_original(self):
        state = service.initial_state()
        self.assertTrue(state["original"])
        self.assertEqual(state["holder"], service.ORIGINAL_HOLDER)
        self.assertNotEqual(Path(state["output"]), service.ORIGINAL_REPORT)
        self.assertEqual({key: len(value) for key, value in state["files"].items()}, {"gl": 2, "holdings": 2, "pdf": 8, "prior": 1, "other": 0})
        self.assertEqual(state["tickers"], ["AMD", "QCOM"])
        self.assertEqual(state["ticker_sheets"], {"AMD": "AMD", "QCOM": "QCOM"})
        self.assertEqual(len(state["stock_sheets"]), 15)
        self.assertEqual({Path(path).name for path in state["market"].values()}, set(inputs.MARKET_FILES.values()))

    def test_single_sheet_initial_state_and_generation(self):
        state = service.initial_state("single")
        self.assertEqual(state["report_type"], "single")
        self.assertTrue(state["single"])
        self.assertFalse(state["original"])
        self.assertEqual(state["holder"], service.ORIGINAL_HOLDER)
        self.assertEqual(Path(state["output"]).name, "FADS_2026_Single_Sheet_Report.xlsx")
        output = self.root / "gui-single.xlsx"
        result = service.generate({"report_type": "single", "holder": service.ORIGINAL_HOLDER,
                                   "source_dir": str(service.SOURCE), "output": str(output),
                                   "market": service.scan_source(service.SOURCE)["market"]})
        self.assertTrue(result["single"])
        self.assertEqual(result["report_type"], "single")
        self.assertEqual(result["lots"], 21)
        self.assertEqual(result["in_scope"], 20)
        self.assertEqual([group["id"] for group in result["groups"]], ["AMD-H", "AMD-S", "QCOM-H"])
        self.assertAlmostEqual(result["working_total"], 15645271.999874122)
        self.assertTrue(any("GUI file selections are ignored" in warning for warning in result["warnings"]))
        values = openpyxl.load_workbook(output, data_only=True)
        formulas = openpyxl.load_workbook(output, data_only=False)
        try:
            self.assertEqual(values.sheetnames, ["Form 1 Stocks"])
            ws = values["Form 1 Stocks"]
            self.assertEqual(ws.dimensions, "A1:AQ37")
            self.assertAlmostEqual(ws["P12"].value, 15645271.999874122)
            self.assertEqual(ws["AO5"].value, "VERIFY • RULE 3 WORKINGS")
            self.assertEqual(formulas["Form 1 Stocks"]["M7"].value, '=IF(COUNT(AQ7,Y7)=2,AQ7*Y7,"")')
            self.assertIn("SUM(O17,O18", formulas["Form 1 Stocks"]["O7"].value)
        finally:
            values.close(); formulas.close()
        with self.assertRaisesRegex(inputs.InputError, "must not overwrite the original report"):
            service.generate({"report_type": "single", "output": str(service.ORIGINAL_REPORT)})

    def test_explicit_files_override_automatic_discovery_including_empty_optional(self):
        aapl = self.lots("aapl.csv", "AAPL")
        msft = self.lots("msft.csv", "MSFT")
        previous = self.root / "previous"
        previous.mkdir()
        (previous / "comparison.csv").write_text("Stock Name,Purchase Date,Shares,Share Price $,INR rate,Total\nAAPL,2024-01-15,1,10,83,830\n", encoding="utf-8")
        statements = self.root / "statements"
        statements.mkdir()
        (statements / "positions.csv").write_text("ticker,date,quantity,price_usd\nAAPL,2026-03-31,1,100\n", encoding="utf-8")
        client = inputs.client_from_args(input_dir=self.root, holder="GUI Client", output=self.root / "out.xlsx")
        client.selected_broker = [aapl]
        client.selected_previous = []
        client.selected_statements = []
        inputs.discover(client)
        self.assertEqual(client.broker, [aapl])
        self.assertNotIn(msft, client.sources)
        self.assertEqual(client.previous, [])
        self.assertEqual(client.statements, [])
        self.assertTrue(any("No prior workbook" in warning for warning in client.warnings))
        self.assertTrue(any("No statements" in warning for warning in client.warnings))
        output = self.root / "gui-client.xlsx"
        result = service.generate({"original": False, "holder": "GUI Client", "source_dir": str(self.root), "output": str(output),
                                   "files": {"gl": [], "holdings": [], "other": [service.file_item(aapl)], "pdf": [], "prior": []}})
        self.assertEqual([group["ticker"] for group in result["groups"]], ["AAPL"])
        self.assertEqual(result["lots"], 1)
        values = openpyxl.load_workbook(output, data_only=True)
        try:
            self.assertEqual(values["Form 1 Stocks"]["H7"].value, "GUI Client")
            self.assertIsNone(values["Form 1 Stocks"]["AE7"].value)
            self.assertEqual(values["Reconciliation"]["G7"].value, "NOT PROVIDED")
        finally:
            values.close()

    def test_custom_stock_sheet_mapping_and_validation(self):
        lots = self.lots("lots.csv", "XYZ")
        market = self.root / "custom-stock.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "History One"
        ws.append(["Date", "High", "Low", "Close/Last"])
        ws.append([date(2026, 3, 30), 20, 18, 19])
        wb.save(market)
        wb.close()
        details = service.refresh_files({"other": [service.file_item(lots)]}, market)
        self.assertEqual(details["tickers"], ["XYZ"])
        self.assertEqual(details["stock_sheets"], [{"name": "History One", "flat": False}])
        self.assertEqual(details["ticker_sheets"], {"XYZ": ""})
        client = inputs.client_from_args(input_dir=self.root, holder="GUI Client", output=self.root / "out.xlsx")
        client.selected_broker = [lots]
        client.selected_market = {"stock": market}
        client.stock_sheets = {"XYZ": "History One"}
        inputs.discover(client)
        rows = inputs.market_stock(client, {"XYZ"})
        self.assertEqual([(row["ticker"], row["date"], row["high"], row["low"]) for row in rows], [("XYZ", date(2026, 3, 30), 20, 18)])
        client.stock_sheets = {"XYZ": "Missing"}
        with self.assertRaisesRegex(inputs.InputError, "mapped to XYZ does not exist"):
            inputs.market_stock(client, {"XYZ"})
        invalid = openpyxl.load_workbook(market)
        invalid.create_sheet("Invalid").append(["Date", "Close/Last"])
        invalid.save(market)
        invalid.close()
        client.stock_sheets = {"XYZ": "Invalid"}
        with self.assertRaisesRegex(inputs.InputError, "needs Date, High and Low"):
            inputs.market_stock(client, {"XYZ"})

    def test_original_generation_matches_committed_workbook_and_rejects_overwrite(self):
        output = self.root / "original-copy.xlsx"
        result = service.generate({"original": True, "output": str(output)})
        self.assertEqual(result["holder"], service.ORIGINAL_HOLDER)
        self.assertEqual(result["lots"], 21)
        self.assertEqual(result["in_scope"], 20)
        self.assertEqual([group["id"] for group in result["groups"]], ["AMD-H", "AMD-S", "QCOM-H"])
        self.assertAlmostEqual(result["working_total"], 15645271.999874122)
        actual = openpyxl.load_workbook(output, data_only=True)
        expected = openpyxl.load_workbook(service.ORIGINAL_REPORT, data_only=True)
        try:
            self.assertEqual(actual.sheetnames, expected.sheetnames)
            for name in expected.sheetnames:
                self.assertEqual((actual[name].max_row, actual[name].max_column), (expected[name].max_row, expected[name].max_column))
                for row in expected[name]:
                    for cell in row:
                        self.assertEqual(actual[name][cell.coordinate].value, cell.value, f"{name}!{cell.coordinate}")
        finally:
            actual.close(); expected.close()
        with self.assertRaisesRegex(inputs.InputError, "must not overwrite the original report"):
            service.generate({"original": True, "output": str(service.ORIGINAL_REPORT)})


class DesktopGuiTests(unittest.TestCase):
    def test_tk_controls_and_mode_wiring_without_a_display(self):
        class Var:
            def __init__(self, value=None, **kwargs):
                self.value = value
                self.callbacks = []
            def get(self): return self.value
            def set(self, value):
                self.value = value
                for callback in self.callbacks: callback()
            def trace_add(self, _, callback): self.callbacks.append(callback)
        class Widget:
            def __init__(self, *args, **kwargs):
                self.options = dict(kwargs); self.children = []; self.items = {}; self.tabs = {}; self.selected = []; self.parent = None
                if args and isinstance(args[0], Widget):
                    self.parent = args[0]; self.parent.children.append(self)
            def configure(self, **kwargs): self.options.update(kwargs)
            def config(self, **kwargs): self.configure(**kwargs)
            def __getitem__(self, key): return self.options.get(key)
            def __setitem__(self, key, value): self.options[key] = value
            def pack(self, **kwargs): return self
            def grid(self, **kwargs): return self
            def bind(self, *args): return self
            def focus_set(self): return self
            def columnconfigure(self, *args, **kwargs): pass
            def rowconfigure(self, *args, **kwargs): pass
            def winfo_children(self): return list(self.children)
            def destroy(self):
                for child in list(self.children): child.destroy()
                self.children.clear()
                if self.parent and self in self.parent.children: self.parent.children.remove(self)
            def after(self, *args): return 1
            def title(self, value): self.window_title = value
            def geometry(self, value): self.window_geometry = value
            def minsize(self, *args): pass
            def mainloop(self): pass
            def create_window(self, *args, **kwargs): return 1
            def itemconfigure(self, *args, **kwargs): pass
            def bbox(self, *args): return (0, 0, 0, 0)
            def yview(self, *args): pass
            def get_children(self): return list(self.items)
            def exists(self, iid): return iid in self.items
            def insert(self, parent, index, iid=None, values=None, **kwargs): self.items[iid] = values
            def delete(self, iid): self.items.pop(iid, None)
            def heading(self, *args, **kwargs): pass
            def column(self, *args, **kwargs): pass
            def selection(self): return self.selected
            def add(self, tab, **kwargs): self.tabs[tab] = kwargs
            def tab(self, tab, **kwargs):
                if kwargs: self.tabs.setdefault(tab, {}).update(kwargs)
                return self.tabs.get(tab, {})
            def select(self, tab): self.selected_tab = tab
            def get(self): return self.options.get("textvariable").get() if self.options.get("textvariable") else ""
            def set(self, value): self.options["textvariable"].set(value)
        class Style:
            def __init__(self, *args): pass
            def theme_use(self, *args): pass
            def configure(self, *args, **kwargs): pass
            def map(self, *args, **kwargs): pass
        tk = types.ModuleType("tkinter")
        tk.Tk = Widget; tk.Canvas = Widget; tk.StringVar = Var; tk.BooleanVar = Var
        ttk = types.ModuleType("tkinter.ttk")
        for name in ("Frame", "Label", "Button", "Entry", "Radiobutton", "Notebook", "Treeview", "Scrollbar", "Separator", "Combobox"):
            setattr(ttk, name, Widget)
        ttk.Style = Style
        tk.ttk = ttk
        filedialog = types.ModuleType("tkinter.filedialog"); messagebox = types.ModuleType("tkinter.messagebox")
        tk.filedialog = filedialog; tk.messagebox = messagebox
        spec = importlib.util.spec_from_file_location("fads_gui_test", BASE / "gui.py")
        module = importlib.util.module_from_spec(spec)
        with patch.dict(sys.modules, {"tkinter": tk, "tkinter.ttk": ttk, "tkinter.filedialog": filedialog, "tkinter.messagebox": messagebox}):
            spec.loader.exec_module(module)
            app = module.FADSApp()
        self.assertIn("FADS 2026", app.window_title)
        self.assertEqual(app.window_geometry, "1080x800")
        self.assertEqual(len(app.trees["gl"].get_children()), 2)
        self.assertEqual(len(app.trees["holdings"].get_children()), 2)
        self.assertEqual(len(app.trees["pdf"].get_children()), 8)
        self.assertEqual([row[0] for row in app.map_rows], ["AMD", "QCOM"])
        self.assertEqual(app.holder_entry["state"], "readonly")
        self.assertEqual(app.generate_button["text"], "Generate new Excel working file")
        app.report_type.set("client")
        app._set_mode()
        self.assertEqual(app.holder.get(), "")
        self.assertEqual(app.holder_entry["state"], "normal")
        self.assertEqual(app.file_buttons["gl"][0]["state"], "normal")
        app.holder.set("GUI Client")
        self.assertEqual(Path(app.output.get()).name, "FADS_2026_Form_1_Stock_Report_gui-client.xlsx")
        self.assertEqual(app._mapping(), {"AMD": "AMD", "QCOM": "QCOM"})
        self.assertEqual(len(app._payload()["files"]["pdf"]), 8)
        app.report_type.set("single")
        app._set_mode()
        self.assertEqual(app.holder.get(), service.ORIGINAL_HOLDER)
        self.assertEqual(app.holder_entry["state"], "normal")
        self.assertEqual(app.source_button["state"], "normal")
        self.assertEqual(app.file_buttons["gl"][0]["state"], "disabled")
        self.assertEqual(Path(app.output.get()).name, "FADS_2026_Single_Sheet_Report.xlsx")
        payload = app._payload()
        self.assertEqual(payload["report_type"], "single")
        self.assertTrue(payload["single"])
        self.assertFalse(payload["original"])
        app.report_type.set("original")
        app._set_mode()
        self.assertEqual(app.holder.get(), service.ORIGINAL_HOLDER)
        self.assertEqual(app.holder_entry["state"], "readonly")
        self.assertEqual(app.source_button["state"], "disabled")
        self.assertEqual(Path(app.output.get()).name, "FADS_2026_Form_1_Stock_Report_original.xlsx")


class BrowserGuiTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = web_gui.Server(("127.0.0.1", 0))
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join(timeout=5)

    def request(self, method, path, body=None, headers=None):
        connection = HTTPConnection("127.0.0.1", self.server.server_port, timeout=15)
        connection.request(method, path, body=body, headers=headers or {})
        response = connection.getresponse()
        data = response.read()
        status = response.status
        connection.close()
        return status, data

    def test_static_state_refresh_and_original_protection(self):
        status, html = self.request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn(b"Generate new Excel working file", html)
        self.assertIn(b"Single-sheet simplified", html)
        self.assertEqual(self.request("GET", "/styles.css")[0], 200)
        self.assertEqual(self.request("GET", "/app.js")[0], 200)
        status, data = self.request("GET", "/api/state")
        state = json.loads(data)
        self.assertEqual(status, 200)
        self.assertEqual(state["tickers"], ["AMD", "QCOM"])
        status, data = self.request("POST", "/api/refresh", json.dumps({"files": state["files"], "market": state["market"], "ticker_sheets": state["ticker_sheets"]}), {"Content-Type": "application/json"})
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(data)["ticker_sheets"], {"AMD": "AMD", "QCOM": "QCOM"})
        status, data = self.request("GET", "/api/exists?" + urlencode({"path": service.ORIGINAL_REPORT.name}))
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(data), {"exists": True, "original": True})

    def test_single_initial_mode_and_generation(self):
        server = web_gui.Server(("127.0.0.1", 0), initial_mode="single")
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        output_path = BASE / "test-single-browser.xlsx"
        try:
            connection = HTTPConnection("127.0.0.1", server.server_port, timeout=30)
            connection.request("GET", "/api/state")
            response = connection.getresponse()
            state = json.loads(response.read())
            connection.close()
            self.assertEqual(response.status, 200)
            self.assertEqual(state["report_type"], "single")
            self.assertTrue(state["single"])
            self.assertEqual(Path(state["output"]).name, "FADS_2026_Single_Sheet_Report.xlsx")
            payload = {"report_type": "single", "mode": "single", "single": True, "original": False,
                       "holder": state["holder"], "source_dir": state["source_dir"], "output": output_path.name,
                       "files": state["files"], "market": state["market"], "ticker_sheets": state["ticker_sheets"]}
            # Use this dedicated single-mode server for the POST as well.
            connection = HTTPConnection("127.0.0.1", server.server_port, timeout=30)
            connection.request("POST", "/api/generate", json.dumps(payload), {"Content-Type": "application/json"})
            response = connection.getresponse()
            data = response.read()
            status = response.status
            connection.close()
            self.assertEqual(status, 200, data.decode("utf-8", "replace"))
            result = json.loads(data)
            self.assertEqual(result["report_type"], "single")
            self.assertTrue(result["single"])
            self.assertAlmostEqual(result["working_total"], 15645271.999874122)
            self.assertTrue(result["download"].startswith("/api/download?path="))
            values = openpyxl.load_workbook(output_path, data_only=True)
            try:
                self.assertEqual(values.sheetnames, ["Form 1 Stocks"])
                self.assertEqual(values["Form 1 Stocks"].dimensions, "A1:AQ37")
                self.assertAlmostEqual(values["Form 1 Stocks"]["P12"].value, 15645271.999874122)
            finally:
                values.close()
        finally:
            server.shutdown(); server.server_close(); thread.join(timeout=5)
            if output_path.is_file():
                output_path.unlink()

    def test_upload_is_reusable_and_outside_paths_are_rejected(self):
        boundary = "fads-test-boundary"
        content = b"ticker,acquisition_date,quantity,cost_basis_usd\nAAPL,2024-01-15,1,10\n"
        body = (f"--{boundary}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"lots.csv\"\r\nContent-Type: text/csv\r\n\r\n".encode() + content + f"\r\n--{boundary}--\r\n".encode())
        headers = {"Content-Type": f"multipart/form-data; boundary={boundary}"}
        status, data = self.request("POST", "/api/upload?category=other", body, headers)
        self.assertEqual(status, 200)
        first = json.loads(data)["files"][0]
        self.assertEqual(first["name"], "lots.csv")
        self.assertTrue(Path(first["path"]).is_file())
        status, data = self.request("POST", "/api/upload?category=other", body, headers)
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(data)["files"][0]["path"], first["path"])
        status, data = self.request("GET", "/api/scan?" + urlencode({"path": "/etc"}))
        self.assertEqual(status, 400)
        self.assertIn(b"only read project paths", data)


if __name__ == "__main__":
    unittest.main()
