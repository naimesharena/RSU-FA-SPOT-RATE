import csv
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl

BASE = Path(__file__).resolve().parents[1]
ROOT = BASE.parent
sys.path.insert(0, str(BASE))
import client_inputs as inputs
import client_report as reports


class ClientTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.client = self.root / "client-a"
        (self.client / "broker").mkdir(parents=True)

    def tearDown(self):
        self.temp.cleanup()

    def lots(self, rows):
        path = self.client / "broker" / "lots.csv"
        headers = ["ticker", "issuer", "exchange", "country", "acquisition_date", "quantity", "cost_basis_usd", "sale_date", "sale_proceeds_usd", "plan", "grant"]
        with path.open("w", encoding="utf-8", newline="") as stream:
            writer = csv.DictWriter(stream, fieldnames=headers)
            writer.writeheader()
            writer.writerows(rows)
        return path

    def stock(self, rows, folder=None):
        folder = folder or self.client / "market"
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / "US_Stock_History.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Prices"
        ws.append(["Ticker", "Date", "High", "Low", "Close/Last", "Open", "Volume"])
        for row in rows:
            ws.append(row)
        wb.save(path)
        wb.close()
        return path

    def config(self, data):
        path = self.client / "client.json"
        path.write_text(json.dumps(data), encoding="utf-8")
        return path

    def run_client(self, **kwargs):
        return reports.run_client(input_dir=self.client, holder=kwargs.pop("holder", "Test Client"), **kwargs)

    def test_dynamic_csv_groups_optional_inputs_and_portable_cli(self):
        self.lots([
            {"ticker": "AAPL", "acquisition_date": "2024-01-15", "quantity": "2.5", "cost_basis_usd": "100", "grant": "A1"},
            {"ticker": "AAPL", "acquisition_date": "2023-01-15", "quantity": "1", "cost_basis_usd": "90", "sale_date": "2025-08-13", "sale_proceeds_usd": "150", "grant": "A2"},
            {"ticker": "AAPL", "acquisition_date": "2023-02-15", "quantity": "1", "cost_basis_usd": "80", "sale_date": "2025-09-02", "sale_proceeds_usd": "160", "grant": "A3"},
            {"ticker": "MSFT", "acquisition_date": "2024-04-15", "quantity": "3", "cost_basis_usd": "200", "grant": "M1"},
            {"ticker": "NVDA", "acquisition_date": "2026-05-08", "quantity": "4", "cost_basis_usd": "120", "grant": "N1"},
        ])
        output = self.root / "elsewhere" / "custom.xlsx"
        process = subprocess.run([sys.executable, str(BASE / "build_report.py"), "--input-dir", str(self.client), "--holder", "Test Client", "--output", str(output)], cwd=self.root, capture_output=True, text=True, check=False)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertIn("WARNING: No prior workbook", process.stdout)
        self.assertIn("WARNING: No statements", process.stdout)
        with zipfile.ZipFile(output) as zf:
            self.assertIsNone(zf.testzip())
        values = openpyxl.load_workbook(output, data_only=True)
        formulas = openpyxl.load_workbook(output, data_only=False)
        try:
            main = values["Form 1 Stocks"]
            self.assertEqual([main.cell(row, 1).value for row in range(7, 11)], ["AAPL-H", "AAPL-S-20250813", "AAPL-S-20250902", "MSFT-H"])
            self.assertEqual(main["A11"].value, "NEW-01")
            self.assertEqual(main["H7"].value, "Test Client")
            self.assertEqual(main["C7"].value, "Apple Inc.")
            self.assertEqual(main["D7"].value, 2.5)
            self.assertEqual(main["R7"].value, datetime(2026, 3, 31))
            self.assertEqual(main["X7"].value, datetime(2026, 3, 30))
            self.assertEqual(main["Y7"].value, 94.6543)
            self.assertIsNone(main["AE7"].value)
            self.assertIsNone(main["AE13"].value)
            self.assertAlmostEqual(main["P8"].value, 150 * 94.6543)
            self.assertAlmostEqual(main["P9"].value, 160 * 94.6543)
            self.assertAlmostEqual(main["P13"].value, sum(main.cell(row, 16).value for row in range(7, 11)))
            self.assertIn("P13", formulas["Form 1 Stocks"]["M3"].value)
            self.assertEqual(values["Reconciliation"]["G7"].value, "NOT PROVIDED")
            self.assertEqual(values["Reconciliation"]["G8"].value, "NOT PROVIDED")
            self.assertTrue(any(values["Source Index"].cell(row, 2).value == "source/market/US_Stock_History.xlsx" for row in range(7, values["Source Index"].max_row + 1)))
            self.assertEqual([values["Lists"].cell(row, 4).value for row in range(2, 5)], ["AAPL", "MSFT", "NVDA"])
            for ws in values:
                for row in ws.iter_rows():
                    for cell in row:
                        if isinstance(cell.value, str):
                            self.assertNotIn("DEEPAK", cell.value)
                            self.assertNotIn(cell.value, {"#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?"})
        finally:
            values.close(); formulas.close()

    def test_custom_ticker_fallback_bundled_ticker_and_metadata(self):
        self.lots([
            {"ticker": "XYZ", "acquisition_date": "2024-01-15", "quantity": "2", "cost_basis_usd": "10"},
            {"ticker": "AAPL", "acquisition_date": "2024-01-15", "quantity": "1", "cost_basis_usd": "100"},
        ])
        self.config({"holder": "Configured Client", "issuers": {"XYZ": {"name": "Example Holdings Ltd", "exchange": "NYSE", "country": "United States of America"}}})
        self.stock([["XYZ", datetime(2026, 3, 30), 20, 18, 19, 18.5, 100]])
        result = reports.run_client(input_dir=self.client)
        self.assertEqual(result["client"].holder, "Configured Client")
        self.assertEqual(result["client"].output, self.client / "output" / "FADS_2026_Form_1_Stock_Report_client-a.xlsx")
        self.assertEqual(set(row["ticker"] for row in result["stocks"]), {"AAPL", "XYZ"})
        self.assertTrue(any(row["ticker"] == "XYZ" and row["date"] == date(2026, 3, 30) for row in result["stocks"]))
        self.assertTrue(any(row["ticker"] == "AAPL" and row["date"] == date(2026, 3, 31) for row in result["stocks"]))
        values = openpyxl.load_workbook(result["client"].output, data_only=True)
        try:
            main = values["Form 1 Stocks"]
            self.assertEqual(main["A7"].value, "AAPL-H")
            self.assertEqual(main["A8"].value, "XYZ-H")
            self.assertEqual(main["C8"].value, "Example Holdings Ltd")
            self.assertEqual(main["F8"].value, "NYSE")
            self.assertEqual(main["N8"].value, datetime(2026, 3, 31))
            self.assertEqual(main["R8"].value, datetime(2026, 3, 30))
            self.assertIn("Preceding trading date", main["S8"].value)
            self.assertAlmostEqual(main["P8"].value, 2 * 19 * 94.6543)
            sources = [values["Source Index"].cell(row, 2).value for row in range(7, values["Source Index"].max_row + 1)]
            self.assertIn("source/market/US_Stock_History.xlsx", sources)
            self.assertTrue(any("market/US_Stock_History.xlsx" in value for value in sources if value))
        finally:
            values.close()

    def test_prior_and_statement_csv_are_optional_but_used_when_present(self):
        self.lots([{"ticker": "AAPL", "acquisition_date": "2024-01-15", "quantity": "2", "cost_basis_usd": "100"}])
        previous = self.client / "previous"
        previous.mkdir()
        with (previous / "comparison.csv").open("w", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(["Stock Name", "Purchase Date", "Shares", "Share Price $", "INR rate", "Total", "Sale Date"])
            writer.writerow(["AAPL", "2024-01-15", 2, 100, 83, 16600, ""])
        statements = self.client / "statements"
        statements.mkdir()
        with (statements / "positions.csv").open("w", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(["ticker", "date", "quantity", "price_usd"])
            writer.writerow(["AAPL", "2026-03-31", 2, 200])
        result = self.run_client()
        self.assertFalse(any("No prior workbook" in warning or "No statements" in warning for warning in result["warnings"]))
        values = openpyxl.load_workbook(result["client"].output, data_only=True)
        try:
            self.assertEqual(values["Form 1 Stocks"]["AE7"].value, 16600)
            self.assertEqual(values["Reconciliation"]["G7"].value, "MATCH")
            self.assertEqual(values["Statements"]["D7"].value, 2)
        finally:
            values.close()

    def test_missing_inputs_are_actionable_and_original_is_protected(self):
        with self.assertRaisesRegex(inputs.InputError, "Holder name is required"):
            reports.run_client(input_dir=self.client)
        with self.assertRaisesRegex(inputs.InputError, "No broker data found"):
            self.run_client()
        self.lots([{"ticker": "XYZ", "acquisition_date": "2024-01-15", "quantity": "1", "cost_basis_usd": "10"}])
        with self.assertRaisesRegex(inputs.InputError, "No stock history for XYZ.*market/US_Stock_History.xlsx"):
            self.run_client()
        self.assertFalse((self.client / "output").exists())
        self.lots([{"ticker": "AAPL", "acquisition_date": "2024-01-15", "quantity": "1", "cost_basis_usd": "10"}])
        original = BASE / "FADS_2026_Form_1_Stock_Report.xlsx"
        before = original.stat().st_size
        with self.assertRaisesRegex(inputs.InputError, "must not overwrite the original report"):
            self.run_client(output=original)
        self.assertEqual(original.stat().st_size, before)

    def test_etrade_workbook_discovery_uses_sheets_not_filenames(self):
        path = self.client / "broker" / "arbitrary.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sellable"
        ws.append(["Record Type", "Symbol", "Plan Type", "Date Acquired", "Sellable Qty.", "Est. Cost Basis (per share):", "Grant Number"])
        ws.append(["Grant", "AAPL", "Rest. Stock", "15-JAN-2024", 3, 100, "G1"])
        ws = wb.create_sheet("G&L_Expanded")
        ws.append(["Record Type", "Symbol", "Plan Type", "Quantity", "Date Acquired", "Date Sold", "Total Proceeds", "Adjusted Cost Basis Per Share", "Grant Number"])
        ws.append(["Summary", None, None, 1, None, None, None, None, None])
        ws.append(["Sell", "AAPL", "RS", 1, "01/15/2023", "08/13/2025", 150, 90, "G2"])
        wb.save(path); wb.close()
        result = self.run_client()
        self.assertEqual(list(result["groups"]), ["AAPL-H", "AAPL-S"])
        self.assertEqual(result["groups"]["AAPL-H"]["qty"], 3)
        self.assertEqual(result["groups"]["AAPL-S"]["qty"], 1)
        self.assertEqual(result["groups"]["AAPL-S"]["sale"], 150)

    def test_existing_source_layout_is_default_for_holder(self):
        expected = BASE / "FADS_2026_Form_1_Stock_Report_source-layout-client.xlsx"
        for options in ({"holder": "Source Layout Client"}, {"holder": "Source Layout Client", "use_source": True}, {"holder": "Source Layout Client", "input_dir": BASE / "source"}):
            with self.subTest(options=options):
                client = inputs.client_from_args(**options)
                self.assertEqual(client.input_dir, BASE / "source")
                self.assertEqual(client.output, expected)
        with patch.object(inputs, "CLIENTS", self.root / "clients"):
            client = inputs.client_from_args(client="Named Client", holder="Source Layout Client")
        self.assertEqual(client.input_dir, BASE / "source")
        self.assertEqual(client.output, BASE / "FADS_2026_Form_1_Stock_Report_named-client.xlsx")
        with self.assertRaisesRegex(inputs.InputError, "cannot be combined with a different --input-dir"):
            inputs.client_from_args(use_source=True, input_dir=self.client, holder="Source Layout Client")

    def test_holder_only_cli_reads_existing_gl_by_status_and_pdfs(self):
        output = self.root / "source-layout.xlsx"
        process = subprocess.run([sys.executable, str(BASE / "build_report.py"), "--holder", "Source Layout Client", "--output", str(output)], cwd=self.root, capture_output=True, text=True, check=False)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertIn("Lots: 21; in scope: 20", process.stdout)
        values = openpyxl.load_workbook(output, data_only=True)
        try:
            self.assertEqual(values["Form 1 Stocks"]["H7"].value, "Source Layout Client")
            self.assertEqual([values["Form 1 Stocks"].cell(row, 1).value for row in range(7, 10)], ["AMD-H", "AMD-S", "QCOM-H"])
            self.assertEqual(values["Reconciliation"]["G7"].value, "MATCH")
            self.assertEqual(values["Reconciliation"]["G8"].value, "MATCH")
            paths = {values["Source Index"].cell(row, 2).value for row in range(7, values["Source Index"].max_row + 1)}
            self.assertIn("source/broker/Amd_G&L_Expanded.xlsx", paths)
            self.assertIn("source/broker/ByStatus_expanded_amd_holding.xlsx", paths)
            self.assertIn("source/broker/AMD_statement_jan_march26.pdf", paths)
            self.assertIn("source/previous/final Calculation sheet-2025-26- DEEPAK.xlsx", paths)
            self.assertIn("source/market/US_Stock_History.xlsx", paths)
        finally:
            values.close()

    def test_generic_pdf_parser_discovers_tickers_from_positions(self):
        client = inputs.Client(name="test", input_dir=self.client, holder="Test", output=self.root / "out.xlsx")
        client.statements = sorted((BASE / "source" / "broker").glob("*.pdf"))
        rows = inputs.parse_statements(client, {"AMD", "QCOM"})
        self.assertEqual(len(rows), 13)
        self.assertEqual({row["ticker"] for row in rows}, {"AMD", "QCOM"})
        self.assertEqual(next(row["qty"] for row in rows if row["ticker"] == "AMD" and row["date"] == date(2026, 3, 31)), 669)

    def test_init_client_creates_scaffold_without_real_data(self):
        self.assertEqual(inputs.slug("Client Name"), "client-name")
        self.assertEqual(inputs.slug("ક્લાયન્ટ નામ"), "ક્લાયન્ટ-નામ")
        with patch.object(inputs, "CLIENTS", self.root / "clients"):
            path = inputs.initialize_client("Client Name", "Configured Client")
            client = inputs.client_from_args(client="Client Name")
        self.assertEqual(path, self.root / "clients" / "client-name")
        for folder in ("broker", "previous", "statements", "market", "output"):
            self.assertTrue((path / folder).is_dir())
        self.assertEqual(json.loads((path / "client.json").read_text())["holder"], "Configured Client")
        self.assertEqual(client.input_dir, path)
        self.assertEqual(client.output, path / "output" / "FADS_2026_Form_1_Stock_Report_client-name.xlsx")


if __name__ == "__main__":
    unittest.main()
