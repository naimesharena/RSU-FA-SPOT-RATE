import hashlib
import sys
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parents[1]
ROOT = BASE.parent
sys.path.insert(0, str(BASE))
import build_report as report


class ReportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.path = BASE / "FADS_2026_Form_1_Stock_Report.xlsx"
        cls.values = openpyxl.load_workbook(cls.path, data_only=True)
        cls.formulas = openpyxl.load_workbook(cls.path, data_only=False)
        report.ensure_sources()
        cls.prior = report.prior_data()
        cls.lots = report.make_lots(cls.prior)
        cls.stocks = report.stock_data()
        cls.rbi = report.rbi_data()
        cls.sbi = report.sbi_data()
        cls.statements = report.parse_statements()
        cls.fx = report.calculate(cls.lots, cls.stocks, cls.rbi, cls.sbi)

    @classmethod
    def tearDownClass(cls):
        cls.values.close()
        cls.formulas.close()

    def test_source_copies_are_exact(self):
        for name, (path, archive, member) in report.SOURCES.items():
            with self.subTest(name=name):
                self.assertTrue(path.is_file())
                with zipfile.ZipFile(ROOT / archive) as zf:
                    self.assertEqual(hashlib.sha256(path.read_bytes()).digest(), hashlib.sha256(zf.read(member)).digest())

    def test_workbook_integrity_and_no_formula_errors(self):
        with zipfile.ZipFile(self.path) as zf:
            self.assertIsNone(zf.testzip())
        self.assertEqual(self.values.sheetnames, ["Form 1 Stocks", "Lot Working", "Reconciliation", "Stock Prices", "RBI USD", "SBI USD", "Statements", "Source Index", "Guide", "Settings", "Lists"])
        for ws in self.values:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        self.assertNotIn(cell.value, {"#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?"}, (ws.title, cell.coordinate))
        self.assertEqual(self.formulas["Form 1 Stocks"]["P7"].value, '=IF(COUNT(I7,M7,O7)=3,MAX(I7,M7,O7),"")')
        self.assertEqual(self.formulas["Form 1 Stocks"]["P8"].value, '=IF(COUNT(I8,M8,O8)=3,MAX(I8,M8,O8),"")')
        self.assertEqual(self.formulas["Form 1 Stocks"]["P9"].value, '=IF(COUNT(I9,M9,O9)=3,MAX(I9,M9,O9),"")')
        self.assertEqual(self.formulas["Lot Working"]["AG7"].value, '=IF(COUNT(AC7,AE7,AF7)=3,MAX(AC7,AE7,AF7),"")')

    def test_source_quantities_and_scope(self):
        self.assertEqual(len(self.lots), 21)
        self.assertEqual(sum(lot["scope"] != "Acquired after valuation" for lot in self.lots), 20)
        self.assertEqual(sum(lot["held"] for lot in self.lots if lot["ticker"] == "AMD"), 669)
        self.assertEqual(sum(lot["held"] for lot in self.lots if lot["ticker"] == "QCOM"), 152)
        self.assertEqual(sum(lot["sold_before"] for lot in self.lots if lot["ticker"] == "AMD"), 41)
        self.assertEqual(sum(lot["qty"] for lot in self.lots if lot["ticker"] == "QCOM" and lot["sale"] and lot["sale"] > report.VALUATION), 75)
        self.assertEqual(sum(lot["qty"] for lot in self.lots if lot["scope"] == "Acquired after valuation"), 16)
        self.assertTrue(all(lot["prior"] for lot in self.lots))
        ws = self.values["Reconciliation"]
        self.assertEqual([ws.cell(r, 6).value for r in range(7, 12)], [0, 0, 0, 0, 0])
        self.assertEqual([ws.cell(r, 7).value for r in range(7, 12)], ["MATCH", "MATCH", "MATCH", "MATCH", "EXCLUDED"])

    def test_valuation_fx_and_stock_dates(self):
        self.assertEqual(self.fx["date"], date(2026, 3, 30))
        self.assertEqual(self.fx["rate"], 94.6543)
        self.assertNotIn(date(2026, 3, 31), {row["date"] for row in self.rbi})
        self.assertEqual(next(row["rate"] for row in self.sbi if row["date"] == date(2026, 3, 31)), 93.15)
        stocks = {(row["ticker"], row["date"]): row for row in self.stocks}
        amd = stocks[("AMD", date(2026, 3, 31))]
        qcom = stocks[("QCOM", date(2026, 3, 31))]
        self.assertEqual((amd["low"], amd["high"], amd["close"]), (196.41, 204.0, 203.43))
        self.assertEqual((qcom["low"], qcom["high"], qcom["close"]), (125.78, 129.29, 128.78))
        self.assertAlmostEqual((amd["low"] + amd["high"]) / 2, 200.205)
        self.assertAlmostEqual((qcom["low"] + qcom["high"]) / 2, 127.535)
        ws = self.values["Form 1 Stocks"]
        self.assertEqual(ws["N7"].value, datetime(2026, 3, 31))
        self.assertEqual(ws["R7"].value, datetime(2026, 3, 31))
        self.assertEqual(ws["R8"].value, datetime(2025, 8, 13))
        self.assertEqual(ws["R9"].value, datetime(2026, 3, 31))
        self.assertEqual(ws["X7"].value, datetime(2026, 3, 30))
        self.assertEqual(ws["Y7"].value, 94.6543)

    def test_historical_fx_dates_are_not_fabricated(self):
        by_key = {(lot["ticker"], lot["acq"], lot["qty"]): lot for lot in self.lots}
        self.assertEqual(by_key[("QCOM", date(2021, 11, 20), 15)]["acq_fx_target"], date(2021, 10, 31))
        self.assertEqual(by_key[("QCOM", date(2021, 11, 20), 15)]["acq_fx"]["date"], date(2021, 10, 29))
        self.assertEqual(by_key[("QCOM", date(2022, 5, 20), 22)]["acq_fx_target"], date(2022, 4, 30))
        self.assertEqual(by_key[("QCOM", date(2022, 5, 20), 22)]["acq_fx"]["date"], date(2022, 4, 29))
        amd = by_key[("AMD", date(2023, 11, 9), 41)]
        self.assertEqual(amd["sale_fx_target"], date(2025, 7, 31))
        self.assertEqual(amd["sale_fx"]["date"], date(2025, 7, 31))
        self.assertEqual(amd["sale_fx"]["rate"], 87.15)
        self.assertEqual(amd["acq_fmv"], 113.49)
        self.assertEqual(amd["basis"], 97.020073)
        self.assertAlmostEqual(amd["prior"]["cost"], 385555.0374, places=6)

    def test_main_formulas_and_cached_values(self):
        ws = self.values["Form 1 Stocks"]
        for row in (7, 8, 9):
            values = [ws.cell(row, col).value for col in (9, 13, 15)]
            self.assertTrue(all(isinstance(value, (int, float)) for value in values))
            self.assertAlmostEqual(ws.cell(row, 16).value, max(values), places=6)
            self.assertIsNone(ws.cell(row, 12).value)
        self.assertEqual(ws["D7"].value, 669)
        self.assertEqual(ws["D8"].value, 41)
        self.assertEqual(ws["D9"].value, 152)
        self.assertEqual(ws["K7"].value, "2023-24")
        self.assertEqual(ws["K8"].value, "2023-24")
        self.assertEqual(ws["K9"].value, "2020-21")
        self.assertAlmostEqual(ws["P7"].value, 12794472.844322, places=6)
        self.assertAlmostEqual(ws["P8"].value, 722552.1181263087, places=6)
        self.assertAlmostEqual(ws["P9"].value, 2128247.037425815, places=6)
        self.assertAlmostEqual(ws["P12"].value, sum(ws.cell(r, 16).value for r in (7, 8, 9)), places=6)
        self.assertAlmostEqual(ws["AD7"].value, 116746.14034849964, places=6)
        self.assertAlmostEqual(ws["AD9"].value, 39932.28281250037, places=6)
        self.assertEqual(ws["AH8"].value, 7633.590002)

    def test_lot_formulas_and_excluded_row(self):
        ws = self.values["Lot Working"]
        for row in range(7, 27):
            self.assertIsNotNone(ws.cell(row, 29).value)
            self.assertIsNotNone(ws.cell(row, 31).value)
            self.assertIsNotNone(ws.cell(row, 32).value)
            self.assertIsNotNone(ws.cell(row, 33).value)
            self.assertAlmostEqual(ws.cell(row, 32).value, max(ws.cell(row, 29).value, ws.cell(row, 31).value), places=6)
            self.assertAlmostEqual(ws.cell(row, 33).value, max(ws.cell(row, 29).value, ws.cell(row, 31).value, ws.cell(row, 32).value), places=6)
            self.assertAlmostEqual(ws.cell(row, 52).value, ws.cell(row, 33).value, places=6)
        self.assertEqual(ws["F27"].value, "Acquired after valuation")
        for col in (29, 30, 31, 32, 33, 52):
            self.assertIsNone(ws.cell(27, col).value)
        self.assertEqual(ws["J27"].value, 16)
        self.assertEqual(ws["G27"].value, datetime(2026, 5, 8))
        self.assertEqual(ws["X27"].value, 455.19)

    def test_statement_evidence_and_source_index(self):
        self.assertEqual(len(self.statements), 13)
        for ticker, qty in (("AMD", 669), ("QCOM", 152)):
            matching = [s for s in self.statements if s["ticker"] == ticker and s["date"] == report.VALUATION]
            self.assertEqual(len(matching), 1)
            self.assertEqual(matching[0]["qty"], qty)
        ws = self.values["Source Index"]
        self.assertEqual(ws.max_row, 6 + len(report.SOURCES))
        for row in range(7, 7 + len(report.SOURCES)):
            self.assertTrue((BASE / ws.cell(row, 2).value).is_file())


if __name__ == "__main__":
    unittest.main()
