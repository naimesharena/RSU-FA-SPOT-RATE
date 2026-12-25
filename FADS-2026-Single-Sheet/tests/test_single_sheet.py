import hashlib
import sys
import tempfile
import unittest
import zipfile
from datetime import date, datetime
from pathlib import Path

sys.dont_write_bytecode = True

import openpyxl
from openpyxl.formula import Tokenizer

BASE = Path(__file__).resolve().parents[1]
ROOT = BASE.parent
CODE = BASE / "code"
sys.path.insert(0, str(CODE))
from single_inputs import InputError
from single_report import SHEET, run_single


class SingleSheetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix="fads-single-test-")
        cls.path = Path(cls.temp.name) / "single.xlsx"
        cls.result = run_single(output=cls.path)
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

    def test_single_visible_sheet_integrity_and_local_formulas(self):
        self.assertEqual(self.values.sheetnames, [SHEET])
        self.assertEqual(self.ws.sheet_state, "visible")
        self.assertEqual(self.fws.freeze_panes, "D5")
        self.assertEqual(len(self.formulas._external_links), 0)
        with zipfile.ZipFile(self.path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any(name.startswith("xl/externalLinks/") for name in archive.namelist()))
        formulas = 0
        for row in self.fws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formulas += 1
                    self.assertNotIn("!", cell.value, (cell.coordinate, cell.value))
                    self.assertNotIn("[", cell.value, (cell.coordinate, cell.value))
                    self.assertTrue(Tokenizer(cell.value).items)
        self.assertGreater(formulas, 500)
        for row in self.ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    self.assertNotIn(cell.value, {"#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!"}, cell.coordinate)

    def test_original_form1_values_and_dates(self):
        main = self.original["Form 1 Stocks"]
        for row in range(7, 13):
            for col in range(1, 41):
                expected = main.cell(row, col).value
                actual = self.ws.cell(row, col).value
                if isinstance(expected, (int, float)):
                    self.assert_number(actual, expected)
                elif isinstance(expected, (date, datetime)):
                    self.assertEqual(actual, expected, (row, col))
        for row in (7, 8, 9):
            self.assertEqual(self.fws.cell(row, 16).value, f'=IF(COUNT(I{row},M{row},O{row})=3,MAX(I{row},M{row},O{row}),"")')
            self.assertIsNone(self.ws.cell(row, 12).value)
        self.assertEqual([self.ws.cell(r, 4).value for r in (7, 8, 9)], [669, 41, 152])
        self.assertEqual([self.ws.cell(r, 11).value for r in (7, 8, 9)], ["2023-24", "2023-24", "2020-21"])
        self.assertEqual([self.ws.cell(r, 18).value for r in (7, 8, 9)], [datetime(2026, 3, 31), datetime(2025, 8, 13), datetime(2026, 3, 31)])
        self.assertEqual([self.ws.cell(r, 24).value for r in (7, 8, 9)], [datetime(2026, 3, 30)] * 3)
        self.assertEqual([self.ws.cell(r, 25).value for r in (7, 8, 9)], [94.6543] * 3)
        self.assert_number(self.ws["P12"].value, 15645271.999874122)
        self.assert_number(self.ws["AH8"].value, 7633.590002)
        self.assert_number(self.ws["W8"].value, 186.185122)

    def test_all_lot_numeric_and_date_values_match_original(self):
        original = self.original["Lot Working"]
        for index in range(21):
            row = self.result["lot_rows"][f'{"AMD" if index < 12 or index == 20 else "QCOM"}-{index + 1:02d}']
            old_row = 7 + index
            self.assertEqual(self.ws.cell(row, 1).value, original.cell(old_row, 1).value)
            self.assertEqual(self.ws.cell(row, 4).value, original.cell(old_row, 4).value)
            for col in range(1, 54):
                expected = original.cell(old_row, col).value
                actual = self.ws.cell(row, col).value
                if isinstance(expected, (int, float)):
                    self.assert_number(actual, expected)
                elif isinstance(expected, (date, datetime)):
                    self.assertEqual(actual, expected, (row, col))
                elif expected is None and col not in (47, 48):
                    self.assertIsNone(actual, (row, col))
        excluded = self.result["lot_rows"]["AMD-21"]
        self.assertEqual(self.ws.cell(excluded, 6).value, "Acquired after valuation")
        self.assertEqual(self.ws.cell(excluded, 7).value, datetime(2026, 5, 8))
        self.assertEqual(self.ws.cell(excluded, 10).value, 16)
        for col in (29, 30, 31, 32, 33, 52): self.assertIsNone(self.ws.cell(excluded, col).value)

    def test_actual_stock_rbi_and_sbi_dates_are_explicit(self):
        quick = {self.ws.cell(r, 1).value: r for r in range(self.result["sections"]["quick"] + 3, self.result["sections"]["navigation"])}
        amd = quick["AMD-H – stock price (vii)"]
        sold = quick["AMD-S – actual sale price (vii)"]
        reference = quick["AMD-S – quote reference only"]
        qcom = quick["QCOM-H – stock price (vii)"]
        rbi = quick["RBI USD/INR – FADS"]
        self.assertEqual(self.ws.cell(amd, 3).value, datetime(2026, 3, 31)); self.assert_number(self.ws.cell(amd, 4).value, 200.205)
        self.assertEqual(self.ws.cell(qcom, 3).value, datetime(2026, 3, 31)); self.assert_number(self.ws.cell(qcom, 4).value, 127.535)
        self.assertEqual(self.ws.cell(sold, 3).value, datetime(2025, 8, 13)); self.assert_number(self.ws.cell(sold, 4).value, 186.185122)
        self.assertEqual(self.ws.cell(reference, 3).value, datetime(2025, 8, 13)); self.assert_number(self.ws.cell(reference, 4).value, 183.015)
        self.assertEqual(self.ws.cell(rbi, 3).value, datetime(2026, 3, 30)); self.assert_number(self.ws.cell(rbi, 4).value, 94.6543)
        historical = {}
        for row in range(self.result["sections"]["sbi_dates"] + 3, self.result["sections"]["lots"]):
            if self.ws.cell(row, 1).value:
                historical[(self.ws.cell(row, 1).value, self.ws.cell(row, 3).value)] = row
        amd_sale = historical[("AMD-12", "Sale")]
        self.assertEqual(self.ws.cell(amd_sale, 6).value, datetime(2025, 7, 31)); self.assert_number(self.ws.cell(amd_sale, 7).value, 87.15)
        qcom_sale = historical[("QCOM-13", "Sale")]
        self.assertEqual(self.ws.cell(qcom_sale, 6).value, datetime(2026, 4, 30)); self.assert_number(self.ws.cell(qcom_sale, 7).value, 94.6)
        weekend = historical[("QCOM-17", "Acquisition")]
        self.assertEqual(self.ws.cell(weekend, 5).value, datetime(2021, 10, 31)); self.assertEqual(self.ws.cell(weekend, 6).value, datetime(2021, 10, 29)); self.assert_number(self.ws.cell(weekend, 7).value, 74.4)

    def test_raw_histories_statements_and_source_index(self):
        self.assertEqual(len(self.result["stocks"]), 5758); self.assertEqual(len(self.result["rbi"]), 6807); self.assertEqual(len(self.result["sbi"]), 2606)
        self.assertEqual(len(self.result["statements"]), 13)
        self.assertEqual(list(self.fws.tables), ["StockHistory", "RBIHistory", "SBIHistory"])
        for ticker, expected in (("AMD", (196.41, 204.0, 203.43, 2694)), ("QCOM", (125.78, 129.29, 128.78, 2706))):
            row = self.result["stock_rows"][(ticker, date(2026, 3, 31))]
            self.assertEqual(self.ws.cell(row, 1).value, datetime(2026, 3, 31))
            self.assertEqual(self.ws.cell(row, 2).value, ticker)
            self.assertEqual(tuple(self.ws.cell(row, col).value for col in (5, 4, 3, 9)), expected)
        row = self.result["rbi_rows"][date(2026, 3, 30)]
        self.assertEqual(self.ws.cell(row, 1).value, datetime(2026, 3, 30)); self.assert_number(self.ws.cell(row, 2).value, 94.6543); self.assertEqual(self.ws.cell(row, 6).value, 6629)
        row = self.result["sbi_rows"][date(2026, 3, 31)]
        self.assert_number(self.ws.cell(row, 3).value, 93.15)
        source_start = self.result["sections"]["sources"] + 3
        copied = [self.ws.cell(row, 2).value for row in range(source_start, self.result["sections"]["guide"]) if self.ws.cell(row, 2).value]
        self.assertEqual(len(copied), 16)
        for relative in copied:
            self.assertTrue((BASE / relative).is_file(), relative)
        rec_start = self.result["sections"]["reconciliation"] + 3
        self.assertEqual([self.ws.cell(row, 7).value for row in range(rec_start, rec_start + 5)], ["MATCH", "MATCH", "MATCH", "MATCH", "EXCLUDED"])

    def test_copied_files_are_exact_and_folders_are_isolated(self):
        expected = {path.relative_to(ROOT / "FADS-2026" / "source").as_posix(): path for path in (ROOT / "FADS-2026" / "source").rglob("*") if path.is_file()}
        copied = {path.relative_to(BASE / "inputs").as_posix(): path for path in (BASE / "inputs").rglob("*") if path.is_file()}
        self.assertEqual(set(copied), set(expected))
        self.assertEqual(len(copied), 16)
        for relative, path in copied.items():
            self.assertEqual(hashlib.sha256(path.read_bytes()).digest(), hashlib.sha256(expected[relative].read_bytes()).digest(), relative)
        self.assertEqual({path.name for path in CODE.iterdir() if path.is_file()}, {"single_report.py", "single_inputs.py", "single_common.py", "requirements.txt"})
        self.assertEqual({path.name for path in (BASE / "output").iterdir() if path.is_file()}, {"FADS_2026_Single_Sheet_Report.xlsx"})
        self.assertTrue(self.delivered.is_file())
        delivered = openpyxl.load_workbook(self.delivered, data_only=True)
        try:
            self.assertEqual(delivered.sheetnames, [SHEET]); self.assert_number(delivered[SHEET]["P12"].value, 15645271.999874122)
        finally:
            delivered.close()

    def test_existing_layout_and_original_protection(self):
        original_hash = hashlib.sha256(self.original_path.read_bytes()).digest()
        existing = Path(self.temp.name) / "existing.xlsx"
        result = run_single(input_dir=ROOT / "FADS-2026" / "source", holder="DEEPAK KUMAR SINGH", output=existing)
        wb = openpyxl.load_workbook(existing, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, [SHEET]); self.assert_number(wb[SHEET]["P12"].value, 15645271.999874122)
            self.assertEqual(len(result["lots"]), 21); self.assertEqual(len(result["statements"]), 13)
        finally:
            wb.close()
        with self.assertRaisesRegex(InputError, "must not overwrite"):
            run_single(output=self.original_path)
        self.assertEqual(hashlib.sha256(self.original_path.read_bytes()).digest(), original_hash)


if __name__ == "__main__":
    unittest.main()
