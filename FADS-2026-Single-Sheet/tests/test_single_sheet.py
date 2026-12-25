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
from build_report import SHEET, ReportError, build_report


class SimplifiedSingleSheetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory(prefix="fads-simple-test-")
        cls.path = Path(cls.temp.name) / "simple.xlsx"
        cls.result = build_report(output=cls.path)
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
        self.assertEqual(self.ws.dimensions, "A1:AN13")
        self.assertEqual((self.ws.max_row, self.ws.max_column), (13, 40))
        self.assertEqual(self.fws.freeze_panes, "D7")
        self.assertEqual(self.fws.auto_filter.ref, "A6:AN10")
        self.assertEqual(list(self.fws.tables), [])
        self.assertEqual(len(self.formulas._external_links), 0)
        with zipfile.ZipFile(self.path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any(name.startswith("xl/externalLinks/") for name in archive.namelist()))
        self.assertTrue(all(self.ws.cell(11, col).value in (None, "") for col in range(1, 41)))
        self.assertTrue(str(self.ws["A13"].value).startswith("Default (ix) is the sum of per-lot higher-of values"))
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
                         [date(2026, 3, 30)] * 3)
        self.assertEqual([self.ws.cell(r, 25).value for r in (7, 8, 9)], [94.6543] * 3)
        self.assertEqual((self.ws["T7"].value, self.ws["U7"].value, self.ws["V7"].value), (196.41, 204.0, 203.43))
        self.assert_number(self.ws["W7"].value, 200.205)
        self.assertEqual((self.ws["T9"].value, self.ws["U9"].value, self.ws["V9"].value), (125.78, 129.29, 128.78))
        self.assert_number(self.ws["W9"].value, 127.535)
        self.assert_number(self.ws["AH8"].value, 7633.590002)
        self.assert_number(self.ws["W8"].value, 186.185122)
        self.assert_number(self.ws["P12"].value, 15645271.999874122)
        for row in (7, 8, 9):
            self.assertEqual(self.ws.cell(row, 32).value, main.cell(row, 32).value)  # AF historical SBI dates
            self.assertEqual(self.ws.cell(row, 40).value, main.cell(row, 40).value)  # AN sources

    def test_copied_inputs_simple_code_and_delivered_workbook(self):
        expected = {path.relative_to(ROOT / "FADS-2026" / "source").as_posix(): path for path in (ROOT / "FADS-2026" / "source").rglob("*") if path.is_file()}
        copied = {path.relative_to(BASE / "inputs").as_posix(): path for path in (BASE / "inputs").rglob("*") if path.is_file()}
        self.assertEqual(set(copied), set(expected))
        self.assertEqual(len(copied), 16)
        for relative, path in copied.items():
            self.assertEqual(hashlib.sha256(path.read_bytes()).digest(), hashlib.sha256(expected[relative].read_bytes()).digest(), relative)
        self.assertEqual({path.name for path in CODE.iterdir() if path.is_file()}, {"build_report.py", "requirements.txt"})
        self.assertEqual({path.name for path in (BASE / "output").iterdir() if path.is_file()}, {"FADS_2026_Single_Sheet_Report.xlsx"})
        delivered = openpyxl.load_workbook(self.delivered, data_only=True)
        try:
            self.assertEqual(delivered.sheetnames, [SHEET])
            self.assertEqual(delivered[SHEET].dimensions, "A1:AN13")
            self.assert_number(delivered[SHEET]["P12"].value, 15645271.999874122)
        finally:
            delivered.close()

    def test_existing_layout_and_original_protection(self):
        original_hash = hashlib.sha256(self.original_path.read_bytes()).digest()
        existing = Path(self.temp.name) / "existing.xlsx"
        result = build_report(input_dir=ROOT / "FADS-2026" / "source", holder="DEEPAK KUMAR SINGH", output=existing)
        wb = openpyxl.load_workbook(existing, data_only=True)
        try:
            self.assertEqual(wb.sheetnames, [SHEET])
            self.assertEqual(wb[SHEET].dimensions, "A1:AN13")
            self.assert_number(wb[SHEET]["P12"].value, 15645271.999874122)
            self.assertEqual(len(result["lots"]), 21)
            self.assertEqual(len(result["groups"]), 3)
        finally:
            wb.close()
        with self.assertRaisesRegex(ReportError, "must not overwrite"):
            build_report(output=self.original_path)
        self.assertEqual(hashlib.sha256(self.original_path.read_bytes()).digest(), original_hash)


if __name__ == "__main__":
    unittest.main()
