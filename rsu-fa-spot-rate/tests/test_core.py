"""Offline test suite for the FA spot-rate build.

Covers: bundled data-folder resolution, stock-history → Yahoo-sheet fallback,
SBI-primary/RBI-fallback FX, and the Schedule FA SPOT-DATE conversion rule
(capital gains / dividend / other income keep the prior month-end rule).
"""
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from app.core import (make_output, _extract_pdf_stock_positions, _extract_pdf_cash_events,
                      read_holding_files, load_repository_rates, lookup_repository_rate,
                      normalize_data_root, resolve_data_root, default_data_root,
                      find_stock_history_workbook, APP_ROOT)


class OfflineDataFolderTests(unittest.TestCase):
    def test_default_data_root_is_bundled_and_github_layout(self):
        root=default_data_root()
        self.assertIsNotNone(root)
        self.assertEqual(root, APP_ROOT/"data")
        # Layout mirrors the GitHub exchange-rate repository: a download drops in as-is.
        self.assertTrue((root/"stock-history"/"US_Stock_History.xlsx").exists())
        self.assertTrue((root/"yahoo-stock-history"/"US_Stock_History.xlsx").exists())
        self.assertTrue((root/"SBI-TT-rate"/"USD.xlsx").exists())
        self.assertTrue((root/"RBI-reference-rate"/"USD.xlsx").exists())

    def test_resolve_data_root_prefers_supplied_then_bundled(self):
        with tempfile.TemporaryDirectory() as d:
            supplied=Path(d)/"SBI-TT-rate";supplied.mkdir()
            self.assertEqual(resolve_data_root(d),Path(d).resolve())
        self.assertEqual(resolve_data_root(None),default_data_root())

    def test_normalize_accepts_github_exchange_rate_layout(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);(root/"exchange rate"/"data"/"SBI-TT-rate").mkdir(parents=True)
            self.assertEqual(normalize_data_root(root),(root/"exchange rate"/"data").resolve())

    def test_stock_history_falls_back_to_yahoo_sheet_when_primary_missing(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);(root/"yahoo-stock-history").mkdir(parents=True)
            wb=Workbook();wb.active.title="AMD";wb.save(root/"yahoo-stock-history"/"US_Stock_History.xlsx")
            picked=find_stock_history_workbook(root)
            self.assertIsNotNone(picked)
            self.assertIn("yahoo-stock-history",str(picked))

    def test_stock_history_prefers_primary_sheet(self):
        root=default_data_root()
        picked=find_stock_history_workbook(root)
        self.assertIsNotNone(picked)
        self.assertIn("stock-history",str(picked))
        self.assertNotIn("yahoo",str(picked))


class RateFeedTests(unittest.TestCase):
    def test_repo_rate_priority_and_rbi_fallback(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);sbi_dir=root/"SBI-TT-rate";rbi_dir=root/"RBI-reference-rate"
            sbi_dir.mkdir();rbi_dir.mkdir()
            wb=Workbook();ws=wb.active;ws.title="USD"
            ws.append(["DATE","CARD TIME","TT BUY","TT SELL"])
            ws.append([datetime(2025,7,30),"15:00",88,89])
            wb.save(sbi_dir/"USD.xlsx")
            wb=Workbook();ws=wb.active;ws.title="USD"
            ws.append(["DATE","RBI REFERENCE RATE","UNIT (FC)","RATE PER 1 FC"])
            ws.append([datetime(2025,7,31),95,1,95])
            wb.save(rbi_dir/"USD.xlsx")
            sbi,rbi,issues=load_repository_rates(root,"USD")
            self.assertFalse(any(i.area=="SBI TT Feed" and i.severity=="Error" for i in issues))
            point,source=lookup_repository_rate(sbi,rbi,datetime(2025,7,31).date())
            self.assertEqual(point[0].isoformat(),"2025-07-30")
            self.assertEqual(point[1],88)
            self.assertEqual(source,"SBI TT BUY")  # do not silently substitute same-day RBI mid-rate
            point,source=lookup_repository_rate([],rbi,datetime(2025,7,31).date())
            self.assertEqual(point[1],95)
            self.assertEqual(source,"RBI reference fallback")


def _write_rates(path, rows):
    fx=Workbook();r=fx.active;r.title="Rates";r.append(["Date","TT BUY"])
    for row in rows:r.append(row)
    fx.save(path)


def _write_gl(path):
    gl=Workbook();s=gl.active;s.title="G&L_Expanded"
    s.append(["Record Type","Symbol","Plan Type","Quantity","Date Acquired","Adjusted Cost Basis","Date Sold","Total Proceeds"])
    s.append(["Sell","ACME","ESPP",2,"01/15/2024",100,"08/15/2025",160])
    gl.save(path)


class FaSpotDateTests(unittest.TestCase):
    """Schedule FA uses the SPOT date; CG/dividend keep the prior month-end rule."""

    def _run(self, d, market_path=None, market_sheets=None, **kwargs):
        _write_gl(d/"gl.xlsx")
        # Same-day spot rates that differ from the prior month-end values:
        #   acq 2024-01-15 -> spot 79 (month-end would be 78 @ 2023-12-31)
        #   sale 2025-08-15 -> spot 83 (month-end would be 82 @ 2025-07-31)
        #   peak 2025-01-02 -> spot 81 (month-end would be 80 @ 2024-12-31)
        _write_rates(d/"rates.xlsx",[
            [datetime(2023,12,31),78],[datetime(2024,1,15),79],[datetime(2024,12,31),80],
            [datetime(2025,1,2),81],[datetime(2025,7,31),82],[datetime(2025,8,15),83],
            [datetime(2025,12,31),85]])
        result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],
                           market_path=str(d/"market.xlsx") if market_path is None and (d/"market.xlsx").exists() else market_path,
                           market_sheets=market_sheets if market_sheets is not None else {},
                           rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",
                           rate_date_col=1,rate_value_col=2,pdf_paths=[],
                           output_path=str(d/"output.xlsx"),**kwargs)
        return result,load_workbook(d/"output.xlsx",data_only=True)

    def test_fa_uses_spot_date_and_cg_keeps_month_end(self):
        with tempfile.TemporaryDirectory() as tmp:
            d=Path(tmp)
            market=Workbook();m=market.active;m.title="ACME"
            m.append(["Date","Close/Last","Volume","Open","High","Low"])
            m.append([datetime(2024,1,15),40,100,39,45,38])
            m.append([datetime(2025,1,2),50,100,49,55,48])
            m.append([datetime(2025,12,31),60,100,59,65,58])
            market.save(d/"market.xlsx")
            result,out=self._run(d,market_sheets={"ACME":"ACME"})
            self.assertEqual(result["capital_gains"],1)
            # --- Schedule FA: SPOT date ---
            self.assertEqual(out["FA Valuation"]["J4"].value,2*40*79)   # acq cost INR @ spot 79 (not 78)
            self.assertEqual(out["FA Valuation"]["Q4"].value,160*83)    # sale INR @ spot 83 (not 82)
            self.assertEqual(out["FA Valuation"]["Y4"].value,50)        # highest close, not intraday high
            self.assertEqual(out["FA Valuation"]["AA4"].value,81)       # peak FX @ spot 81 (not 80)
            self.assertEqual(out["FA Valuation"]["H4"].value.date().isoformat(),"2024-01-15")   # acq FX date = spot date
            self.assertEqual(out["FA Valuation"]["P4"].value.date().isoformat(),"2025-08-15")   # sale FX date = spot date
            # --- Capital Gains: unchanged prior month-end rule ---
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            out.close()

    def test_make_output_offline_bundled_feed_and_stock_sheets(self):
        """Full offline run: no data_root supplied → bundled data folder + stock-history."""
        with tempfile.TemporaryDirectory() as tmp:
            d=Path(tmp)
            _write_gl(d/"gl.xlsx")
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],
                               market_path=None,market_sheets={},rate_path=None,
                               pdf_paths=[],output_path=str(d/"out.xlsx"),use_repo_rates=True)
            out=load_workbook(d/"out.xlsx",data_only=True)
            self.assertTrue((d/"out.xlsx").exists())
            # Bundled rates loaded offline: SBI TT BUY series exists.
            rate_rows=[r for r in out["INR Working"].iter_rows(min_row=4,values_only=True) if r and r[0]]
            self.assertTrue(any("SBI TT BUY" in str(r[4]) for r in rate_rows))
            # Bundled stock-history workbook auto-mapped for the symbol.
            err=" ".join(str(c.value) for row in out["Error Report"].iter_rows() for c in row if c.value)
            self.assertNotIn("no stock-history workbook found",err)
            self.assertNotIn("Offline data folder not found",err)
            out.close()

    def test_offline_reports_missing_stock_folder_without_network(self):
        with tempfile.TemporaryDirectory() as tmp:
            d=Path(tmp)
            _write_gl(d/"gl.xlsx")
            empty=d/"emptydata";empty.mkdir()
            (empty/"SBI-TT-rate").mkdir()
            _write_rates(empty/"SBI-TT-rate"/"USD.xlsx",[[datetime(2025,7,31),82]])
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],
                               market_path=None,market_sheets={},rate_path=None,pdf_paths=[],
                               output_path=str(d/"out.xlsx"),data_root=str(empty),use_repo_rates=True)
            out=load_workbook(d/"out.xlsx",data_only=True)
            err=" ".join(str(c.value) for row in out["Error Report"].iter_rows() for c in row if c.value)
            self.assertIn("no stock-history workbook found",err)
            out.close()


class SourceImportTests(unittest.TestCase):
    def test_optional_sources_still_generate_review_workbook(self):
        with tempfile.TemporaryDirectory() as d:
            out=Path(d)/"draft.xlsx"
            result=make_output(fy_start=2025,output_path=str(out))
            self.assertTrue(out.exists())
            self.assertEqual(result["lots"],0)
            wb=load_workbook(out,data_only=True)
            self.assertEqual(len(wb.sheetnames),11)
            report=" ".join(str(c.value) for row in wb["Error Report"].iter_rows() for c in row if c.value)
            self.assertIn("No G&L sale workbook supplied",report)
            self.assertIn("No PDF statements supplied",report)
            self.assertIsNone(wb["Tax Summary"]["B4"].value)
            self.assertIsNone(wb["Tax Summary"]["B5"].value)
            wb.close()

    def test_pdf_positions_parse_statement_date_and_share_total(self):
        text=("CLIENT STATEMENT For the Period November 1- December31, 2025 Page 8 of 10\\n"
              "Security Description Quantity Share Price Total Cost Market Value Gain/(Loss)\\n"
              "QUALCOMM INC (QCOM) 152.000 $171.050 $19,207.65 $25,999.60 $6,791.95")
        position=_extract_pdf_stock_positions(text,"statement.pdf",8)
        self.assertEqual(len(position),1)
        self.assertEqual(position[0]["symbol"],"QCOM")
        self.assertEqual(position[0]["date"].isoformat(),"2025-12-31")
        self.assertEqual(position[0]["shares"],152)

    def test_pdf_activity_extracts_dividend_withholding_and_interest(self):
        text="""CLIENT STATEMENT For the Period January 1- March31, 2025 Page 7 of 8
CASH FLOW ACTIVITY BY DATE
Activity Settlement
Date Date Activity Type Description Comments Quantity Price Credits/(Debits)
1/31 Interest Income MORGAN STANLEY BANK N.A. (Period 01/01-01/31) $0.01
3/27 Qualified Dividend QUALCOMM INC 129.20
3/27 Tax Withholding QUALCOMM INC (32.30)
NET CREDITS/(DEBITS) $96.92"""
        events=_extract_pdf_cash_events(text,"statement.pdf",7,["QCOM"])
        self.assertEqual([e["kind"] for e in events],["interest","dividend","withholding"])
        self.assertEqual([e["amount"] for e in events],[0.01,129.20,-32.30])
        self.assertTrue(all(e["date"].year==2025 for e in events))
        self.assertEqual(events[1]["symbol"],"QCOM")

    def test_by_status_sellable_lot_import(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d);wb=Workbook();ws=wb.active;ws.title="Sellable"
            ws.append(["Record Type","Symbol","Plan Type","Date Acquired","Sellable Qty."])
            ws.append(["Grant","ACME","Rest. Stock","15-AUG-2024",12])
            ws.append(["Overall Total",None,None,None,None]);wb.save(d/"holding.xlsx")
            records,issues=read_holding_files([str(d/"holding.xlsx")])
            self.assertEqual(issues,[])
            self.assertEqual(len(records),1)
            self.assertEqual(records[0]["symbol"],"ACME")
            self.assertEqual(records[0]["quantity"],12)
            self.assertEqual(records[0]["acquired"].isoformat(),"2024-08-15")

    def test_year_windows_and_independent_output_tabs(self):
        with tempfile.TemporaryDirectory() as d:
            d=Path(d)
            _write_gl(d/"gl.xlsx")
            market=Workbook();m=market.active;m.title="ACME"
            m.append(["Date","Close/Last","Volume","Open","High","Low"])
            m.append([datetime(2024,1,15),40,100,39,45,38])
            m.append([datetime(2025,1,2),50,100,49,55,48])
            m.append([datetime(2025,12,31),60,100,59,65,58])
            market.save(d/"market.xlsx")
            _write_rates(d/"rates.xlsx",[[datetime(2023,12,31),78],[datetime(2024,12,31),80],
                                         [datetime(2025,7,31),82],[datetime(2025,12,31),85]])
            result=make_output(fy_start=2025,gl_paths=[str(d/"gl.xlsx")],holding_paths=[],
                               market_path=str(d/"market.xlsx"),market_sheets={"ACME":"ACME"},
                               rate_path=str(d/"rates.xlsx"),rate_sheet="Rates",
                               rate_date_col=1,rate_value_col=2,pdf_paths=[],output_path=str(d/"output.xlsx"))
            self.assertEqual(result["capital_gains"],1)
            out=load_workbook(d/"output.xlsx",data_only=True)
            self.assertEqual(out.sheetnames,["Dashboard","FA Valuation","Capital Gains","Dividend","Other Income",
                                             "INR Working","Stock Transactions","PDF Extraction","Reconciliation",
                                             "Tax Summary","Error Report"])
            self.assertEqual(out["Dashboard"]["B5"].value,"AY 2026-27")
            self.assertEqual(out["Capital Gains"]["M4"].value,160*82-100*78)
            self.assertEqual(out["FA Valuation"]["A4"].value,"ACME")
            # With no same-day quote, the spot rule falls back to the latest
            # rate on/before the date (= prior month-end here), so values coincide.
            self.assertEqual(out["FA Valuation"]["J4"].value,6240)
            self.assertEqual(out["FA Valuation"]["Q4"].value,13120)
            self.assertEqual(out["FA Valuation"]["W4"].value,0)
            self.assertEqual(out["FA Valuation"]["Y4"].value,50)
            self.assertEqual(out["FA Valuation"]["AA4"].value,80)
            out.close()


if __name__=="__main__":unittest.main()
