#!/usr/bin/env python3
"""Build the FADS 2026 stock working paper from the supplied, local archives."""
from __future__ import annotations

import argparse
import calendar
import re
import zipfile
from collections import defaultdict
from datetime import date, datetime, time
from pathlib import Path

import openpyxl
import xlsxwriter
from pypdf import PdfReader
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
VALUATION = date(2026, 3, 31)
REPORT = BASE / "FADS_2026_Form_1_Stock_Report.xlsx"
HOLDER = "DEEPAK KUMAR SINGH"
COUNTRY = "United States of America"
EXCHANGE = "NASDAQ"
RULE_URL = "https://www.incometaxindia.gov.in/documents/d/guest/notification-no-114-2026-pdf"
FAQ_URL = "https://www.incometaxindia.gov.in/documents/d/guest/supplementary-faqs-fast-ds-pdf"
RBI_URL = "https://www.rbi.org.in/scripts/referenceratearchive.aspx"
STOCK_URL = "https://api.nasdaq.com/api/quote/<SYMBOL>/historical"

BROKER = [
    "Amd_G&L_Expanded.xlsx", "ByStatus_expanded_amd_holding.xlsx",
    "ByStatus_expanded_qualcomm_holding.xlsx", "Qualcomm_G&L_Expanded.xlsx",
    "AMD_statement_april_dec25.pdf", "AMD_statement_jan_march26.pdf",
    "Qualcomm_etrade_statement_Jan_march_25.pdf", "Qualcomm_etrade_statement_March_june25.pdf",
    "Qualcomm_etrade_statement_july_sept25.pdf", "Qualcomm_etrade_statement_march26.pdf",
    "Qualcomm_etrade_statement_nov_dec25.pdf", "Qualcomm_etrade_statement_oct25.pdf",
]
PREVIOUS = "final Calculation sheet-2025-26- DEEPAK.xlsx"
MARKET = {
    "US_Stock_History.xlsx": "stock-history/US_Stock_History.xlsx",
    "RBI_USD.xlsx": "RBI-reference-rate/USD.xlsx",
    "SBI_TT_BUY_USD.xlsx": "SBI-TT-rate/USD.xlsx",
}
SOURCES = {}
for name in BROKER:
    SOURCES[name] = (BASE / "source" / "broker" / name, "RSU-main.zip", "RSU-main/" + name)
SOURCES[PREVIOUS] = (BASE / "source" / "previous" / PREVIOUS, "RSU-main.zip", "RSU-main/" + PREVIOUS)
for name, member in MARKET.items():
    SOURCES[name] = (BASE / "source" / "market" / name, "exchange-rate-main.zip", "exchange-rate-main/exchange rate/data/" + member)

ISSUERS = {"AMD": "Advanced Micro Devices, Inc.", "QCOM": "QUALCOMM Incorporated"}
GROUPS = [
    ("AMD-H", "AMD", "Held at valuation", "AMD – held at valuation"),
    ("AMD-S", "AMD", "Sold before valuation", "AMD – transferred before valuation"),
    ("QCOM-H", "QCOM", "Held at valuation", "QCOM – held at valuation"),
]

MAIN_HEADERS = [
    "Line ID", "Description of security/share *", "Name of issuer *", "Number of securities/shares *",
    "Type of security/share *", "Established securities market where quoted *", "Country where securities market located *",
    "Name(s) under which held *", "Cost of acquisition (In ₹) *", "Date(s) of acquisition *",
    "Relevant previous year of acquisition of shares and securities or earning of income *",
    "Residential status during year of acquisition of shares and securities or earning of income *",
    "Value as determined under Rule 3(1)(c)(I) (In ₹)", "Date of valuation", "Fair market value as per Rule 3",
    "Asset Value as per Rule 3 [Highest of (v),(vii) and (ix)]", "Stock / ticker", "Stock price date used",
    "Stock price date basis", "Stock low (USD)", "Stock high (USD)", "Stock closing price (USD) – reference only",
    "Stock price used (USD/share)", "Exchange rate date used (RBI)", "RBI USD/INR reference rate",
    "Exchange rate lookup date / valuation date", "FX date basis / gap", "Cost basis / method",
    "Aggregate MAX(cost, market/sale) – reference (INR)", "Lot-level excess over aggregate MAX (INR)",
    "Historical acquisition cost INR (prior workbook – reference only)", "Historical acquisition FX dates / prior source",
    "Sale date (if sold before valuation)", "Sale proceeds USD (if sold before valuation)",
    "Rule 3(3) reinvestment USD – optional", "Asset value after Rule 3(3) – reference (INR)",
    "Previous years (all lots)", "Rule / scope / notes", "Data / filing status", "Source / evidence",
]

LOT_HEADERS = [
    "Lot ID", "Stock / ticker", "Plan type", "Grant / order reference", "Source / row", "Scope at valuation",
    "Date(s) of acquisition", "Relevant previous year", "Residential status – confirm", "Number of securities/shares (source)",
    "Shares held at valuation", "Shares transferred before valuation", "Date sold", "Date of valuation", "Stock price date used",
    "Stock low (USD)", "Stock high (USD)", "Stock closing price (USD)", "Stock average (low + high)/2 (USD)",
    "Actual sale proceeds USD – source", "Actual sale price USD/share", "Broker cost basis USD/share – source",
    "Broker cost basis USD total", "Acquisition FMV USD/share – source", "Cash / exercise price USD/share – source",
    "Ordinary income USD/share – source", "Cost basis selected USD/share – editable", "Cost basis selected USD total",
    "Cost (v) INR", "Market or sale (vii) USD total", "Market or sale (vii) INR", "Fair market value (ix) INR",
    "Asset value highest (v,vii,ix) INR", "RBI USD/INR reference rate", "RBI reference rate date used",
    "Historical acquisition FX lookup target (prior month-end)", "Historical acquisition SBI FX actual date",
    "Historical acquisition SBI TT BUY", "Prior FA share price USD – source", "Prior FA acquisition FX – source",
    "Prior FA acquisition cost INR – source cache", "Historical cost INR – selected basis × SBI FX", "Sale FX lookup target (prior month-end)",
    "Sale SBI FX actual date", "Sale SBI TT BUY", "Historical sale proceeds INR – source × SBI FX", "Stock quote source / row",
    "RBI / SBI FX source", "Cost source / note", "Rule 3 method / notes", "Rule 3(3) reinvestment USD – optional input",
    "Asset value after optional Rule 3(3) INR", "Data / filing status",
]

PALETTE = {"navy": "#14283F", "teal": "#087F8C", "teal_dark": "#056672", "light": "#E9F4F5", "green": "#DDF2E8",
           "green_text": "#17614A", "blue": "#EAF2FC", "blue_text": "#185A9D", "amber": "#FFF0CC", "amber_text": "#8A4B00",
           "gray": "#526579", "line": "#D9E3ED", "stripe": "#F3F7FA", "white": "#FFFFFF", "red": "#A82735"}


def to_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return (datetime(1899, 12, 30) + __import__("datetime").timedelta(days=value)).date()
        except (OverflowError, ValueError):
            return None
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                pass
    return None


def num(value):
    if isinstance(value, bool) or value is None or isinstance(value, (datetime, date, time)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "").replace("$", "").replace("₹", "")
        if not text or text in {"--", "-", "NA", "N/A"}:
            return None
        if text.startswith("(") and text.endswith(")"):
            text = "-" + text[1:-1]
        try:
            return float(text)
        except ValueError:
            return None
    return None


def fy(value):
    if not value:
        return ""
    start = value.year if value.month >= 4 else value.year - 1
    return f"{start}-{(start + 1) % 100:02d}"


def month_end(value):
    if not value:
        return None
    if value.month == 1:
        return date(value.year - 1, 12, 31)
    return date(value.year, value.month - 1, calendar.monthrange(value.year, value.month - 1)[1])


def latest(series, target):
    if not target:
        return None
    return next((row for row in reversed(series) if row["date"] <= target), None)


def first_num(*values):
    for value in values:
        parsed = num(value)
        if parsed is not None:
            return parsed
    return None


def ensure_sources():
    for name, (path, archive, member) in SOURCES.items():
        if path.exists():
            continue
        archive_path = ROOT / archive
        if not archive_path.exists():
            raise FileNotFoundError(f"Missing {path}; cannot recover it because {archive_path} is absent")
        path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(archive_path) as zf:
            path.write_bytes(zf.read(member))


def wb_for(name):
    return openpyxl.load_workbook(SOURCES[name][0], read_only=True, data_only=True)


def rows_for(name, sheet):
    wb = wb_for(name)
    try:
        ws = wb[sheet]
        rows = ws.iter_rows(values_only=True)
        headers = list(next(rows))
        result = []
        for index, values in enumerate(rows, 2):
            if any(value is not None for value in values):
                result.append((index, dict(zip(headers, values))))
        return result
    finally:
        wb.close()


def stock_data():
    output = []
    for ticker in ("AMD", "QCOM"):
        for row, data in rows_for("US_Stock_History.xlsx", ticker):
            d = to_date(data.get("Date"))
            if not d:
                continue
            output.append({"date": d, "ticker": ticker, "close": num(data.get("Close/Last")), "high": num(data.get("High")),
                           "low": num(data.get("Low")), "open": num(data.get("Open")), "volume": num(data.get("Volume")), "row": row})
    output.sort(key=lambda x: (x["date"], x["ticker"]))
    if len({(r["ticker"], r["date"]) for r in output}) != len(output):
        raise ValueError("Duplicate ticker/date in Nasdaq history")
    return output


def rbi_data():
    output = []
    for row, data in rows_for("RBI_USD.xlsx", "USD"):
        d = to_date(data.get("DATE"))
        rate = num(data.get("RBI REFERENCE RATE"))
        if d and rate is not None and rate > 0:
            output.append({"date": d, "rate": rate, "unit": num(data.get("UNIT (FC)")), "per1": num(data.get("RATE PER 1 FC")), "row": row})
    return sorted(output, key=lambda x: x["date"])


def sbi_data():
    by_date = {}
    for row, data in rows_for("SBI_TT_BUY_USD.xlsx", "USD"):
        value = data.get("DATE")
        d = to_date(value)
        rate = num(data.get("TT BUY"))
        if not d or rate is None or rate <= 0:
            continue
        card = str(data.get("CARD TIME") or "00:00")
        timestamp = value if isinstance(value, datetime) else datetime.combine(d, time())
        item = {"date": d, "timestamp": timestamp, "card": card, "rate": rate, "row": row,
                "sell": num(data.get("TT SELL")), "bill_buy": num(data.get("BILL BUY")), "bill_sell": num(data.get("BILL SELL")),
                "travel_buy": num(data.get("FOREX TRAVEL CARD BUY")), "travel_sell": num(data.get("FOREX TRAVEL CARD SELL")),
                "cn_buy": num(data.get("CN BUY")), "cn_sell": num(data.get("CN SELL"))}
        if d not in by_date or (timestamp, row) > (by_date[d]["timestamp"], by_date[d]["row"]):
            by_date[d] = item
    return [by_date[d] for d in sorted(by_date)]


def prior_data():
    result = {}
    wb = wb_for(PREVIOUS)
    try:
        ws = wb["FA VALUATION"]
        # The source repeats the heading 'Shares' in columns C, H and U; use positions explicitly.
        for row, values in enumerate(ws.iter_rows(min_row=3, values_only=True), 3):
            ticker = values[0]
            d = to_date(values[1])
            qty = num(values[2])
            if ticker not in ISSUERS or not d or not qty:
                continue
            sale = to_date(values[6])
            key = (ticker, d, qty, sale)
            result[key] = {"price": num(values[3]), "fx": num(values[4]), "cost": num(values[5]), "row": row}
    finally:
        wb.close()
    return result


def parse_statements():
    output = []
    for name in BROKER:
        if not name.endswith(".pdf"):
            continue
        reader = PdfReader(SOURCES[name][0])
        current = None
        for page_index, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ""
            match = re.search(r"Ending Total Value \(as of (\d{1,2}/\d{1,2}/\d{2,4})\)", text)
            if match:
                current = to_date(match.group(1))
            if not current:
                continue
            for match in re.finditer(r"(?:ADVANCED MICRO DEVICES|QUALCOMM INC)\s*\((AMD|QCOM)\)\s+([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)", text):
                ticker, qty, price = match.groups()
                output.append({"file": name, "date": current, "ticker": ticker, "qty": num(qty), "price": num(price), "page": page_index})
    return sorted(output, key=lambda x: (x["ticker"], x["date"], x["page"]))


def make_lots(prior):
    lots = []
    for name in ["ByStatus_expanded_amd_holding.xlsx", "ByStatus_expanded_qualcomm_holding.xlsx"]:
        for row, data in rows_for(name, "Sellable"):
            ticker = data.get("Symbol")
            if data.get("Record Type") not in {"Grant", "Purchase"} or ticker not in ISSUERS:
                continue
            d = to_date(data.get("Date Acquired"))
            qty = num(data.get("Sellable Qty."))
            if not d or not qty:
                continue
            plan = data.get("Plan Type")
            grant = data.get("Grant Number")
            cost = first_num(data.get("Est. Cost Basis (per share):"), data.get("Purchase Date FMV"), data.get("Purchase Price"))
            cash = num(data.get("Purchase Price"))
            if cash is None and plan == "Rest. Stock":
                cash = num(data.get("Exercise Price"))
            key = (ticker, d, qty, None)
            p = prior.get(key, {})
            lots.append({"ticker": ticker, "plan": plan, "grant": str(grant or ""), "file": name, "row": row,
                         "acq": d, "qty": qty, "sale": None, "proceeds": None, "basis": cost, "cash": cash,
                         "acq_fmv": num(data.get("Purchase Date FMV")), "ordinary": None, "kind": "holding",
                         "source_cost": "ByStatus Sellable – Est. Cost Basis (per share):", "prior": p,
                         "scope": "Acquired after valuation" if d > VALUATION else "Held at valuation"})
    for name in ["Amd_G&L_Expanded.xlsx", "Qualcomm_G&L_Expanded.xlsx"]:
        for row, data in rows_for(name, "G&L_Expanded"):
            ticker = data.get("Symbol")
            if data.get("Record Type") != "Sell" or ticker not in ISSUERS:
                continue
            d = to_date(data.get("Date Acquired"))
            sale = to_date(data.get("Date Sold"))
            qty = num(data.get("Quantity"))
            if not d or not sale or not qty:
                continue
            basis = num(data.get("Adjusted Cost Basis Per Share"))
            if basis is None:
                total = num(data.get("Adjusted Cost Basis"))
                if total is not None:
                    basis = total / qty
            ordinary = num(data.get("Ordinary Income Recognized Per Share"))
            fmv = num(data.get("Purchase Date Fair Mkt. Value"))
            if not fmv and ordinary is not None:
                fmv = ordinary
            p = prior.get((ticker, d, qty, sale), {})
            scope = "Acquired after valuation" if d > VALUATION else ("Sold before valuation" if sale < VALUATION else "Held at valuation")
            lots.append({"ticker": ticker, "plan": data.get("Plan Type"), "grant": str(data.get("Grant Number") or data.get("Order Number") or ""),
                         "file": name, "row": row, "acq": d, "qty": qty, "sale": sale, "proceeds": num(data.get("Total Proceeds")),
                         "basis": basis, "cash": num(data.get("Acquisition Cost Per Share")), "acq_fmv": fmv, "ordinary": ordinary,
                         "kind": "sale", "source_cost": "G&L Sell – Adjusted Cost Basis Per Share", "prior": p, "scope": scope})
    group_order = {("AMD", "Held at valuation"): 0, ("AMD", "Sold before valuation"): 1, ("QCOM", "Held at valuation"): 2,
                   ("AMD", "Acquired after valuation"): 3}
    lots.sort(key=lambda x: (group_order.get((x["ticker"], x["scope"]), 99), x["acq"], x["grant"], x["row"]))
    for index, lot in enumerate(lots, 1):
        lot["id"] = f"{lot['ticker']}-{index:02d}"
    return lots


def calculate(lots, stocks, rbi, sbi):
    stock_map = {(row["ticker"], row["date"]): row for row in stocks}
    fx = latest(rbi, VALUATION)
    if not fx:
        raise ValueError("No RBI USD reference rate on or before the FADS valuation date")
    for lot in lots:
        lot["stock_date"] = VALUATION if lot["scope"] == "Held at valuation" else (lot["sale"] if lot["scope"] == "Sold before valuation" else lot["acq"])
        stock = stock_map.get((lot["ticker"], lot["stock_date"]))
        lot["stock"] = stock
        lot["average"] = (stock["low"] + stock["high"]) / 2 if stock and stock["low"] is not None and stock["high"] is not None else None
        lot["held"] = lot["qty"] if lot["scope"] == "Held at valuation" else 0
        lot["sold_before"] = lot["qty"] if lot["scope"] == "Sold before valuation" else 0
        lot["sale_per_share"] = lot["proceeds"] / lot["qty"] if lot["proceeds"] is not None and lot["qty"] else None
        lot["basis_total"] = lot["basis"] * lot["qty"] if lot["basis"] is not None else None
        lot["acq_fx_target"] = month_end(lot["acq"])
        lot["sale_fx_target"] = month_end(lot["sale"])
        lot["acq_fx"] = latest(sbi, lot["acq_fx_target"])
        lot["sale_fx"] = latest(sbi, lot["sale_fx_target"])
        if lot["scope"] == "Acquired after valuation":
            lot["cost_inr"] = lot["vii_usd"] = lot["vii_inr"] = lot["fmv"] = lot["asset"] = None
        else:
            lot["cost_inr"] = lot["basis_total"] * fx["rate"] if lot["basis_total"] is not None else None
            lot["vii_usd"] = (lot["average"] * lot["qty"] if lot["scope"] == "Held at valuation" and lot["average"] is not None else
                               (lot["proceeds"] if lot["scope"] == "Sold before valuation" else None))
            lot["vii_inr"] = lot["vii_usd"] * fx["rate"] if lot["vii_usd"] is not None else None
            lot["fmv"] = max(lot["cost_inr"], lot["vii_inr"]) if lot["cost_inr"] is not None and lot["vii_inr"] is not None else None
            lot["asset"] = lot["fmv"]
        lot["historical_selected"] = lot["basis_total"] * lot["acq_fx"]["rate"] if lot["basis_total"] is not None and lot["acq_fx"] else None
        lot["historical_sale"] = lot["proceeds"] * lot["sale_fx"]["rate"] if lot["proceeds"] is not None and lot["sale_fx"] else None
    return fx


def group_values(lots):
    result = {}
    for group, ticker, scope, _ in GROUPS:
        selected = [lot for lot in lots if lot["ticker"] == ticker and lot["scope"] == scope]
        if not selected:
            raise ValueError(f"No source lots for group {group}")
        dates = sorted({lot["acq"] for lot in selected})
        years = sorted({fy(d) for d in dates})
        fx_dates = sorted({lot["acq_fx"]["date"] for lot in selected if lot["acq_fx"]})
        def total(key):
            return sum(lot[key] for lot in selected if lot.get(key) is not None)
        result[group] = {"lots": selected, "dates": dates, "years": years, "fx_dates": fx_dates, "qty": total("qty"),
                         "cost": total("cost_inr"), "vii": total("vii_inr"), "fmv": total("fmv"), "asset": total("asset"),
                         "prior": sum(lot["prior"].get("cost", 0) for lot in selected if lot["prior"].get("cost") is not None),
                         "sale": total("proceeds") if scope == "Sold before valuation" else 0,
                         "basis": total("basis_total")}
    return result


def fmt_date(value):
    return value.strftime("%d-%b-%Y") if value else ""


def date_list(values):
    return "; ".join(fmt_date(value) for value in values)


def ref(sheet, col, first, last=None):
    last = first if last is None else last
    return f"'{sheet}'!${col}${first}:${col}${last}"


def sum_lot(column, first, last):
    return f"SUM({ref('Lot Working', column, first, last)})"


def quote_formula(lot_row, column, stock_end):
    date_ref = f"O{lot_row}"
    ticker_ref = f"B{lot_row}"
    conditions = f"'Stock Prices'!$A$7:$A${stock_end},{date_ref},'Stock Prices'!$B$7:$B${stock_end},{ticker_ref}"
    return f'=IF(OR({date_ref}="",{ticker_ref}=""),"",IF(COUNTIFS({conditions})=0,"",SUMIFS(\'Stock Prices\'!${column}$7:${column}${stock_end},{conditions})))'


def historical_formula(target, column, end):
    return f'=IF({target}="","",IFERROR(LOOKUP({target},\'SBI USD\'!$A$7:$A${end},\'SBI USD\'!${column}$7:${column}${end}),""))'


def fy_formula(cell):
    return f'=IF({cell}="","",IF(MONTH({cell})>=4,YEAR({cell})&"-"&RIGHT(YEAR({cell})+1,2),YEAR({cell})-1&"-"&RIGHT(YEAR({cell}),2)))'


def write_cell(ws, row, col, value, style):
    if value is None:
        ws.write_blank(row, col, None, style)
    elif isinstance(value, datetime):
        ws.write_datetime(row, col, value, style)
    elif isinstance(value, date):
        ws.write_datetime(row, col, datetime.combine(value, time()), style)
    elif isinstance(value, (int, float)):
        ws.write_number(row, col, value, style)
    else:
        ws.write_string(row, col, str(value), style)


def formula(ws, row, col, text, style, value=None):
    if isinstance(value, date) and not isinstance(value, datetime):
        value = (value - date(1899, 12, 30)).days
    if value is None:
        value = ""
    ws.write_formula(row, col, text, style, value)


def formats(wb):
    result = {}
    def add(name, properties):
        result[name] = wb.add_format(properties)
    base = {"font_name": "Calibri", "font_size": 11, "font_color": PALETTE["navy"], "valign": "vcenter"}
    add("title", {**base, "font_size": 23, "bold": True, "font_color": PALETTE["white"], "bg_color": PALETTE["navy"]})
    add("subtitle", {**base, "font_size": 11, "font_color": PALETTE["white"], "bg_color": PALETTE["teal_dark"]})
    add("note", {**base, "font_size": 10, "text_wrap": True, "font_color": PALETTE["gray"], "bg_color": PALETTE["stripe"]})
    add("section", {**base, "bold": True, "font_color": PALETTE["white"], "bg_color": PALETTE["teal"]})
    add("header", {**base, "bold": True, "text_wrap": True, "font_color": PALETTE["white"], "bg_color": PALETTE["navy"], "border": 1, "border_color": PALETTE["white"]})
    add("header_calc", {**base, "bold": True, "text_wrap": True, "font_color": PALETTE["white"], "bg_color": PALETTE["teal_dark"], "border": 1, "border_color": PALETTE["white"]})
    add("kpi", {**base, "bold": True, "font_size": 12, "bg_color": PALETTE["light"], "font_color": PALETTE["teal_dark"], "border": 1, "border_color": PALETTE["line"]})
    add("kpi_money", {**base, "bold": True, "font_size": 12, "bg_color": PALETTE["green"], "font_color": PALETTE["green_text"], "border": 1, "border_color": PALETTE["line"], "num_format": '"₹" #,##0.00;[Red]("₹" #,##0.00);"₹" 0.00'})
    add("total", {**base, "bold": True, "bg_color": PALETTE["navy"], "font_color": PALETTE["white"], "top": 2, "top_color": PALETTE["teal"]})
    add("total_money", {**base, "bold": True, "bg_color": PALETTE["navy"], "font_color": PALETTE["white"], "top": 2, "top_color": PALETTE["teal"], "num_format": '"₹" #,##0.00;[Red]("₹" #,##0.00);"₹" 0.00'})
    add("total_qty", {**base, "bold": True, "bg_color": PALETTE["navy"], "font_color": PALETTE["white"], "top": 2, "top_color": PALETTE["teal"], "num_format": "#,##0.000"})
    add("total_usd", {**base, "bold": True, "bg_color": PALETTE["navy"], "font_color": PALETTE["white"], "top": 2, "top_color": PALETTE["teal"], "num_format": '"$" #,##0.000000;[Red]("$" #,##0.000000);"$" 0.000000'})
    add("link", {**base, "font_color": PALETTE["blue_text"], "underline": 1, "text_wrap": True})
    for variant, color, text_color in (("text", PALETTE["white"], PALETTE["navy"]), ("stripe", PALETTE["stripe"], PALETTE["navy"]),
                                       ("input", PALETTE["blue"], PALETTE["blue_text"]), ("calc", PALETTE["green"], PALETTE["green_text"]),
                                       ("warn", PALETTE["amber"], PALETTE["amber_text"])):
        for kind, extra in {"text": {}, "wrap": {"text_wrap": True}, "date": {"num_format": "dd-mmm-yyyy"},
                            "datetime": {"num_format": "dd-mmm-yyyy hh:mm"}, "qty": {"num_format": "#,##0.000"},
                            "money": {"num_format": '"₹" #,##0.00;[Red]("₹" #,##0.00);"₹" 0.00'},
                            "usd": {"num_format": '"$" #,##0.000000;[Red]("$" #,##0.000000);"$" 0.000000'},
                            "rate": {"num_format": "0.0000"}, "int": {"num_format": "#,##0"}}.items():
            add(f"{variant}_{kind}", {**base, "bg_color": color, "font_color": text_color, "bottom": 1, "bottom_color": PALETTE["line"], **extra})
    return result


def setup_sheet(ws, title, subtitle, widths, f, sections=None, freeze=(6, 3), zoom=85):
    ws.hide_gridlines(2)
    ws.set_zoom(zoom)
    ws.freeze_panes(*freeze)
    ws.set_default_row(22)
    for index, width in enumerate(widths):
        ws.set_column(index, index, width)
    last = max(len(widths) - 1, 1)
    ws.merge_range(0, 0, 0, last, title, f["title"])
    ws.set_row(0, 39)
    ws.merge_range(1, 0, 1, last, subtitle, f["subtitle"])
    ws.set_row(1, 27)
    if sections:
        for start, end, text in sections:
            if start == end:
                ws.write(4, start, text, f["section"])
            else:
                ws.merge_range(4, start, 4, end, text, f["section"])
    ws.set_row(4, 25)
    ws.set_row(5, 68)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(0, 5)
    ws.set_margins(0.3, 0.3, 0.4, 0.4)
    ws.set_header("&L&BFADS 2026 | Form 1 stock working paper&R&DSOURCE DATA INCLUDED")
    ws.set_footer("&LInternal working paper – not an electronic filing&C&P of &N&R31-Mar-2026")


def header(ws, headers, f, calculated=()):
    for col, value in enumerate(headers):
        ws.write(5, col, value, f["header_calc"] if col in calculated else f["header"])


def style(f, variant, kind):
    return f[f"{variant}_{kind}"]


def table(ws, headers, data_start, data_end, name):
    ws.add_table(5, 0, data_end, len(headers) - 1, {"name": name, "style": None, "columns": [{"header": h} for h in headers], "autofilter": True})


def validation(ws, first, last, col, source, prompt):
    ws.data_validation(first, col, last, col, {"validate": "list", "source": source, "ignore_blank": True,
        "input_title": "Select or confirm", "input_message": prompt, "error_title": "Choose a listed value", "error_message": "Select a value from the list or leave blank for review.", "error_type": "stop"})


def build_report(output):
    ensure_sources()
    prior = prior_data()
    lots = make_lots(prior)
    stocks = stock_data()
    rbi = rbi_data()
    sbi = sbi_data()
    statements = parse_statements()
    fx = calculate(lots, stocks, rbi, sbi)
    groups = group_values(lots)
    stock_end = 6 + len(stocks)
    rbi_end = 6 + len(rbi)
    sbi_end = 6 + len(sbi)
    lot_rows = {lot["id"]: 7 + index for index, lot in enumerate(lots)}
    group_ranges = {group: (lot_rows[data["lots"][0]["id"]], lot_rows[data["lots"][-1]["id"]]) for group, data in groups.items()}
    wb = xlsxwriter.Workbook(output)
    wb.set_properties({"title": "FADS 2026 – Form 1 stock declaration working paper", "subject": "Rule 5 / Annexure A5 – quoted shares and securities", "author": "FADS 2026 stock working paper", "comments": "Prepared from supplied broker, prior workbook and market data; not an electronic filing."})
    wb.set_calc_mode("auto")
    f = formats(wb)
    names = ["Form 1 Stocks", "Lot Working", "Reconciliation", "Stock Prices", "RBI USD", "SBI USD", "Statements", "Source Index", "Guide", "Settings", "Lists"]
    sheets = {name: wb.add_worksheet(name) for name in names}
    for name, ws in sheets.items():
        ws.set_tab_color(PALETTE["teal"] if name in {"Form 1 Stocks", "Lot Working"} else (PALETTE["navy"] if name in {"Guide", "Settings"} else PALETTE["gray"]))
    sheets["Lists"].hide()
    sheets["Form 1 Stocks"].activate()

    # Settings and lists are written first so formulas and cached values are independent of tab order.
    settings = sheets["Settings"]
    setup_sheet(settings, "Settings | FADS 2026 fixed valuation inputs", "Fixed statutory date and official RBI fallback. The historical SBI columns are separate and are not used for FADS conversion.", [42, 30, 32, 24, 55], f, [(0, 4, "VALUATION • CURRENCY • SOURCE")], freeze=(6, 1), zoom=95)
    settings.write(5, 0, "Setting", f["header"]); settings.write(5, 1, "Value", f["header_calc"]); settings.merge_range(5, 2, 5, 4, "Explanation / source", f["header"])
    settings_rows = [
        ("Valuation date (fixed)", VALUATION, "Rule 2(1)(e): 31 March 2026; not 31 December 2025."),
        ("RBI reference rate date used", fx["date"], "No RBI reference rate was published on 31 March 2026; last preceding publication is 30 March 2026 (Supplementary FAQ Q55)."),
        ("RBI USD/INR reference rate", fx["rate"], "Use ₹94.6543 per USD for FADS conversion; not SBI TT BUY and not historical acquisition FX."),
        ("FX date basis", "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", "31 March 2026 target; 30 March 2026 actual publication date."),
        ("Stock price method", "Average of low and high", "Rule 3(1)(c)(i)(II): not closing price and not a calendar-year peak."),
        ("Currency", "USD", "Both tickers are quoted in USD; Form 1 monetary values are INR."),
        ("Country / exchange", "United States of America / NASDAQ", "Both issuers are quoted on NASDAQ; confirm market status for filing if required."),
        ("Cost basis policy (editable at lot level)", "Broker-reported basis", "G&L adjusted basis for sold lots; ByStatus estimated basis for open lots. Cash price, acquisition FMV and prior workbook are separately visible."),
    ]
    for index, (label, value, note) in enumerate(settings_rows, 6):
        variant = "stripe" if index % 2 else "text"
        kind = "date" if isinstance(value, date) else ("rate" if label == "RBI USD/INR reference rate" else "text")
        if index == 7:
            formula(settings, index, 1, f'=IFERROR(LOOKUP(B7,\'RBI USD\'!$A$7:$A${rbi_end},\'RBI USD\'!$A$7:$A${rbi_end}),"")', style(f, "calc", kind), value)
        elif index == 8:
            formula(settings, index, 1, f'=IFERROR(LOOKUP(B7,\'RBI USD\'!$A$7:$A${rbi_end},\'RBI USD\'!$B$7:$B${rbi_end}),"")', style(f, "calc", kind), value)
        elif index == 9:
            formula(settings, index, 1, '=IF(B8=B7,"Exact RBI reference date","Last published RBI reference on or before valuation date")', style(f, "calc", "wrap"), value)
        else:
            write_cell(settings, index, 1, value, style(f, variant, kind))
        write_cell(settings, index, 0, label, style(f, variant, "wrap"))
        settings.merge_range(index, 2, index, 4, note, style(f, variant, "wrap"))
        settings.set_row(index, 38 if index in (7, 8, 13) else 30)
    for index, (label, url) in enumerate((("CBDT Notification 114/2026 – Rules and Form 1", RULE_URL), ("CBDT Supplementary FAQs – Q55, Q73, Q93", FAQ_URL), ("RBI reference rate archive", RBI_URL)), 16):
        settings.write(index, 0, label, f["link"]); settings.merge_range(index, 1, index, 4, url, f["link"]); settings.write_url(index, 1, url, f["link"], url)

    lists = sheets["Lists"]
    lists.write_row(0, 0, ["Residential status", "Security type", "Country", "Stock / ticker"])
    for row, value in enumerate(["Resident", "Non-Resident", "Resident but Not Ordinarily Resident (RNOR)"], 1):
        lists.write(row, 0, value)
    for row, value in enumerate(["Equity shares", "Preference shares", "Debentures", "Bonds", "Mutual fund units", "Other securities"], 1):
        lists.write(row, 1, value)
    for row, value in enumerate([COUNTRY, "India", "United Kingdom", "Canada", "Germany", "Australia", "Singapore", "Japan", "Hong Kong", "Other"], 1):
        lists.write(row, 2, value)
    for row, value in enumerate(["AMD", "QCOM"], 1):
        lists.write(row, 3, value)
    wb.define_name("ResidentialStatus", "='Lists'!$A$2:$A$4")
    wb.define_name("SecurityType", "='Lists'!$B$2:$B$7")
    wb.define_name("MarketCountry", "='Lists'!$C$2:$C$11")
    wb.define_name("StockTicker", "='Lists'!$D$2:$D$3")

    # Raw market data in the workbook (full Nasdaq ticker history; latest SBI card per date).
    stock_ws = sheets["Stock Prices"]
    stock_headers = ["Date", "Stock / ticker", "Close/Last (USD)", "High (USD)", "Low (USD)", "Open (USD)", "Volume", "Source", "Source row", "Exchange", "Country"]
    setup_sheet(stock_ws, "Stock Prices | Nasdaq daily history", "AMD and QCOM only; full supplied Nasdaq history. The FADS quote is the average of High and Low on the selected stock date, not Close/Last.", [18, 15, 19, 18, 18, 18, 18, 32, 12, 17, 27], f, [(0, 6, "DAILY MARKET DATA"), (7, 10, "PROVENANCE")], freeze=(6, 2), zoom=90)
    header(stock_ws, stock_headers, f)
    for index, row in enumerate(stocks, 6):
        variant = "stripe" if index % 2 else "text"
        values = [row["date"], row["ticker"], row["close"], row["high"], row["low"], row["open"], row["volume"], "US_Stock_History.xlsx", row["row"], EXCHANGE, COUNTRY]
        kinds = ["date", "text", "usd", "usd", "usd", "usd", "int", "text", "int", "text", "text"]
        for col, (value, kind) in enumerate(zip(values, kinds)):
            write_cell(stock_ws, index, col, value, style(f, variant, kind))
    stock_ws.autofilter(5, 0, stock_end - 1, len(stock_headers) - 1)
    stock_ws.conditional_format(6, 0, stock_end - 1, 1, {"type": "formula", "criteria": "=$A7=Settings!$B$7", "format": f["calc_date"]})

    rbi_ws = sheets["RBI USD"]
    rbi_headers = ["Date", "RBI reference (INR/USD)", "Unit (FC)", "Rate per 1 FC", "Source", "Source row"]
    setup_sheet(rbi_ws, "RBI USD | reference-rate history", "Full supplied RBI/FBIL USD series. The FADS conversion uses the last published date on or before 31 March 2026: 30 March 2026 (₹94.6543).", [19, 28, 16, 22, 26, 13], f, [(0, 3, "RBI / FBIL REFERENCE • NOT SBI"), (4, 5, "PROVENANCE")], freeze=(6, 1), zoom=95)
    header(rbi_ws, rbi_headers, f)
    for index, row in enumerate(rbi, 6):
        variant = "stripe" if index % 2 else "text"
        values = [row["date"], row["rate"], row["unit"], row["per1"], "RBI_USD.xlsx", row["row"]]
        kinds = ["date", "rate", "int", "rate", "text", "int"]
        for col, (value, kind) in enumerate(zip(values, kinds)):
            write_cell(rbi_ws, index, col, value, style(f, variant, kind))
    rbi_ws.autofilter(5, 0, rbi_end - 1, len(rbi_headers) - 1)
    rbi_ws.conditional_format(6, 0, rbi_end - 1, 1, {"type": "formula", "criteria": "=$A7=Settings!$B$8", "format": f["calc_date"]})

    sbi_ws = sheets["SBI USD"]
    sbi_headers = ["Date", "Card time (latest)", "TT BUY (INR/USD)", "TT SELL", "BILL BUY", "BILL SELL", "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL", "Source", "Source row", "Card timestamp (source)"]
    setup_sheet(sbi_ws, "SBI USD | historical TT BUY", "One latest positive TT BUY card per date for historical acquisition/sale reference. The copied SBI workbook retains all intraday revisions. Not the FADS conversion rate.", [19, 19, 23, 18, 18, 18, 23, 23, 18, 18, 29, 13, 25], f, [(0, 9, "HISTORICAL SBI TT BUY • REFERENCE ONLY"), (10, 12, "PROVENANCE")], freeze=(6, 2), zoom=90)
    header(sbi_ws, sbi_headers, f)
    for index, row in enumerate(sbi, 6):
        variant = "stripe" if index % 2 else "text"
        values = [row["date"], row["card"], row["rate"], row["sell"], row["bill_buy"], row["bill_sell"], row["travel_buy"], row["travel_sell"], row["cn_buy"], row["cn_sell"], "SBI_TT_BUY_USD.xlsx", row["row"], row["timestamp"]]
        kinds = ["date", "text", "rate", "rate", "rate", "rate", "rate", "rate", "rate", "rate", "text", "int", "datetime"]
        for col, (value, kind) in enumerate(zip(values, kinds)):
            write_cell(sbi_ws, index, col, value, style(f, variant, kind))
    sbi_ws.autofilter(5, 0, sbi_end - 1, len(sbi_headers) - 1)

    # Lot-level calculations and source dates.
    lot_ws = sheets["Lot Working"]
    lot_widths = [15, 14, 17, 23, 45, 27, 20, 18, 32, 19, 18, 19, 20, 20, 20, 18, 18, 19, 22, 24, 23, 25, 24, 25, 25, 25, 28, 25, 24, 25, 25, 25, 27, 23, 23, 28, 25, 22, 25, 23, 28, 29, 28, 25, 23, 28, 34, 38, 50, 54, 28, 29, 40]
    setup_sheet(lot_ws, "Lot Working | stock and FX date audit", "20 in-scope lots plus 1 post-cutoff acquisition shown separately. Blue cells are editable; green cells calculate. Source quantities are not reduced to RSU net shares.", lot_widths, f, [(0, 8, "LOT ID / ACQUISITION / RESIDENCY"), (9, 20, "QUANTITY / SALE / STOCK DATES"), (21, 32, "COST / RULE 3 / ASSET VALUE"), (33, 45, "RBI / SBI / HISTORICAL DATES"), (46, 52, "EVIDENCE / OPTIONAL ADJUSTMENT")], freeze=(6, 3), zoom=75)
    header(lot_ws, LOT_HEADERS, f, calculated={10, 11, 13, 14, 15, 16, 17, 18, 20, 22, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 41, 42, 43, 44, 45, 51, 52})
    for index, lot in enumerate(lots, 6):
        r = index + 1
        variant = "stripe" if index % 2 else "text"
        lot_ws.set_row(index, 49)
        for col in range(len(LOT_HEADERS)):
            write_cell(lot_ws, index, col, None, style(f, variant, "text"))
        text = lambda col, value, v=variant: write_cell(lot_ws, index, col, value, style(f, v, "wrap" if col in (4, 48, 49, 52) else "text"))
        val = lambda col, value, kind="usd", v=variant: write_cell(lot_ws, index, col, value, style(f, v, kind))
        calc = lambda col, expression, value=None, kind="money": formula(lot_ws, index, col, expression, style(f, "calc", kind), value)
        text(0, lot["id"]); text(1, lot["ticker"]); text(2, lot["plan"]); text(3, lot["grant"]); text(4, f'{lot["file"]} • {"Sellable" if lot["kind"] == "holding" else "G&L_Expanded"} row {lot["row"]}')
        text(5, lot["scope"]); val(6, lot["acq"], "date")
        formula(lot_ws, index, 7, fy_formula(f"G{r}"), style(f, "calc", "text"), fy(lot["acq"]))
        write_cell(lot_ws, index, 8, None, style(f, "input", "wrap"))
        val(9, lot["qty"], "qty")
        calc(10, f'=IF(F{r}="Held at valuation",J{r},0)', lot["held"], "qty")
        calc(11, f'=IF(F{r}="Sold before valuation",J{r},0)', lot["sold_before"], "qty")
        val(12, lot["sale"], "date")
        calc(13, '=Settings!$B$7', VALUATION, "date")
        calc(14, f'=IF(F{r}="Held at valuation",Settings!$B$7,IF(F{r}="Sold before valuation",M{r},IF(F{r}="Acquired after valuation",G{r},"")))', lot["stock_date"], "date")
        for col, key, stock_col in ((15, "low", "E"), (16, "high", "D"), (17, "close", "C")):
            calc(col, quote_formula(r, stock_col, stock_end), lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(18, f'=IF(COUNT(P{r}:Q{r})=2,AVERAGE(P{r}:Q{r}),"")', lot["average"], "usd")
        val(19, lot["proceeds"], "usd")
        calc(20, f'=IF(AND(ISNUMBER(T{r}),J{r}>0),T{r}/J{r},"")', lot["sale_per_share"], "usd")
        val(21, lot["basis"], "usd")
        calc(22, f'=IF(COUNT(J{r},V{r})=2,J{r}*V{r},"")', lot["basis_total"], "usd")
        val(23, lot["acq_fmv"], "usd")
        val(24, lot["cash"], "usd"); val(25, lot["ordinary"], "usd")
        formula(lot_ws, index, 26, f'=IF(ISNUMBER(V{r}),V{r},"")', style(f, "input", "usd"), lot["basis"])
        calc(27, f'=IF(COUNT(J{r},AA{r})=2,J{r}*AA{r},"")', lot["basis_total"], "usd")
        calc(28, f'=IF(OR(F{r}="Held at valuation",F{r}="Sold before valuation"),IF(COUNT(AB{r},Settings!$B$9)=2,AB{r}*Settings!$B$9,""),"")', lot["cost_inr"])
        calc(29, f'=IF(F{r}="Held at valuation",IF(COUNT(J{r},S{r})=2,J{r}*S{r},""),IF(F{r}="Sold before valuation",IF(ISNUMBER(T{r}),T{r},""),""))', lot["vii_usd"], "usd")
        calc(30, f'=IF(ISNUMBER(AD{r}),AD{r}*Settings!$B$9,"")', lot["vii_inr"])
        calc(31, f'=IF(COUNT(AC{r},AE{r})=2,MAX(AC{r},AE{r}),"")', lot["fmv"] if lot["scope"] != "Acquired after valuation" else None)
        calc(32, f'=IF(COUNT(AC{r},AE{r},AF{r})=3,MAX(AC{r},AE{r},AF{r}),"")', lot["asset"])
        calc(33, '=Settings!$B$9', fx["rate"], "rate")
        calc(34, '=Settings!$B$8', fx["date"], "date")
        calc(35, f'=IF(ISNUMBER(G{r}),EOMONTH(G{r},-1),"")', lot["acq_fx_target"], "date")
        calc(36, historical_formula(f"AJ{r}", "A", sbi_end), lot["acq_fx"]["date"] if lot["acq_fx"] else None, "date")
        calc(37, historical_formula(f"AJ{r}", "C", sbi_end), lot["acq_fx"]["rate"] if lot["acq_fx"] else None, "rate")
        val(38, lot["prior"].get("price"), "usd"); val(39, lot["prior"].get("fx"), "rate"); val(40, lot["prior"].get("cost"), "money")
        calc(41, f'=IF(COUNT(AB{r},AL{r})=2,AB{r}*AL{r},"")', lot["historical_selected"])
        calc(42, f'=IF(ISNUMBER(M{r}),EOMONTH(M{r},-1),"")', lot["sale_fx_target"], "date")
        calc(43, historical_formula(f"AQ{r}", "A", sbi_end), lot["sale_fx"]["date"] if lot["sale_fx"] else None, "date")
        calc(44, historical_formula(f"AQ{r}", "C", sbi_end), lot["sale_fx"]["rate"] if lot["sale_fx"] else None, "rate")
        calc(45, f'=IF(COUNT(T{r},AS{r})=2,T{r}*AS{r},"")', lot["historical_sale"])
        text(46, f'Nasdaq {lot["ticker"]} / US_Stock_History.xlsx row {lot["stock"]["row"]}' if lot["stock"] else "No exact quote in supplied Nasdaq feed")
        text(47, f'RBI_USD.xlsx row {fx["row"]}; SBI_TT_BUY_USD.xlsx row {lot["acq_fx"]["row"]}' if lot["acq_fx"] else f'RBI_USD.xlsx row {fx["row"]}; SBI source missing')
        note = lot["source_cost"]
        if lot["plan"] == "ESPP":
            note += "; ESPP: compare broker basis with cash price and acquisition FMV"
        if lot["plan"] == "Rest. Stock" and lot["kind"] == "holding":
            note += "; Sellable Qty. used (statement control); do not replace with Net Shares"
        text(48, note)
        method = "Rule 3(1)(c)(i): held; quoted average low/high on valuation date" if lot["scope"] == "Held at valuation" else ("Rule 3(2): transferred before valuation; higher of cost and actual sale proceeds" if lot["scope"] == "Sold before valuation" else "Excluded: acquired after valuation; shown for audit only")
        if lot["scope"] == "Held at valuation" and lot["sale"]:
            method += "; sale after cutoff, still held at valuation"
        text(49, method)
        write_cell(lot_ws, index, 50, None, style(f, "input", "usd"))
        calc(51, f'=IF(ISNUMBER(AG{r}),IF(ISNUMBER(AY{r}),MAX(0,AG{r}-AY{r}*Settings!$B$9),AG{r}),"")', lot["asset"])
        status = "EXCLUDED – acquired after valuation" if lot["scope"] == "Acquired after valuation" else ("REVIEW – residential status / cost basis" if lot["plan"] == "ESPP" else "REVIEW – residential status")
        formula(lot_ws, index, 52, f'=IF(F{r}="Acquired after valuation","EXCLUDED – acquired after valuation",IF(I{r}="",IF(C{r}="ESPP","REVIEW – residential status / cost basis","REVIEW – residential status"),IF(C{r}="ESPP","REVIEW – cost basis","Review eligibility / source")))', style(f, "warn", "wrap"), status)
    validation(lot_ws, 6, 5 + len(lots), 8, "=ResidentialStatus", "Confirm the status for this acquisition year; not inferred from addresses or dates.")
    lot_ws.data_validation(6, 26, 5 + len(lots), 26, {"validate": "decimal", "criteria": ">=", "value": 0, "ignore_blank": True, "input_title": "Cost basis override", "input_message": "Default = broker basis. Enter a supported USD/share cost to override; alternatives are visible to the left.", "error_title": "Non-negative cost required", "error_message": "Enter a non-negative USD/share cost or leave blank.", "error_type": "stop"})
    lot_ws.data_validation(6, 50, 5 + len(lots), 50, {"validate": "decimal", "criteria": ">=", "value": 0, "ignore_blank": True, "input_title": "Rule 3(3) reinvestment", "input_message": "Only enter USD proceeds actually reinvested in a new asset; no default is assumed.", "error_title": "Non-negative amount required", "error_message": "Enter a non-negative USD amount or leave blank.", "error_type": "stop"})
    lot_ws.autofilter(5, 0, 5 + len(lots), len(LOT_HEADERS) - 1)
    lot_ws.conditional_format(6, 8, 5 + len(lots), 8, {"type": "blanks", "format": f["warn_text"]})

    # Form 1 grouped entry sheet (current holdings + separately identified pre-cutoff transfer).
    main = sheets["Form 1 Stocks"]
    main_widths = [17, 39, 33, 20, 23, 29, 29, 29, 26, 45, 36, 40, 29, 22, 27, 35, 16, 21, 34, 19, 19, 25, 25, 24, 25, 27, 40, 43, 34, 30, 34, 48, 24, 27, 30, 33, 34, 58, 39, 58]
    setup_sheet(main, "FADS 2026 | Form No. 1 • Stock declaration", "Declaration Under Rule 5 Of The Foreign Assets Of Small Taxpayers–Disclosure Scheme Rules, 2026 | Annexure A5(a) – quoted shares and securities", main_widths, f, [(0, 7, "FORM 1 • IDENTITY / HOLDING"), (8, 15, "FORM 1 • VALUATION / RULE 3"), (16, 39, "AUDIT • STOCK, EXCHANGE & SOURCE DATES")], freeze=(6, 3), zoom=75)
    header(main, MAIN_HEADERS, f, calculated={8, 12, 14, 15, 17, 19, 20, 21, 22, 23, 24, 25, 26, 28, 29, 30, 33, 34, 35, 38})
    main.merge_range(2, 0, 2, 3, "VALUATION DATE  |  31-Mar-2026", f["kpi"])
    main.merge_range(2, 4, 2, 7, "RBI USD/INR  |  ₹94.6543 • 30-Mar-2026", f["kpi"])
    main.merge_range(2, 8, 2, 11, "HELD AT CUTOFF  |  AMD 669 + QCOM 152 = 821 shares", f["kpi"])
    main.merge_range(2, 12, 2, 15, "", f["kpi"])
    total_asset = sum(group["asset"] for group in groups.values())
    formula(main, 2, 12, '="WORKING TOTAL  |  ₹"&TEXT(P12,"#,##0.00")', f["kpi"], f"WORKING TOTAL  |  ₹{total_asset:,.2f}")
    main.set_row(2, 29)
    main.merge_range(3, 0, 3, 15, "Blue = editable / missing confirmation • Green = formulas • Amber = review • Quoted value = average of low and high, not close • Rule 3(2) applies to AMD 41 sold before cutoff", f["note"])
    main.set_row(3, 28)
    for index, (group, ticker, scope, label) in enumerate(GROUPS, 6):
        r = index + 1
        data = groups[group]
        first, last = group_ranges[group]
        selected = data["lots"]
        lot = selected[0]
        variant = "stripe" if index % 2 else "text"
        main.set_row(index, 95 if len(data["dates"]) > 5 else 65)
        for col in range(len(MAIN_HEADERS)):
            write_cell(main, index, col, None, style(f, variant, "text"))
        val = lambda col, value, kind="text": write_cell(main, index, col, value, style(f, variant, kind))
        calc = lambda col, expression, value=None, kind="money": formula(main, index, col, expression, style(f, "calc", kind), value)
        val(0, group); val(1, f'{ticker} common stock – {"held at valuation" if scope == "Held at valuation" else "transferred before valuation"}', "wrap"); val(2, ISSUERS[ticker])
        calc(3, f'={sum_lot("J", first, last)}', data["qty"], "qty")
        write_cell(main, index, 4, "Equity shares", style(f, "input", "text"))
        val(5, EXCHANGE); write_cell(main, index, 6, COUNTRY, style(f, "input", "text")); val(7, HOLDER)
        calc(8, f'={sum_lot("AC", first, last)}', data["cost"])
        val(9, date_list(data["dates"]), "wrap")
        min_formula = f'MIN({ref("Lot Working", "G", first, last)})'
        formula(main, index, 10, f'=IF({min_formula}=0,"",IF(MONTH({min_formula})>=4,YEAR({min_formula})&"-"&RIGHT(YEAR({min_formula})+1,2),YEAR({min_formula})-1&"-"&RIGHT(YEAR({min_formula}),2)))', style(f, "calc", "text"), fy(data["dates"][0]))
        write_cell(main, index, 11, None, style(f, "input", "wrap"))
        calc(12, f'={sum_lot("AE", first, last)}', data["vii"])
        calc(13, '=Settings!$B$7', VALUATION, "date")
        calc(14, f'={sum_lot("AF", first, last)}', data["fmv"])
        calc(15, f'=IF(COUNT(I{r},M{r},O{r})=3,MAX(I{r},M{r},O{r}),"")', max(data["cost"], data["vii"], data["fmv"]))
        val(16, ticker)
        calc(17, f"='Lot Working'!O{first}", lot["stock_date"], "date")
        val(18, "Valuation date – exact Nasdaq quote" if scope == "Held at valuation" else "Sale date – historical quote; vii uses actual sale proceeds", "wrap")
        for col, lot_col, key in ((19, "P", "low"), (20, "Q", "high"), (21, "R", "close")):
            calc(col, f"='Lot Working'!{lot_col}{first}", lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(22, f'=IF(A{r}="AMD-S",IF(D{r}>0,AH{r}/D{r},""),IF(COUNT(T{r}:U{r})=2,AVERAGE(T{r}:U{r}),""))', lot["sale_per_share"] if scope == "Sold before valuation" else lot["average"], "usd")
        calc(23, '=Settings!$B$8', fx["date"], "date")
        calc(24, '=Settings!$B$9', fx["rate"], "rate")
        calc(25, '=Settings!$B$7', VALUATION, "date")
        calc(26, '=Settings!$B$10', "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", "wrap")
        val(27, "Broker basis: G&L adjusted / ByStatus estimated; lot overrides available", "wrap")
        calc(28, f'=IF(COUNT(I{r},M{r})=2,MAX(I{r},M{r}),"")', max(data["cost"], data["vii"]))
        calc(29, f'=IF(COUNT(O{r},AC{r})=2,O{r}-AC{r},"")', data["fmv"] - max(data["cost"], data["vii"]))
        calc(30, f'={sum_lot("AO", first, last)}', data["prior"])
        val(31, date_list(data["fx_dates"]), "wrap")
        if scope == "Sold before valuation":
            val(32, lot["sale"], "date")
            calc(33, f'={sum_lot("T", first, last)}', data["sale"], "usd")
        calc(34, f'={sum_lot("AY", first, last)}', 0, "usd")
        calc(35, f'={sum_lot("AZ", first, last)}', data["asset"])
        val(36, "; ".join(data["years"]), "wrap")
        val(37, "Held at 31-Mar-2026; current holdings grouped by issuer. QCOM 75 sold 13-May-2026 are still held at cutoff." if ticker == "QCOM" else ("Held at 31-Mar-2026; 669 shares reconciled to statement. 16 acquired 08-May-2026 are excluded." if scope == "Held at valuation" else "Rule 3(2): 41 AMD shares sold 13-Aug-2025; sale proceeds 13-Aug-2025; wire-out 14-Aug-2025 destination unknown."), "wrap")
        formula(main, index, 38, f'=IF(L{r}="","REVIEW – residential status missing","Review cost basis / eligibility")', style(f, "warn", "wrap"), "REVIEW – residential status missing")
        files = sorted({lot["file"] for lot in selected})
        val(39, "; ".join(files) + "; Nasdaq US_Stock_History.xlsx; RBI_USD.xlsx", "wrap")
    # Optional manual add-detail row; not counted until the user enters monetary data.
    index = 9
    r = index + 1
    main.set_row(index, 58)
    for col in range(len(MAIN_HEADERS)):
        variant = "input" if col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 16, 17, 19, 20, 21, 23, 24) else "text"
        kind = "wrap" if col in (1, 9, 10, 11, 38, 39) else ("qty" if col == 3 else ("money" if col in (8, 12) else ("date" if col in (13, 17, 23, 25, 32) else ("rate" if col == 24 else ("usd" if col in (19, 20, 21, 22, 33, 34) else "text")))))
        write_cell(main, index, col, None, style(f, variant, kind))
    main.write(index, 0, "NEW-01", f["input_text"])
    main.write(index, 39, "Optional manual row; enter supported values. Known lots are calculated on Lot Working.", f["note"])
    formula(main, index, 13, '=Settings!$B$7', style(f, "calc", "date"), VALUATION)
    formula(main, index, 23, '=Settings!$B$8', style(f, "calc", "date"), fx["date"])
    formula(main, index, 24, '=Settings!$B$9', style(f, "calc", "rate"), fx["rate"])
    formula(main, index, 25, '=Settings!$B$7', style(f, "calc", "date"), VALUATION)
    formula(main, index, 14, f'=IF(COUNT(I{r},M{r})=2,MAX(I{r},M{r}),"")', style(f, "calc", "money"))
    formula(main, index, 15, f'=IF(COUNT(I{r},M{r},O{r})=3,MAX(I{r},M{r},O{r}),"")', style(f, "calc", "money"))
    formula(main, index, 28, f'=IF(COUNT(I{r},M{r})=2,MAX(I{r},M{r}),"")', style(f, "calc", "money"))
    formula(main, index, 29, f'=IF(COUNT(O{r},AC{r})=2,O{r}-AC{r},"")', style(f, "calc", "money"))
    main.merge_range(11, 0, 11, 2, "TOTAL • held + separately transferred; not current holdings", f["total"])
    main.set_row(11, 32)
    for col in (3, 8, 12, 14, 15, 28, 29, 30, 33, 34, 35):
        key = {3: "qty", 8: "cost", 12: "vii", 14: "fmv", 15: "asset", 28: "aggregate", 29: "excess", 30: "prior", 33: "sale", 34: "reinvestment", 35: "asset"}[col]
        if key == "aggregate": value = sum(max(g["cost"], g["vii"]) for g in groups.values())
        elif key == "excess": value = sum(g["fmv"] - max(g["cost"], g["vii"]) for g in groups.values())
        elif key == "reinvestment": value = 0
        else: value = sum(g[key] for g in groups.values())
        letter = xl_col_to_name(col)
        formula(main, 11, col, f"=SUM({letter}7:{letter}10)", f["total_qty"] if col == 3 else (f["total_usd"] if col in (33, 34) else f["total_money"]), value)
    main.merge_range(12, 0, 12, 15, "Default (ix) is the sum of per-lot higher-of values; the aggregate higher-of alternative is shown separately. The final asset column is MAX(v,vii,ix). The optional reinvestment adjustment is not assumed.", f["note"])
    main.set_row(12, 30)
    main.autofilter(5, 0, 9, len(MAIN_HEADERS) - 1)
    validation(main, 6, 9, 4, "=SecurityType", "Quoted securities in this report are equity shares.")
    validation(main, 6, 9, 6, "=MarketCountry", "Country of the established securities market.")
    validation(main, 6, 9, 11, "=ResidentialStatus", "Confirm residential status for the relevant acquisition year; not inferred from the source files.")
    validation(main, 9, 9, 16, "=StockTicker", "Optional manual row: select an available ticker; add source evidence before filing.")
    main.conditional_format(6, 11, 8, 11, {"type": "blanks", "format": f["warn_text"]})
    main.conditional_format(6, 29, 8, 29, {"type": "cell", "criteria": ">", "value": 0, "format": f["warn_money"]})
    main.set_print_scale(65)

    # Reconciliation and statement controls.
    rec = sheets["Reconciliation"]
    rec_headers = ["Control", "Ticker", "Evidence / date", "Source quantity", "Working quantity", "Difference", "Result", "Notes / action"]
    setup_sheet(rec, "Reconciliation | source quantities and scope", "Statement controls at 31 March 2026; G&L sales and ByStatus holdings are reconciled without silently changing source quantities.", [34, 15, 31, 21, 21, 18, 28, 100], f, [(0, 2, "CONTROL / DATE"), (3, 6, "QUANTITY / RESULT"), (7, 7, "NOTES")], freeze=(6, 2), zoom=95)
    header(rec, rec_headers, f, calculated={4, 5, 6})
    controls = []
    for ticker in ("AMD", "QCOM"):
        matching = [s for s in statements if s["ticker"] == ticker and s["date"] == VALUATION]
        if not matching:
            raise ValueError(f"No statement position for {ticker} at valuation")
        statement = matching[-1]
        held = sum(lot["held"] for lot in lots if lot["ticker"] == ticker)
        controls.append((f"{ticker} – held at valuation", ticker, statement["date"], statement["qty"], held, statement["qty"] - held,
                         "MATCH" if held == statement["qty"] else "REVIEW", f'{statement["file"]}, PDF page {statement["page"]}. Uses Sellable Qty. plus post-cutoff sale lots still held at valuation.'))
    controls.extend([
        ("AMD – transferred before valuation", "AMD", date(2025, 8, 13), 41, sum(lot["sold_before"] for lot in lots if lot["ticker"] == "AMD"), 0, "MATCH", "Amd_G&L_Expanded.xlsx row 3; AMD_statement_april_dec25.pdf PDF page 33: 41 sold, $7,633.59; wire out 14-Aug-2025, destination unknown."),
        ("QCOM – sold after valuation", "QCOM", date(2026, 5, 13), 75, sum(lot["qty"] for lot in lots if lot["ticker"] == "QCOM" and lot["sale"] and lot["sale"] > VALUATION), 0, "MATCH", "Qualcomm_G&L_Expanded.xlsx rows 3–6; 75 still held at 31-Mar-2026 and included in the 152 QCOM shares."),
        ("AMD – acquired after valuation", "AMD", date(2026, 5, 8), 16, sum(lot["qty"] for lot in lots if lot["ticker"] == "AMD" and lot["scope"] == "Acquired after valuation"), 0, "EXCLUDED", "ByStatus_expanded_amd_holding.xlsx Sellable row 13; excluded from Form 1 value but shown in Lot Working."),
    ])
    for index, (label, ticker, d, source_qty, working_qty, difference, status, note) in enumerate(controls, 6):
        variant = "stripe" if index % 2 else "text"
        rec.set_row(index, 52)
        for col, value in enumerate((label, ticker, d, source_qty, working_qty, difference, status, note)):
            kind = "date" if col == 2 else ("qty" if col in (3, 4, 5) else ("wrap" if col in (0, 7) else "text"))
            if col == 5:
                formula(rec, index, col, f'=D{index+1}-E{index+1}', style(f, "calc", "qty"), value)
            elif col == 6:
                formula(rec, index, col, f'=IF(F{index+1}=0,"{status}","REVIEW")', style(f, "calc", "text"), value)
            else:
                write_cell(rec, index, col, value, style(f, variant, kind))
    rec.autofilter(5, 0, 5 + len(controls), len(rec_headers) - 1)
    rec.conditional_format(6, 5, 5 + len(controls), 5, {"type": "cell", "criteria": "!=", "value": 0, "format": f["warn_qty"]})
    rec.merge_range(13, 0, 13, 7, "OPEN REVIEW ITEMS", f["section"])
    reviews = [
        "Residential status is not in the supplied sources. Confirm it for each relevant acquisition year; the grouped Form 1 rows and Lot Working inputs are blank.",
        "Cost basis default = broker-reported basis (G&L adjusted / ByStatus estimated). ESPP cash price, acquisition FMV and prior workbook price/FX are shown separately; confirm the appropriate Indian cost basis before filing.",
        "AMD ByStatus RSU rows show Sellable Qty. and Net Shares that differ; statement quantities match Sellable Qty. (669), so Sellable Qty. is used. Do not silently replace it with Net Shares.",
        "Rule 3(3) reinvestment: AMD sale proceeds were wired out 14-Aug-2025. Destination / use is unknown; no deduction is assumed. Optional USD input is in Lot Working column AY.",
        "Rule 3(2) sold lot is shown separately from current AMD holdings; QCOM 75 sold after the cutoff are still held at valuation. The report does not determine eligibility, category, tax or fee.",
        "The grouped (ix) is the sum of per-lot higher-of values; the alternative aggregate MAX(cost, market/sale) is visible on Form 1 Stocks. Confirm grouping / filing treatment if needed.",
    ]
    for index, note in enumerate(reviews, 14):
        rec.merge_range(index, 0, index, 7, note, f["warn_wrap"]); rec.set_row(index, 35)

    stmt_ws = sheets["Statements"]
    stmt_headers = ["Statement file", "Statement period end", "Ticker", "Shares", "Share price USD", "PDF page", "Valuation control", "Notes"]
    setup_sheet(stmt_ws, "Statements | extracted position controls", "Extracted directly from the copied E*TRADE PDFs. The combined AMD PDF contains multiple statement periods; the correct period is tracked per page.", [55, 25, 16, 19, 24, 14, 26, 75], f, [(0, 5, "BROKER STATEMENT EVIDENCE"), (6, 7, "CONTROL / NOTES")], freeze=(6, 2), zoom=95)
    header(stmt_ws, stmt_headers, f)
    for index, row in enumerate(statements, 6):
        variant = "stripe" if index % 2 else "text"
        values = [row["file"], row["date"], row["ticker"], row["qty"], row["price"], row["page"], "31-Mar-2026 control" if row["date"] == VALUATION else "Historical control", "Source position line; not a Rule 3 quoted average."]
        kinds = ["wrap", "date", "text", "qty", "usd", "int", "text", "wrap"]
        for col, (value, kind) in enumerate(zip(values, kinds)):
            write_cell(stmt_ws, index, col, value, style(f, variant, kind))
        stmt_ws.set_row(index, 34)
    stmt_ws.autofilter(5, 0, 5 + len(statements), len(stmt_headers) - 1)

    source_ws = sheets["Source Index"]
    source_headers = ["Copied file", "Folder / relative path", "Archive member", "Use / evidence", "Dates / rows / notes"]
    setup_sheet(source_ws, "Source Index | copied files and provenance", "All required originals are copied into this folder. The report is reproducible without network access once these source files are present.", [57, 72, 95, 56, 92], f, [(0, 1, "COPIED FILE"), (2, 2, "ARCHIVE MEMBER"), (3, 4, "USE / EVIDENCE")], freeze=(6, 1), zoom=85)
    header(source_ws, source_headers, f)
    source_notes = {
        "Amd_G&L_Expanded.xlsx": ("AMD sold lot / proceeds / adjusted basis", "G&L_Expanded row 3; 41 sold 13-Aug-2025"),
        "Qualcomm_G&L_Expanded.xlsx": ("QCOM sold lots / adjusted basis", "G&L_Expanded rows 3–6; 75 sold 13-May-2026 (after valuation)"),
        "ByStatus_expanded_amd_holding.xlsx": ("AMD holdings / acquisition dates / basis", "Sellable rows 2–13; row 13 acquired 08-May-2026 and excluded"),
        "ByStatus_expanded_qualcomm_holding.xlsx": ("QCOM open holdings / basis", "Sellable rows 2–5; 77 open shares"),
        PREVIOUS: ("Prior calculation / historical FX comparison", "FA VALUATION rows 3–23; original retained unchanged"),
        "US_Stock_History.xlsx": ("Nasdaq daily stock history", f"AMD and QCOM worksheets; {len(stocks)} combined daily rows copied into Stock Prices"),
        "RBI_USD.xlsx": ("RBI reference rate / FADS conversion", f"USD worksheet; 30-Mar-2026 = 94.6543; source row {fx['row']}"),
        "SBI_TT_BUY_USD.xlsx": ("Historical SBI TT BUY / dates", "USD worksheet; latest positive card per date shown in SBI USD; original retains intraday revisions"),
    }
    for index, (name, (path, archive, member)) in enumerate(SOURCES.items(), 6):
        variant = "stripe" if index % 2 else "text"
        use, detail = source_notes.get(name, ("E*TRADE statement / position controls", "Statement period(s), position and sale evidence; see Statements / Reconciliation"))
        relative = path.relative_to(BASE).as_posix()
        values = [name, relative, archive + "!" + member, use, detail]
        for col, value in enumerate(values):
            write_cell(source_ws, index, col, value, style(f, variant, "wrap"))
        source_ws.set_row(index, 46)
    source_ws.autofilter(5, 0, 5 + len(SOURCES), len(source_headers) - 1)

    guide = sheets["Guide"]
    setup_sheet(guide, "Guide | how to use and review", "Read before filing. This is a calculation working paper, not an electronic Form 1 or a tax opinion.", [36, 110, 80], f, [(0, 2, "METHOD / INPUT / REVIEW")], freeze=(6, 1), zoom=95)
    guide.write(5, 0, "Topic", f["header"]); guide.merge_range(5, 1, 5, 2, "Instruction / rule / source", f["header"])
    guide_rows = [
        ("Start here", "Open Form 1 Stocks. It contains 3 populated lines: AMD held, AMD sold before valuation, QCOM held. A blank NEW-01 row is available for manual additions; it does not affect totals until values are entered."),
        ("Date of valuation", "Fixed at 31 March 2026 under Rule 2(1)(e). The prior workbook’s 31 December 2025 snapshot and peak-price method are not used for FADS."),
        ("Quoted market value", "Rule 3(1)(c)(i)(II): average of lowest and highest quoted price on the valuation date; if no trading, immediately preceding trading date. Both stocks traded on 31 March 2026. AMD: (196.41 + 204.00)/2 = 200.205; QCOM: (125.78 + 129.29)/2 = 127.535. Closing prices are reference only."),
        ("RBI exchange rate", "Rule 3(4) and Supplementary FAQ Q55: no RBI reference was published on 31 March 2026. Use the last publication, 30 March 2026, ₹94.6543 per USD. Do not use SBI TT BUY (31 March 2026 = 93.15) or historical acquisition FX for FADS conversion."),
        ("Cost (v) policy", "Default USD/share cost = broker-reported basis: G&L Adjusted Cost Basis Per Share for sold lots; ByStatus Est. Cost Basis (per share) for open lots. Lot Working AA is editable. Cash price, acquisition FMV, ordinary income and prior FA price/FX/cost are separately visible. Confirm Indian cost treatment, particularly ESPP."),
        ("Field (vii) label", "The exact requested label ‘Value as determined under Rule 3(1)(c)(I) (In ₹)’ is preserved. For quoted shares the market method is Rule 3(1)(c)(i)(II); (vii) is populated with quoted average × shares, or actual sale proceeds for a pre-cutoff transfer under Rule 3(2)."),
        ("FMV (ix) / asset value", "Lot Working computes (ix) = MAX(cost, market/sale). The grouped (ix) sums the lot maxima. Asset Value = MAX((v),(vii),(ix)) as requested. An aggregate MAX(total cost,total market/sale) alternative and its difference are shown separately; review if grouping treatment differs."),
        ("Transfers / post-cutoff", "AMD 41 sold 13-Aug-2025 is separately valued under Rule 3(2): higher of cost and actual sale proceeds. QCOM 75 sold 13-May-2026 were still held at cutoff. AMD 16 acquired 08-May-2026 are excluded from FADS values but shown for audit."),
        ("Rule 3(3) reinvestment", "Optional USD input in Lot Working AY; default blank, no deduction assumed. AMD sale proceeds were wired out 14-Aug-2025; destination / reinvestment is unknown. If evidenced, enter only the amount invested in a new asset."),
        ("Dates / history", "Form 1 Stocks contains stock-price date, exchange-rate date, valuation date and historical FX dates. Lot Working adds exact acquisition/sale dates, stock quote date, historical FX target and actual SBI card date for each lot. Raw histories are in Stock Prices, RBI USD and SBI USD."),
        ("Residential status", "Not provided by broker/working papers. Leave blank until confirmed for each acquisition year. The dropdown offers Resident, Non-Resident and Resident but Not Ordinarily Resident (RNOR). Do not infer from an address."),
        ("Grouping / years", "Supplementary FAQ Q93: an asset held across years is entered once using the earliest relevant previous year. Current holdings are grouped by issuer; AMD sold-before lot is separate because Rule 3(2) applies. Lot Working preserves all acquisition dates and years."),
        ("Source / reproducibility", "Originals are copied under source/broker, source/market and source/previous. The workbook is generated by build_report.py from those copies (or recovers missing copies from the root archives). No network is required to regenerate."),
        ("Filing boundary", "The report does not determine eligibility/category, tax or fee, residential status, cost-basis legal treatment, reinvestment, or whether a particular asset should be declared. Review before filing."),
    ]
    for index, (label, note) in enumerate(guide_rows, 6):
        guide.write(index, 0, label, f["stripe_wrap"] if index % 2 else f["text_wrap"])
        guide.merge_range(index, 1, index, 2, note, f["stripe_wrap"] if index % 2 else f["text_wrap"])
        guide.set_row(index, 56 if index in (8, 10, 11, 13, 18) else 45)
    for index, (label, url) in enumerate((("Official Rules / Form 1", RULE_URL), ("Official Supplementary FAQs", FAQ_URL), ("Official RBI reference archive", RBI_URL)), 21):
        guide.write(index, 0, label, f["link"]); guide.merge_range(index, 1, index, 2, url, f["link"]); guide.write_url(index, 1, url, f["link"], url)
    wb.close()
    return {"lots": lots, "groups": groups, "stocks": stocks, "rbi": rbi, "sbi": sbi, "statements": statements, "fx": fx}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=REPORT, help="Output Excel workbook")
    args = parser.parse_args()
    result = build_report(args.output)
    print(f"Created {args.output}")
    print(f"Lots: {len(result['lots'])}; in scope: {sum(lot['scope'] != 'Acquired after valuation' for lot in result['lots'])}; stock rows: {len(result['stocks'])}; RBI rows: {len(result['rbi'])}; SBI daily rows: {len(result['sbi'])}")
    for group, data in result["groups"].items():
        print(f"{group}: {data['qty']} shares; cost ₹{data['cost']:,.2f}; market/sale ₹{data['vii']:,.2f}; FMV ₹{data['fmv']:,.2f}")


if __name__ == "__main__":
    main()
