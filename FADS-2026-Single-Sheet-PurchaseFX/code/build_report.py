#!/usr/bin/env python3
"""Build the simplified one-worksheet FADS 2026 Form 1 stock report (purchase-date FX variant).

Same report as the plain single-sheet version, except **Cost of acquisition
(In \u20b9) (I)** is converted at the RBI reference rate on the original
purchase (acquisition) date of each lot \u2014 shown in verify columns AR/AS \u2014
instead of the valuation-date RBI rate. Rule 3(1)(c)(I) value (M) still uses
the valuation-date RBI rate, and FMV (O) = MAX(I, M) per lot.

The workbook uses the original ``Form 1 Stocks`` columns A:AN, plus verify
columns AO:AS with live Excel formulas. No holder name or ticker\u2013sheet
mapping is prefilled: the holder must be supplied (--holder / GUI) and
tickers are discovered from the selected broker files and priced from the
stock workbook sheet named after each ticker.
"""
from __future__ import annotations

import argparse
import calendar
import re
import sys
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

sys.dont_write_bytecode = True

import openpyxl
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

BASE = Path(__file__).resolve().parent.parent
BUNDLED_INPUTS = BASE / "inputs"
SHEET = "Form 1 Stocks"
VALUATION = date(2026, 3, 31)
DEFAULT_HOLDER = ""  # no prefilled holder name in this variant; supply it via --holder / GUI
ISSUERS = {}  # no prefilled issuer names; taken from broker rows, else ticker + US listing (see issuer_info)
MARKET_FILES = {"stock": "US_Stock_History.xlsx", "rbi": "RBI_USD.xlsx", "sbi": "SBI_TT_BUY_USD.xlsx"}


def _valid_ticker(ticker):
    return bool(re.fullmatch(r"[A-Z][A-Z0-9.\-]{0,11}", ticker or ""))


def issuer_info(ticker, lot=None):
    """Issuer/exchange/country for a ticker.

    Known metadata for AMD/QCOM; otherwise values from the broker row when
    present, falling back to the ticker itself as issuer and a US listing
    (the stock workbook is US market data). Any ticker is supported as long
    as the provided stock workbook has a sheet named after it.
    """
    if ticker in ISSUERS:
        return ISSUERS[ticker]
    lot = lot or {}
    issuer = str(lot.get("issuer") or "").strip() or ticker
    exchange = str(lot.get("exchange") or "").strip() or "NASDAQ"
    country = str(lot.get("country") or "").strip() or "United States of America"
    return (issuer, exchange, country)

HEADERS = [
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
HELPER_HEADERS = [
    "VERIFY • Cost basis (USD/share) — lot basis; summary = weighted average",
    "VERIFY • Cost basis total (USD)",
    "VERIFY • Market/sale value (USD) [= qty × W]",
    "VERIFY • Purchase-date RBI rate (for Cost I)",
    "VERIFY • Purchase-date RBI date",
]
LAST_COL = 44  # column AS: original Form 1 columns A:AN plus verify helpers AO:AS
WIDTHS = [17.71, 39.71, 33.71, 20.71, 23.71, 29.71, 13.0, 13.0, 26.71, 45.71, 36.71, 40.71,
          29.71, 22.71, 27.71, 35.71, 16.71, 21.71, 34.71, 19.71, 13.0, 25.71, 13.0, 24.71,
          25.71, 27.71, 40.71, 43.71, 34.71, 30.71, 34.71, 48.71, 24.71, 27.71, 30.71, 33.71,
          34.71, 58.71, 39.71, 58.71, 24.0, 24.0, 26.0, 18.0, 16.0]
KINDS = ["text", "wrap", "wrap", "qty", "text", "text", "text", "wrap", "money", "wrap", "text", "wrap",
         "money", "date", "money", "money", "text", "date", "wrap", "usd", "usd", "usd", "usd", "date",
         "rate", "date", "wrap", "wrap", "money", "money", "money", "wrap", "date", "usd", "usd", "money",
         "wrap", "wrap", "wrap", "wrap", "usd", "usd", "usd", "rate", "date"]
FORMULA_HEADER_COLS = {8, 12, 14, 15, 17, 19, 20, 21, 22, 23, 24, 25, 26, 28, 29, 30, 33, 34, 35, 38}
SECURITY_TYPES = ["Equity shares", "Preference shares", "Debentures", "Bonds", "Mutual fund units", "Other securities"]
COUNTRIES = ["United States of America", "India", "United Kingdom", "Canada", "Germany", "Australia", "Singapore", "Japan", "Hong Kong", "Other"]
RESIDENTIAL = ["Resident", "Non-Resident", "Resident but Not Ordinarily Resident (RNOR)"]


class ReportError(ValueError):
    """An actionable input/output problem."""


def normalize(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").lower())


def slug(value):
    text = re.sub(r"[^a-z0-9]+", "-", str(value or "").strip().lower()).strip("-")
    return text or "holder"


def to_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            return (datetime(1899, 12, 30) + timedelta(days=value)).date()
        except (OverflowError, ValueError):
            return None
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%d-%b-%Y", "%d-%b-%y", "%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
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


def first_num(*values):
    for value in values:
        parsed = num(value)
        if parsed is not None:
            return parsed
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


def latest(rows, target):
    if not target:
        return None
    return next((row for row in reversed(rows) if row["date"] <= target), None)


def fmt_date(value):
    return value.strftime("%d-%b-%Y") if value else ""


def date_list(values):
    return "; ".join(fmt_date(value) for value in values)


def sheet_data(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}, []
    index = {}
    for col, header in enumerate(rows[0] or ()):  # broker/market sheets use row 1 headers
        index.setdefault(normalize(header), col)
    return index, rows[1:]


def field(values, index, *aliases):
    for alias in aliases:
        col = index.get(normalize(alias))
        if col is not None and col < len(values):
            return values[col]
    return None


def cell(values, col):
    return values[col] if col < len(values) else None


# --------------------------------------------------------------------------- inputs

def existing_file(candidates):
    seen = set()
    for candidate in candidates:
        path = Path(candidate).expanduser().resolve()
        if path not in seen and path.is_file():
            return path
        seen.add(path)
    return None


def market_path(input_dir, market_dir, filename, explicit_path=None):
    candidates = []
    if explicit_path:
        candidates.append(Path(explicit_path).expanduser())
    if market_dir:
        candidates.append(Path(market_dir) / filename)
    candidates.extend([input_dir / "market" / filename, input_dir / filename, BUNDLED_INPUTS / "market" / filename])
    path = existing_file(candidates)
    if not path:
        raise ReportError(f"Missing market file {filename}. Checked the input market folder and bundled inputs/market/.")
    return path


def broker_paths(input_dir):
    files = []
    for folder in (input_dir / "broker", input_dir):
        if folder.is_dir():
            files = sorted(folder.glob("*.xlsx")) + sorted(folder.glob("*.xlsm"))
            if files:
                break
    files = [p for p in files if not p.name.startswith("~$") and p.name not in MARKET_FILES.values()]
    unique = list(dict.fromkeys(p.resolve() for p in files))
    if not unique:
        raise ReportError(f"No broker .xlsx files found in {input_dir / 'broker'}. The simplified generator reads the expanded ByStatus/G&L workbooks.")
    return unique


def previous_paths(input_dir):
    folder = input_dir / "previous"
    if not folder.is_dir():
        return []
    return sorted(folder.glob("*.xlsx")) + sorted(folder.glob("*.xlsm"))


def parse_prior(paths, warnings):
    result = {}
    for path in paths:
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception as exc:
            warnings.append(f"Could not read prior workbook {path.name}: {exc}")
            continue
        try:
            for ws in wb.worksheets:
                rows = list(ws.iter_rows(values_only=True))
                header_row = None
                for index, row in enumerate(rows[:5]):
                    labels = [normalize(value) for value in row]
                    if "stockname" in labels and "purchasedate" in labels and "total" in labels:
                        header_row = index
                        break
                if header_row is None:
                    continue
                # The source repeats 'Shares'/'Total'; the acquisition block is columns A-F,
                # with the sale date in column G. Use those positions directly.
                for values in rows[header_row + 1:]:
                    ticker = str(cell(values, 0) or "").strip().upper()
                    acq = to_date(cell(values, 1))
                    qty = num(cell(values, 2))
                    cost = num(cell(values, 5))
                    if _valid_ticker(ticker) and acq and qty and cost is not None:
                        result[(ticker, acq, qty, to_date(cell(values, 6)))] = cost
                break
        finally:
            wb.close()
    return result


def _lot_sheet_mode(sheet, index):
    """Classify a worksheet as 'sellable' / 'glexpanded' (sale rows), or None.

    Classic sheets match by name (Sellable / G&L_Expanded / G&L_Collapsed);
    any other sheet is recognised by its headers, so renamed or freshly
    downloaded broker sheets are still read instead of silently ignored.
    Returns (mode, relaxed_record): relaxed_record also accepts Sale/blank
    Record Type rows (collapsed and header-detected sheets).
    """

    if sheet == "sellable":
        return "sellable", True
    if sheet in {"glexpanded", "glcollapsed", "collapsed"}:
        return "glexpanded", sheet != "glexpanded"
    has_symbol = any(normalize(a) in index for a in ("Symbol", "Ticker", "Stock"))
    has_acq = any(normalize(a) in index for a in ("Date Acquired", "Acquisition Date", "Purchase Date"))
    has_qty = any(normalize(a) in index for a in ("Sellable Qty.", "Quantity", "Shares", "Qty"))
    if has_symbol and has_acq and has_qty:
        if any(normalize(a) in index for a in ("Date Sold", "Sale Date", "Transfer Date")):
            return "glexpanded", True
        return "sellable", True
    return None, False


def parse_lots(paths, prior, warnings):
    lots = []
    for path in paths:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            file_lots = 0
            empty_sheets = []
            for ws in wb.worksheets:
                sheet = normalize(ws.title)
                index, rows = sheet_data(ws)
                mode, relaxed_record = _lot_sheet_mode(sheet, index)
                if mode is None:
                    continue
                sheet_lots = 0
                for row_number, values in enumerate(rows, 2):
                    record = normalize(field(values, index, "Record Type"))
                    if mode == "sellable" and record not in {"grant", "purchase"}:
                        continue
                    if mode == "glexpanded" and record not in ({"sell", "sale", ""} if relaxed_record else {"sell"}):
                        continue
                    ticker = str(field(values, index, "Symbol", "Ticker", "Stock") or "").strip().upper()
                    if not ticker:
                        continue
                    if not _valid_ticker(ticker):
                        continue
                    issuer_name = str(field(values, index, "Issuer", "Issuer Name", "Company", "Security Name") or "").strip()
                    exchange_name = str(field(values, index, "Exchange", "Listing Exchange", "Market") or "").strip()
                    country_name = str(field(values, index, "Country", "Country of Exchange") or "").strip()
                    acq = to_date(field(values, index, "Date Acquired", "Acquisition Date", "Purchase Date"))
                    qty = num(field(values, index, "Sellable Qty.", "Quantity", "Shares", "Qty"))
                    if not acq or qty is None or qty <= 0:
                        raise ReportError(f"{path.name} / {ws.title} row {row_number}: {ticker} needs an acquisition date and positive quantity.")
                    sale = None
                    proceeds = None
                    if mode == "glexpanded":
                        sale = to_date(field(values, index, "Date Sold", "Sale Date", "Transfer Date"))
                        if not sale:
                            continue
                        basis = first_num(field(values, index, "Adjusted Cost Basis Per Share"))
                        if basis is None:
                            total_basis = num(field(values, index, "Adjusted Cost Basis", "Acquisition Cost"))
                            basis = total_basis / qty if total_basis is not None else first_num(field(values, index, "Acquisition Cost Per Share"))
                        proceeds = first_num(field(values, index, "Total Proceeds"))
                        if proceeds is None:
                            per_share = num(field(values, index, "Proceeds Per Share", "Sale Price", "Sale Price Per Share"))
                            proceeds = per_share * qty if per_share is not None else None
                    else:
                        basis = first_num(field(values, index, "Purchase Date FMV"))
                    grant = str(field(values, index, "Grant Number", "Order Number", "Grant") or "").strip()
                    if mode == "glexpanded" and str(field(values, index, "Grant Number") or "").strip() == "--":
                        grant = "--"
                    if acq > VALUATION:
                        scope = "Acquired after valuation"
                    elif sale and sale < VALUATION:
                        scope = "Sold before valuation"
                    else:
                        scope = "Held at valuation"
                    if scope != "Acquired after valuation" and basis is None:
                        raise ReportError(f"{path.name} row {row_number}: {ticker} is missing a USD/share cost basis.")
                    if scope == "Sold before valuation" and proceeds is None:
                        raise ReportError(f"{path.name} row {row_number}: sold {ticker} lot is missing sale proceeds USD.")
                    lots.append({
                        "ticker": ticker, "acq": acq, "qty": qty, "sale": sale, "proceeds": proceeds,
                        "basis": basis, "grant": grant, "file": path.name, "sheet": ws.title,
                        "row": row_number, "scope": scope,
                        "issuer": issuer_name, "exchange": exchange_name, "country": country_name,
                        "prior_cost": prior.get((ticker, acq, qty, sale)),
                    })
                    file_lots += 1
                    sheet_lots += 1
                if sheet_lots == 0:
                    empty_sheets.append(ws.title)
            if file_lots == 0:
                warnings.append(f"{path.name}: no usable lots found in any sheet (sheets: {', '.join(ws.title for ws in wb.worksheets) or 'none'}). Only Sellable / G&L (expanded or collapsed) sheets with Symbol, Date Acquired and Quantity columns are read - check this file's sheet name/columns.")
            else:
                for title in empty_sheets:
                    warnings.append(f"{path.name} / {title}: no lots read from this sheet (no matching Grant/Purchase or Sell rows with a sale date).")
        finally:
            wb.close()

    # If the same grant appears as both a holding and a sale, count the sale record once.
    by_grant = defaultdict(list)
    for lot in lots:
        if lot["grant"] not in {"", "--"}:
            by_grant[(lot["ticker"], lot["acq"], lot["qty"], lot["grant"])].append(lot)
    remove_ids = set()
    for key, items in by_grant.items():
        sales = [lot for lot in items if lot["sale"]]
        holdings = [lot for lot in items if not lot["sale"]]
        if sales and holdings:
            remove_ids.update(id(lot) for lot in holdings)
            warnings.append(f"{key[0]} {key[1]}: overlapping holding/sale for grant {key[3]} counted once (sale retained).")
    lots = [lot for lot in lots if id(lot) not in remove_ids]
    # Identical sale in two files (e.g. same sale in a Collapsed and an Expanded export): keep both, but warn.
    seen_sales = {}
    for lot in lots:
        if lot["sale"] and lot["grant"] not in {"", "--"}:
            key = (lot["ticker"], lot["acq"], lot["qty"], lot["sale"], lot["proceeds"], lot["grant"])
            if key in seen_sales and seen_sales[key]["file"] != lot["file"]:
                warnings.append(f"{key[0]} grant {key[5]}: identical sale in {seen_sales[key]['file']} and {lot['file']} counted twice - remove one file if this is the same sale exported twice.")
            seen_sales.setdefault(key, lot)
    if not lots:
        raise ReportError("No usable lots found in the broker workbooks.")
    rank = {"Held at valuation": 0, "Sold before valuation": 1, "Acquired after valuation": 2}
    lots.sort(key=lambda lot: (lot["ticker"], rank[lot["scope"]], lot["acq"], lot["file"], lot["row"]))
    for number, lot in enumerate(lots, 1):
        lot["id"] = f"{lot['ticker']}-{number:02d}"
    return lots


def parse_stock(path, tickers=None):
    by_ticker = defaultdict(list)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if tickers is None:
            wanted = [(name.strip().upper(), name) for name in wb.sheetnames if name.strip().upper() != "ABOUT"]
        else:
            wanted = []
            for ticker in tickers:
                match = next((name for name in wb.sheetnames if name.strip().upper() == ticker), None)
                if match is None:
                    raise ReportError(
                        f"{path.name} has no worksheet for {ticker}. Add a '{ticker}' sheet "
                        f"(Date/Low/High/Close columns) to the stock workbook provided in Section 2 of the GUI, "
                        f"or browse to a stock workbook that contains it."
                    )
                wanted.append((ticker, match))
        for ticker, sheet_name in wanted:
            index, rows = sheet_data(wb[sheet_name])
            for values in rows:
                d = to_date(field(values, index, "Date"))
                low = num(field(values, index, "Low"))
                high = num(field(values, index, "High"))
                close = num(field(values, index, "Close/Last", "Close"))
                if d and low is not None and high is not None:
                    by_ticker[ticker].append({"date": d, "low": low, "high": high, "close": close})
    finally:
        wb.close()
    for ticker in by_ticker:
        by_ticker[ticker].sort(key=lambda row: row["date"])
    return by_ticker


def parse_fx(path, rate_aliases):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb["USD"] if "USD" in wb.sheetnames else wb.worksheets[0]
        index, rows = sheet_data(ws)
        by_date = {}
        for values in rows:
            d = to_date(field(values, index, "DATE", "Date"))
            rate = num(field(values, index, *rate_aliases))
            if d and rate is not None and rate > 0:
                by_date[d] = {"date": d, "rate": rate}  # later source rows win for SBI revisions
        return [by_date[d] for d in sorted(by_date)]
    finally:
        wb.close()


def calculate(lots, stocks, rbi, sbi, warnings):
    fx = latest(rbi, VALUATION)
    if not fx:
        raise ReportError("No RBI USD reference rate on or before 31-Mar-2026.")
    if fx["date"] != date(2026, 3, 30) or fx["rate"] != 94.6543:
        warnings.append("Selected RBI rate/date differs from 30-Mar-2026 ₹94.6543; verify the market file before filing.")
    for lot in lots:
        target = VALUATION if lot["scope"] == "Held at valuation" else (lot["sale"] if lot["scope"] == "Sold before valuation" else lot["acq"])
        lot["stock_target"] = target
        lot["stock"] = latest(stocks[lot["ticker"]], target)
        if not lot["stock"] and lot["scope"] == "Held at valuation":
            raise ReportError(f"No {lot['ticker']} stock quote on or before {target}.")
        if not lot["stock"]:
            warnings.append(f"No {lot['ticker']} quote on or before {target}; the reference quote is blank.")
        stock = lot["stock"]
        lot["average"] = (stock["low"] + stock["high"]) / 2 if stock else None
        lot["basis_total"] = lot["basis"] * lot["qty"] if lot["basis"] is not None else None
        lot["acq_sbi"] = latest(sbi, month_end(lot["acq"]))
        if not lot["acq_sbi"]:
            warnings.append(f"No SBI TT BUY on or before {month_end(lot['acq'])} for {lot['ticker']}; historical FX dates are incomplete.")
        # Conversion rate for this lot's Rule 3 value (M, columns X/Y): shares sold before
        # valuation convert at the RBI rate on/before their sale date; held shares at valuation-date RBI.
        if lot["scope"] == "Sold before valuation":
            lot["fx"] = latest(rbi, lot["sale"])
            if not lot["fx"]:
                warnings.append(f"No RBI reference rate on or before sale date {lot['sale']} for {lot['ticker']}; Rule 3 value (M) will be blank for that lot.")
        else:
            lot["fx"] = fx
        # Purchase-date (original acquisition date) RBI rate: converts Cost of acquisition (I) in this variant.
        lot["acq_rbi"] = latest(rbi, lot["acq"])
        if not lot["acq_rbi"] and lot["scope"] != "Acquired after valuation":
            warnings.append(f"No RBI reference rate on or before purchase date {lot['acq']} for {lot['ticker']}; Cost of acquisition (I) will be blank for that lot.")
        if lot["scope"] == "Acquired after valuation":
            lot["cost_inr"] = lot["vii_inr"] = lot["fmv"] = lot["asset"] = None
            lot["vii_usd"] = lot["average"] * lot["qty"] if lot["average"] is not None else None  # reference only
        else:
            lot["cost_inr"] = lot["basis_total"] * lot["acq_rbi"]["rate"] if lot["basis_total"] is not None and lot.get("acq_rbi") else None
            if lot["scope"] == "Held at valuation":
                vii_usd = lot["average"] * lot["qty"] if lot["average"] is not None else None
            else:
                vii_usd = lot["proceeds"]
            lot["vii_usd"] = vii_usd
            lot["vii_inr"] = vii_usd * lot["fx"]["rate"] if vii_usd is not None and lot.get("fx") else None
            lot["fmv"] = max(lot["cost_inr"], lot["vii_inr"]) if lot["cost_inr"] is not None and lot["vii_inr"] is not None else None
            lot["asset"] = lot["fmv"]
    return fx


def total_or_none(values):
    return sum(values) if values and all(value is not None for value in values) else None


def stock_basis(group):
    stock = group["stock"]
    if not stock:
        return "No quote available"
    if group["scope"] == "Sold before valuation":
        if group["stock_date"] == group["sale"]:
            return "Sale date – historical quote; vii uses actual sale proceeds"
        return "Preceding trading date – reference only; vii uses actual sale proceeds"
    if group["stock_date"] == VALUATION:
        return "Valuation date – exact Nasdaq quote"
    return "Preceding trading date – no quote on valuation date"


def group_notes(group, lots):
    ticker = group["ticker"]
    if group["scope"] == "Sold before valuation":
        return (f"Rule 3(2): {group['qty']:g} {ticker} shares sold {fmt_date(group['sale'])}; "
                "actual proceeds are used, converted at the RBI rate on/before the sale date (X/Y). No reinvestment deduction assumed.")
    note = f"Held at {fmt_date(VALUATION)}; current holdings grouped by issuer."
    if group["after_sale_qty"]:
        note += f" {ticker} {group['after_sale_qty']:g} sold {fmt_date(group['after_sale_date'])} are still held at cutoff."
    if group["excluded_qty"]:
        note += f" {group['excluded_qty']:g} acquired {fmt_date(group['excluded_date'])} are excluded."
    return note


def lot_stock_basis(lot):
    stock = lot.get("stock")
    if not stock:
        return "No quote available"
    if lot["scope"] == "Sold before valuation":
        if stock["date"] == lot.get("sale"):
            return "Sale date – historical quote; vii uses actual sale proceeds"
        return "Preceding trading date – reference only; vii uses actual sale proceeds"
    if lot["scope"] == "Acquired after valuation":
        return "Post-cutoff acquisition – reference only; excluded from FADS"
    if stock["date"] == VALUATION:
        return "Valuation date – exact Nasdaq quote"
    return "Preceding trading date – no quote on valuation date"


def lot_cost_basis(lot):
    if normalize(lot.get("sheet")) == "glexpanded":
        return "G&L – Adjusted Cost Basis Per Share"
    if normalize(lot.get("sheet")) == "sellable":
        return "ByStatus – Purchase Date FMV"
    return "Broker basis"


def lot_note(lot):
    if lot["scope"] == "Acquired after valuation":
        return "Acquired after valuation; excluded from Form 1 totals."
    if lot["scope"] == "Sold before valuation":
        return "Sold before valuation; Rule 3(2) actual proceeds converted at sale-date RBI rate (X/Y) are used."
    if lot.get("sale") and lot["sale"] > VALUATION:
        return f"Sold {fmt_date(lot['sale'])} after valuation; still held at {fmt_date(VALUATION)}."
    return "Held at valuation."


def detail_order(lots):
    """Order lots for the transaction-wise section and assign display IDs."""

    def key(lot):
        # Generic order (no ticker-specific ranks): held, then sold, then excluded; ticker/date within each.
        rank = {"Held at valuation": 0, "Sold before valuation": 1, "Acquired after valuation": 2}[lot["scope"]]
        return rank, lot["ticker"], lot["acq"], lot["file"], lot["row"]

    ordered = sorted(lots, key=key)
    for index, lot in enumerate(ordered, 1):
        lot["detail_id"] = f"{lot['ticker']}-{index:02d}"
    return ordered


def make_groups(lots):
    sold_dates = defaultdict(set)
    for lot in lots:
        if lot["scope"] == "Sold before valuation":
            sold_dates[lot["ticker"]].add(lot["sale"])
    grouped = {}
    for lot in lots:
        if lot["scope"] == "Acquired after valuation":
            continue
        if lot["scope"] == "Held at valuation":
            group_id = f"{lot['ticker']}-H"
        elif len(sold_dates[lot["ticker"]]) == 1:
            group_id = f"{lot['ticker']}-S"
        else:
            group_id = f"{lot['ticker']}-S-{lot['sale'].strftime('%Y%m%d')}"
        group = grouped.setdefault(group_id, {
            "id": group_id, "ticker": lot["ticker"], "scope": lot["scope"],
            "sale": lot["sale"] if lot["scope"] == "Sold before valuation" else None, "lots": [],
        })
        group["lots"].append(lot)

    groups = sorted(grouped.values(), key=lambda g: (g["ticker"], 0 if g["scope"] == "Held at valuation" else 1, g["sale"] or date.min, g["id"]))
    for group in groups:
        items = group["lots"]
        def total(key):
            return total_or_none([lot.get(key) for lot in items])

        group["dates"] = sorted({lot["acq"] for lot in items})
        group["years"] = sorted({fy(lot["acq"]) for lot in items})
        group["fx_dates"] = sorted({lot["acq_sbi"]["date"] for lot in items if lot.get("acq_sbi")})
        group["qty"] = total("qty")
        group["cost"] = total("cost_inr")
        group["vii"] = total("vii_inr")
        group["fmv"] = total("fmv")
        group["asset"] = total("asset")
        group["prior"] = total_or_none([lot.get("prior_cost") for lot in items])
        group["sale_usd"] = total("proceeds") if group["scope"] == "Sold before valuation" else None
        group["basis_usd"] = total("basis_total")
        group["vii_usd"] = total("vii_usd")
        group["aggregate"] = max(group["cost"], group["vii"]) if group["cost"] is not None and group["vii"] is not None else None
        group["excess"] = group["fmv"] - group["aggregate"] if group["fmv"] is not None and group["aggregate"] is not None else None
        group["fx"] = items[0].get("fx")
        group["stock"] = items[0].get("stock")
        group["stock_date"] = group["stock"]["date"] if group["stock"] else None
        group["average"] = items[0].get("average")
        group["sale_per_share"] = (group["sale_usd"] / group["qty"]) if group["sale_usd"] is not None and group["qty"] else None
        after = [lot for lot in items if lot.get("sale") and lot["sale"] > VALUATION]
        group["after_sale_qty"] = sum(lot["qty"] for lot in after)
        group["after_sale_date"] = max((lot["sale"] for lot in after), default=None)
        excluded = [lot for lot in lots if lot["ticker"] == group["ticker"] and lot["scope"] == "Acquired after valuation"]
        group["excluded_qty"] = sum(lot["qty"] for lot in excluded)
        group["excluded_date"] = min((lot["acq"] for lot in excluded), default=None)
        group["files"] = sorted({lot["file"] for lot in items})
        group["issuer"], group["exchange"], group["country"] = issuer_info(group["ticker"], items[0])
        group["stock_basis"] = stock_basis(group)
        group["notes"] = group_notes(group, lots)
    return groups


def sum_groups(groups, key):
    return total_or_none([group.get(key) for group in groups])


# --------------------------------------------------------------------------- workbook

def make_formats(wb):
    palette = {"navy": "#14283F", "teal": "#087F8C", "teal_dark": "#056672", "light": "#E9F4F5",
               "green": "#DDF2E8", "green_text": "#17614A", "blue": "#EAF2FC", "blue_text": "#185A9D",
               "amber": "#FFF0CC", "amber_text": "#8A4B00", "gray": "#526579", "line": "#D9E3ED", "stripe": "#F3F7FA", "white": "#FFFFFF"}
    result = {}
    base = {"font_name": "Calibri", "font_size": 11, "font_color": palette["navy"], "valign": "vcenter"}

    def add(name, **props):
        result[name] = wb.add_format({**base, **props})

    add("title", font_size=23, bold=True, font_color=palette["white"], bg_color=palette["navy"])
    add("subtitle", font_color=palette["white"], bg_color=palette["teal_dark"])
    add("note", text_wrap=True, font_color=palette["gray"], bg_color=palette["stripe"])
    add("section", bold=True, font_color=palette["white"], bg_color=palette["teal"])
    add("header", bold=True, text_wrap=True, font_color=palette["white"], bg_color=palette["navy"], border=1, border_color=palette["white"])
    add("header_calc", bold=True, text_wrap=True, font_color=palette["white"], bg_color=palette["teal_dark"], border=1, border_color=palette["white"])
    add("kpi", bold=True, font_size=12, bg_color=palette["light"], font_color=palette["teal_dark"], border=1, border_color=palette["line"])
    add("total", bold=True, bg_color=palette["navy"], font_color=palette["white"], top=2, top_color=palette["teal"])
    add("total_qty", bold=True, bg_color=palette["navy"], font_color=palette["white"], top=2, top_color=palette["teal"], num_format="#,##0.000")
    add("total_money", bold=True, bg_color=palette["navy"], font_color=palette["white"], top=2, top_color=palette["teal"], num_format='"₹" #,##0.00;[Red]("₹" #,##0.00);"₹" 0.00')
    add("total_usd", bold=True, bg_color=palette["navy"], font_color=palette["white"], top=2, top_color=palette["teal"], num_format='"$" #,##0.000000;[Red]("$" #,##0.000000);"$" 0.000000')
    kinds = {
        "text": {}, "wrap": {"text_wrap": True}, "date": {"num_format": "dd-mmm-yyyy"},
        "qty": {"num_format": "#,##0.000"},
        "money": {"num_format": '"₹" #,##0.00;[Red]("₹" #,##0.00);"₹" 0.00'},
        "usd": {"num_format": '"$" #,##0.000000;[Red]("$" #,##0.000000);"$" 0.000000'},
        "rate": {"num_format": "0.0000"},
    }
    for variant, color, text_color in (
            ("text", palette["white"], palette["navy"]), ("stripe", palette["stripe"], palette["navy"]),
            ("input", palette["blue"], palette["blue_text"]), ("calc", palette["green"], palette["green_text"]),
            ("warn", palette["amber"], palette["amber_text"])):
        for kind, extra in kinds.items():
            add(f"{variant}_{kind}", bg_color=color, font_color=text_color, bottom=1, bottom_color=palette["line"], **extra)
    return result


def fmt(formats, variant, kind):
    return formats[f"{variant}_{kind}"]


def write_value(ws, row, col, value, cell_format):
    if value is None:
        ws.write_blank(row, col, None, cell_format)
    elif isinstance(value, datetime):
        ws.write_datetime(row, col, value, cell_format)
    elif isinstance(value, date):
        ws.write_datetime(row, col, datetime.combine(value, time()), cell_format)
    elif isinstance(value, (int, float)):
        ws.write_number(row, col, value, cell_format)
    else:
        ws.write_string(row, col, str(value), cell_format)


def write_formula(ws, row, col, expression, cell_format, value=""):
    if isinstance(value, datetime):
        value = (value - datetime(1899, 12, 30)).total_seconds() / 86400
    elif isinstance(value, date):
        value = (value - date(1899, 12, 30)).days
    ws.write_formula(row, col, expression, cell_format, value)


def resolve_output(input_dir, holder, output, output_dir):
    source_layout = input_dir.resolve() == BUNDLED_INPUTS.resolve()
    filename = f"FADS_2026_Single_Sheet_Report_{slug(holder)}.xlsx" if holder else "FADS_2026_Single_Sheet_Report.xlsx"
    if output:
        result = Path(output).expanduser().resolve()
    elif output_dir:
        result = Path(output_dir).expanduser().resolve() / filename
    else:
        result = BASE / "output" / filename
    if result.suffix.lower() != ".xlsx":
        raise ReportError(f"Output must end in .xlsx: {result}")
    protected = [BASE / "code", input_dir / "broker", input_dir / "previous", input_dir / "market",
                 BUNDLED_INPUTS / "broker", BUNDLED_INPUTS / "previous", BUNDLED_INPUTS / "market"]
    if any(result == path.resolve() or result.is_relative_to(path.resolve()) for path in protected if path.exists()):
        raise ReportError(f"Output must not overwrite any code/input folder: {result}")
    return result


def build_report(holder=DEFAULT_HOLDER, input_dir=None, output=None, output_dir=None, market_dir=None, use_source=False, market_files=None, broker_files=None, prior_files=None):
    holder = str(holder or "").strip()
    if not holder:
        raise ReportError("Holder name is required: pass --holder or enter it in the GUI (no name is prefilled in this variant).")
    input_path = Path(input_dir).expanduser().resolve() if input_dir else BUNDLED_INPUTS.resolve()
    if use_source and input_dir and input_path != BUNDLED_INPUTS.resolve():
        raise ReportError("--source cannot be combined with a different --input-dir; omit --input-dir to use bundled inputs/.")
    if not input_path.is_dir():
        raise ReportError(f"Input folder does not exist: {input_path}")
    output_path = resolve_output(input_path, holder, output, output_dir)
    warnings = []

    if prior_files is not None:
        prior_file_paths = [Path(p).expanduser().resolve() for p in prior_files if Path(p).expanduser().is_file()]
    else:
        prior_file_paths = previous_paths(input_path)
    prior = parse_prior(prior_file_paths, warnings)
    if not prior_file_paths:
        warnings.append("No prior workbook found; historical acquisition cost (AE) will be blank.")
    if broker_files is not None:
        broker_list = []
        for item in broker_files:
            candidate = Path(item).expanduser().resolve()
            if candidate.is_file() and candidate.suffix.lower() in {".xlsx", ".xlsm"} and candidate not in broker_list:
                broker_list.append(candidate)
        if not broker_list:
            raise ReportError("No broker .xlsx files selected. Add broker workbooks in the Transaction & statement files tabs (GUI) or place them in inputs/broker/.")
    else:
        broker_list = broker_paths(input_path)
    lots = parse_lots(broker_list, prior, warnings)
    market_files = market_files if isinstance(market_files, dict) else {}
    stock_path = market_path(input_path, market_dir, MARKET_FILES["stock"], market_files.get("stock"))
    rbi_path = market_path(input_path, market_dir, MARKET_FILES["rbi"], market_files.get("rbi"))
    sbi_path = market_path(input_path, market_dir, MARKET_FILES["sbi"], market_files.get("sbi"))
    stocks = parse_stock(stock_path, sorted({lot["ticker"] for lot in lots}))
    rbi_data = parse_fx(rbi_path, ("RBI REFERENCE RATE", "Rate Per 1 FC", "Rate"))
    sbi_data = parse_fx(sbi_path, ("TT BUY",))
    fx = calculate(lots, stocks, rbi_data, sbi_data, warnings)
    groups = make_groups(lots)
    if not groups:
        raise ReportError("No lots are in scope at 31-Mar-2026.")
    detail = detail_order(lots)

    manual_row = 7 + len(groups)       # Excel row of NEW-01
    total_row = manual_row + 2          # Excel row of TOTAL
    note_row = total_row + 1            # Excel row of closing note
    detail_title_row = note_row + 2     # one blank separator row after the Form 1 summary
    detail_header_row = detail_title_row + 1
    detail_first_row = detail_header_row + 1
    detail_last_row = detail_first_row + len(detail) - 1
    last_group_row = manual_row - 1
    total_asset = sum_groups(groups, "asset")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(output_path)
    wb.set_properties({
        "title": f"FADS 2026 – Form 1 stock report | {holder}",
        "subject": "Rule 5 / Annexure A5 – quoted shares and securities",
        "author": "FADS 2026 stock working paper",
        "comments": "Simplified one-worksheet report (purchase-date FX variant): Form 1 summary at the top, transaction-wise details below, and AO:AS verify columns with live formulas for cost (I at purchase-date RBI rate), Rule 3(1)(c)(I) value (M) and FMV (O).",
    })
    wb.set_calc_mode("auto")
    f = make_formats(wb)
    ws = wb.add_worksheet(SHEET)
    ws.hide_gridlines(2)
    ws.set_zoom(80)
    ws.freeze_panes(6, 3)
    for col, width in enumerate(WIDTHS):
        ws.set_column(col, col, width)
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
    ws.print_area(0, 0, detail_last_row - 1, LAST_COL)
    ws.set_header("&L&B FADS 2026 | Form 1 Stocks&R&DSOURCE WORKBOOK")
    ws.set_footer("&LInternal working paper – not an electronic filing&C&P of &N&R31-Mar-2026")

    # Rows 1-6: same layout as the original Form 1 Stocks sheet.
    ws.merge_range(0, 0, 0, LAST_COL, "FADS 2026 | Form No. 1 • Stock declaration", f["title"])
    ws.set_row(0, 39)
    ws.merge_range(1, 0, 1, LAST_COL, "Declaration Under Rule 5 Of The Foreign Assets Of Small Taxpayers–Disclosure Scheme Rules, 2026 | Annexure A5(a) – quoted shares and securities", f["subtitle"])
    ws.set_row(1, 27)
    held_parts = []
    for ticker in sorted({group["ticker"] for group in groups}):
        held_qty = sum(lot["qty"] for lot in lots if lot["ticker"] == ticker and lot["scope"] == "Held at valuation")
        if held_qty:
            held_parts.append(f"{ticker} {held_qty:g}")
    held_text = " + ".join(held_parts)
    ws.merge_range(2, 0, 2, 3, f"VALUATION DATE  |  {fmt_date(VALUATION)}", f["kpi"])
    ws.merge_range(2, 4, 2, 7, f"RBI USD/INR  |  ₹{fx['rate']:g} • {fmt_date(fx['date'])}", f["kpi"])
    ws.merge_range(2, 8, 2, 11, f"HELD AT CUTOFF  |  {held_text} = {sum(float(part.rsplit(' ', 1)[1]) for part in held_parts) if held_parts else 0:g} shares", f["kpi"])
    ws.merge_range(2, 12, 2, 15, "", f["kpi"])
    write_formula(ws, 2, 12, f'="WORKING TOTAL  |  ₹"&TEXT(P{total_row},"#,##0.00")', f["kpi"],
                  f"WORKING TOTAL  |  ₹{total_asset:,.2f}" if total_asset is not None else "WORKING TOTAL  |  incomplete")
    ws.set_row(2, 29.25)
    ws.merge_range(3, 0, 3, 15, f"{holder} • Blue = editable / missing confirmation • Green = formulas • Amber = review • Quoted value = average of low and high, not close", f["note"])
    ws.set_row(3, 27.75)
    for start, end, title in ((0, 7, "FORM 1 • IDENTITY / HOLDING"), (8, 15, "FORM 1 • VALUATION / RULE 3"),
                              (16, 39, "AUDIT • STOCK, EXCHANGE & SOURCE DATES"), (40, LAST_COL, "VERIFY • RULE 3 WORKINGS")):
        ws.merge_range(4, start, 4, end, title, f["section"])
    ws.set_row(4, 24.75)
    for col, header in enumerate(HEADERS):
        ws.write(5, col, header, f["header_calc"] if col in FORMULA_HEADER_COLS else f["header"])
    for offset, header in enumerate(HELPER_HEADERS):
        ws.write(5, 40 + offset, header, f["header_calc"])
    ws.set_row(5, 68.25)

    def blank_row(zero_row, variant):
        for col, kind in enumerate(KINDS):
            ws.write_blank(zero_row, col, None, fmt(f, variant, kind))

    def put(zero_row, col, value, variant="text", kind=None):
        write_value(ws, zero_row, col, value, fmt(f, variant, kind or KINDS[col]))

    def put_formula(zero_row, col, expression, value="", kind="money"):
        write_formula(ws, zero_row, col, expression, fmt(f, "calc", kind), value)

    detail_row_by_lot = {id(lot): detail_first_row + index for index, lot in enumerate(detail)}

    def sum_detail_formula(items, column_letter):
        refs = ",".join(f"{column_letter}{detail_row_by_lot[id(lot)]}" for lot in items)
        return f'=IF(COUNT({refs})={len(items)},SUM({refs}),"")' if refs else '=""'

    # Group rows.
    for offset, group in enumerate(groups):
        excel_row = 7 + offset
        zero_row = excel_row - 1
        variant = "stripe" if offset % 2 else "text"
        blank_row(zero_row, variant)
        ws.set_row(zero_row, 95.25 if len(group["dates"]) > 5 else 65.25)
        stock = group["stock"] or {}
        put(zero_row, 0, group["id"])
        put(zero_row, 1, f"{group['ticker']} common stock – {'held at valuation' if group['scope'] == 'Held at valuation' else 'transferred before valuation'}", kind="wrap")
        put(zero_row, 2, group["issuer"], kind="wrap")
        put(zero_row, 3, group["qty"], kind="qty")
        put(zero_row, 4, "Equity shares", variant="input")
        put(zero_row, 5, group["exchange"], variant="input")
        put(zero_row, 6, group["country"], variant="input")
        put(zero_row, 7, holder, kind="wrap")
        put_formula(zero_row, 8, sum_detail_formula(group["lots"], "I"), group["cost"] if group["cost"] is not None else "")
        put(zero_row, 9, date_list(group["dates"]), kind="wrap")
        put(zero_row, 10, fy(group["dates"][0]) if group["dates"] else "", kind="text")
        put(zero_row, 11, None, variant="input", kind="wrap")
        put_formula(zero_row, 12, f'=IF(COUNT(AQ{excel_row},Y{excel_row})=2,AQ{excel_row}*Y{excel_row},"")', group["vii"] if group["vii"] is not None else "")
        put(zero_row, 13, VALUATION, kind="date")
        put_formula(zero_row, 14, sum_detail_formula(group["lots"], "O"), group["fmv"] if group["fmv"] is not None else "")
        put_formula(zero_row, 15, f'=IF(COUNT(I{excel_row},M{excel_row},O{excel_row})=3,MAX(I{excel_row},M{excel_row},O{excel_row}),"")', group["asset"] if group["asset"] is not None else "")
        put(zero_row, 16, group["ticker"])
        put(zero_row, 17, group["stock_date"], kind="date")
        put(zero_row, 18, group["stock_basis"], kind="wrap")
        put(zero_row, 19, stock.get("low"), kind="usd")
        put(zero_row, 20, stock.get("high"), kind="usd")
        put(zero_row, 21, stock.get("close"), kind="usd")
        w_value = group["sale_per_share"] if group["scope"] == "Sold before valuation" else group["average"]
        put_formula(zero_row, 22, f'=IF(AND(AG{excel_row}<>"",AH{excel_row}<>"",D{excel_row}<>0),AH{excel_row}/D{excel_row},IF(COUNT(T{excel_row}:U{excel_row})=2,AVERAGE(T{excel_row}:U{excel_row}),""))', w_value if w_value is not None else "", kind="usd")
        group_fx = group.get("fx") or fx
        group_fx_target = group["sale"] if group["scope"] == "Sold before valuation" else VALUATION
        put(zero_row, 23, group_fx["date"], kind="date")
        put(zero_row, 24, group_fx["rate"], kind="rate")
        put(zero_row, 25, group_fx_target, kind="date")
        fx_target_label = "sale date" if group["scope"] == "Sold before valuation" else "valuation date"
        put(zero_row, 26, f"Last published RBI reference on or before {fx_target_label}" if group_fx["date"] != group_fx_target else "Exact RBI reference date", kind="wrap")
        put(zero_row, 27, "Broker basis: ByStatus Purchase Date FMV / G&L adjusted; Cost (I) converted at purchase-date RBI rate (AR/AS)", kind="wrap")
        put_formula(zero_row, 28, f'=IF(COUNT(I{excel_row},M{excel_row})=2,MAX(I{excel_row},M{excel_row}),"")', group["aggregate"] if group["aggregate"] is not None else "")
        put_formula(zero_row, 29, f'=IF(COUNT(O{excel_row},AC{excel_row})=2,O{excel_row}-AC{excel_row},"")', group["excess"] if group["excess"] is not None else "")
        put(zero_row, 30, group["prior"])
        put(zero_row, 31, date_list(group["fx_dates"]), kind="wrap")
        if group["scope"] == "Sold before valuation":
            put(zero_row, 32, group["sale"], kind="date")
            put(zero_row, 33, group["sale_usd"], kind="usd")
        put(zero_row, 34, 0, variant="input", kind="usd")
        put_formula(zero_row, 35, f'=IF(COUNT(P{excel_row},AI{excel_row},Y{excel_row})=3,P{excel_row}-AI{excel_row}*Y{excel_row},"")', group["asset"] if group["asset"] is not None else "")
        put(zero_row, 36, "; ".join(group["years"]), kind="wrap")
        put(zero_row, 37, group["notes"], kind="wrap")
        status = "REVIEW – residential status missing" + ("; confirm issuer / exchange / country" if not (group["issuer"] and group["exchange"] and group["country"]) else "")
        put_formula(zero_row, 38, f'=IF(L{excel_row}="","REVIEW – residential status missing"&IF(OR(C{excel_row}="",F{excel_row}="",G{excel_row}=""),"; confirm issuer / exchange / country",""),IF(OR(C{excel_row}="",F{excel_row}="",G{excel_row}=""),"REVIEW – confirm issuer / exchange / country","Review cost basis / eligibility"))', status, kind="wrap")
        stock_source = f"Nasdaq {stock_path.name}" if stock_path.name == MARKET_FILES["stock"] else stock_path.name
        sources = list(group["files"]) + [stock_source, rbi_path.name]
        put(zero_row, 39, "; ".join(sources), kind="wrap")
        # Verify helpers (AO:AS): summary AO is the weighted-average basis/share; summary AR is the weighted-average purchase-date RBI rate.
        weighted_basis = (group["basis_usd"] / group["qty"]) if group.get("basis_usd") is not None and group.get("qty") else None
        put_formula(zero_row, 40, f'=IF(COUNT(AP{excel_row},D{excel_row})=2,AP{excel_row}/D{excel_row},"")', weighted_basis if weighted_basis is not None else "", kind="usd")
        put_formula(zero_row, 41, sum_detail_formula(group["lots"], "AP"), group["basis_usd"] if group.get("basis_usd") is not None else "", kind="usd")
        put_formula(zero_row, 42, f'=IF(COUNT(D{excel_row},W{excel_row})=2,D{excel_row}*W{excel_row},"")', group["vii_usd"] if group.get("vii_usd") is not None else "", kind="usd")
        # Purchase-date RBI (AR/AS): summary AR is the weighted-average purchase rate implied by I/AP;
        # AS is the earliest purchase-date RBI date among the group's lots.
        weighted_acq_rate = (group["cost"] / group["basis_usd"]) if group.get("cost") is not None and group.get("basis_usd") else None
        put_formula(zero_row, 43, f'=IF(COUNT(I{excel_row},AP{excel_row})=2,I{excel_row}/AP{excel_row},"")', weighted_acq_rate if weighted_acq_rate is not None else "", kind="rate")
        as_refs = ",".join(f"AS{detail_row_by_lot[id(lot)]}" for lot in group["lots"])
        acq_dates = [lot["acq_rbi"]["date"] for lot in group["lots"] if lot.get("acq_rbi")]
        earliest_acq = min(acq_dates) if acq_dates and len(acq_dates) == len(group["lots"]) else ""
        put_formula(zero_row, 44, f'=IF(COUNT({as_refs})={len(group["lots"])},MIN({as_refs}),"")', earliest_acq, kind="date")

    # Optional manual row (same position as the original sheet).
    zero_row = manual_row - 1
    blank_row(zero_row, "text")
    ws.set_row(zero_row, 57.75)
    put(zero_row, 0, "NEW-01", variant="input")
    put(zero_row, 13, VALUATION, variant="input", kind="date")
    put(zero_row, 16, None, variant="input")
    put(zero_row, 23, fx["date"], variant="input", kind="date")
    put(zero_row, 24, fx["rate"], variant="input", kind="rate")
    put(zero_row, 25, VALUATION, variant="input", kind="date")
    put(zero_row, 39, "Optional manual row; enter supported values.", kind="wrap")
    put_formula(zero_row, 14, f'=IF(COUNT(I{manual_row},M{manual_row})=2,MAX(I{manual_row},M{manual_row}),"")')
    put_formula(zero_row, 15, f'=IF(COUNT(I{manual_row},M{manual_row},O{manual_row})=3,MAX(I{manual_row},M{manual_row},O{manual_row}),"")')
    put_formula(zero_row, 28, f'=IF(COUNT(I{manual_row},M{manual_row})=2,MAX(I{manual_row},M{manual_row}),"")')
    put_formula(zero_row, 29, f'=IF(COUNT(O{manual_row},AC{manual_row})=2,O{manual_row}-AC{manual_row},"")')

    # Total row.
    zero_row = total_row - 1
    blank_row(zero_row, "text")
    ws.set_row(zero_row, 32.25)
    ws.merge_range(zero_row, 0, zero_row, 2, "TOTAL • held + separately transferred; not current holdings", f["total"])
    total_specs = [(3, "qty", "total_qty"), (8, "cost", "total_money"), (12, "vii", "total_money"),
                   (14, "fmv", "total_money"), (15, "asset", "total_money"), (28, "aggregate", "total_money"),
                   (29, "excess", "total_money"), (33, "sale_usd", "total_usd"), (34, None, "total_usd"), (35, "asset", "total_money")]
    for col, key, format_name in total_specs:
        letter = xl_col_to_name(col)
        if key is None:
            value = 0
        elif key == "sale_usd":  # held groups are blank here; SUM ignores those blanks
            value = sum(group[key] for group in groups if group.get(key) is not None)
        else:
            value = sum_groups(groups, key)
        write_formula(ws, zero_row, col, f"=SUM({letter}7:{letter}{manual_row})", f[format_name], value if value is not None else "")
    letter = xl_col_to_name(30)
    prior_total = sum_groups(groups, "prior")
    write_formula(ws, zero_row, 30,
                  f'=IF(COUNT({letter}7:{letter}{last_group_row})=ROWS({letter}7:{letter}{last_group_row}),SUM({letter}7:{letter}{manual_row}),"")',
                  f["total_money"], prior_total if prior_total is not None else "")

    ws.merge_range(note_row - 1, 0, note_row - 1, 15,
                   "Default (ix) is the sum of per-lot higher-of values; the aggregate higher-of alternative is shown separately. The final asset column is MAX(v,vii,ix). The optional reinvestment adjustment is not assumed.",
                   f["note"])
    ws.set_row(note_row - 1, 30)

    # Transaction-wise expansion below the summary: same 40 columns, one row per lot.
    # In this section column J is the single acquisition date and column K is that
    # transaction's own previous year (instead of the group's earliest year above).
    ws.set_row(detail_title_row - 2, 8)
    ws.merge_range(detail_title_row - 1, 0, detail_title_row - 1, LAST_COL,
                   "TRANSACTION-WISE DETAILS • one row per lot — column K is the previous year for that transaction",
                   f["section"])
    ws.set_row(detail_title_row - 1, 25)
    for col, header in enumerate(HEADERS):
        ws.write(detail_header_row - 1, col, header, f["header_calc"] if col in FORMULA_HEADER_COLS else f["header"])
    for offset, header in enumerate(HELPER_HEADERS):
        ws.write(detail_header_row - 1, 40 + offset, header, f["header_calc"])
    ws.set_row(detail_header_row - 1, 68.25)
    detail_stock_source = f"Nasdaq {stock_path.name}" if stock_path.name == MARKET_FILES["stock"] else stock_path.name
    for offset, lot in enumerate(detail):
        excel_row = detail_first_row + offset
        zero_row = excel_row - 1
        variant = "stripe" if offset % 2 else "text"
        blank_row(zero_row, variant)
        ws.set_row(zero_row, 34)
        issuer, exchange, country = issuer_info(lot["ticker"], lot)
        stock = lot.get("stock") or {}
        if lot["scope"] == "Held at valuation":
            scope_text = "held at valuation"
        elif lot["scope"] == "Sold before valuation":
            scope_text = "transferred before valuation"
        else:
            scope_text = "acquired after valuation"
        description = f"{lot['ticker']} common stock – {scope_text}"
        if lot.get("grant") not in (None, "", "--"):
            description += f" • Grant {lot['grant']}"
        aggregate = max(lot["cost_inr"], lot["vii_inr"]) if lot.get("cost_inr") is not None and lot.get("vii_inr") is not None else None
        excess = lot["fmv"] - aggregate if lot.get("fmv") is not None and aggregate is not None else None
        put(zero_row, 0, lot["detail_id"])
        put(zero_row, 1, description, kind="wrap")
        put(zero_row, 2, issuer, kind="wrap")
        put(zero_row, 3, lot["qty"], kind="qty")
        put(zero_row, 4, "Equity shares", variant="input")
        put(zero_row, 5, exchange, variant="input")
        put(zero_row, 6, country, variant="input")
        put(zero_row, 7, holder, kind="wrap")
        if lot["scope"] != "Acquired after valuation":
            put_formula(zero_row, 8, f'=IF(COUNT(AP{excel_row},AR{excel_row})=2,AP{excel_row}*AR{excel_row},"")', lot["cost_inr"] if lot.get("cost_inr") is not None else "")
        else:
            put(zero_row, 8, None)
        put(zero_row, 9, lot["acq"], kind="date")
        put(zero_row, 10, fy(lot["acq"]), kind="text")
        put(zero_row, 11, None, variant="input", kind="wrap")
        if lot["scope"] != "Acquired after valuation":
            put_formula(zero_row, 12, f'=IF(COUNT(AQ{excel_row},Y{excel_row})=2,AQ{excel_row}*Y{excel_row},"")', lot["vii_inr"] if lot.get("vii_inr") is not None else "")
        else:
            put(zero_row, 12, None)
        put(zero_row, 13, VALUATION, kind="date")
        if lot["scope"] != "Acquired after valuation":
            put_formula(zero_row, 14, f'=IF(COUNT(I{excel_row},M{excel_row})=2,MAX(I{excel_row},M{excel_row}),"")', lot["fmv"] if lot.get("fmv") is not None else "")
        else:
            put(zero_row, 14, None)
        put_formula(zero_row, 15, f'=IF(COUNT(I{excel_row},M{excel_row},O{excel_row})=3,MAX(I{excel_row},M{excel_row},O{excel_row}),"")', lot["asset"] if lot.get("asset") is not None else "")
        put(zero_row, 16, lot["ticker"])
        put(zero_row, 17, stock.get("date"), kind="date")
        put(zero_row, 18, lot_stock_basis(lot), kind="wrap")
        put(zero_row, 19, stock.get("low"), kind="usd")
        put(zero_row, 20, stock.get("high"), kind="usd")
        put(zero_row, 21, stock.get("close"), kind="usd")
        if lot["scope"] == "Sold before valuation":
            sale_per_share = (lot["proceeds"] / lot["qty"]) if lot.get("proceeds") is not None and lot["qty"] else None
            put_formula(zero_row, 22, f'=IF(D{excel_row}=0,"",AH{excel_row}/D{excel_row})', sale_per_share if sale_per_share is not None else "", kind="usd")
        else:
            put_formula(zero_row, 22, f'=IF(COUNT(T{excel_row}:U{excel_row})=2,AVERAGE(T{excel_row}:U{excel_row}),"")', lot["average"] if lot.get("average") is not None else "", kind="usd")
        lot_fx = lot.get("fx") or fx
        lot_fx_target = lot["sale"] if lot["scope"] == "Sold before valuation" else VALUATION
        put(zero_row, 23, lot_fx["date"], kind="date")
        put(zero_row, 24, lot_fx["rate"], kind="rate")
        put(zero_row, 25, lot_fx_target, kind="date")
        fx_target_label = "sale date" if lot["scope"] == "Sold before valuation" else "valuation date"
        put(zero_row, 26, f"Last published RBI reference on or before {fx_target_label}" if lot_fx["date"] != lot_fx_target else "Exact RBI reference date", kind="wrap")
        put(zero_row, 27, lot_cost_basis(lot), kind="wrap")
        put_formula(zero_row, 28, f'=IF(COUNT(I{excel_row},M{excel_row})=2,MAX(I{excel_row},M{excel_row}),"")', aggregate if aggregate is not None else "")
        put_formula(zero_row, 29, f'=IF(COUNT(O{excel_row},AC{excel_row})=2,O{excel_row}-AC{excel_row},"")', excess if excess is not None else "")
        put(zero_row, 30, lot.get("prior_cost"))
        put(zero_row, 31, lot["acq_sbi"]["date"] if lot.get("acq_sbi") else None, kind="date")
        if lot.get("sale"):
            put(zero_row, 32, lot["sale"], kind="date")
            put(zero_row, 33, lot.get("proceeds"), kind="usd")
        if lot["scope"] != "Acquired after valuation":
            put(zero_row, 34, 0, variant="input", kind="usd")
        put_formula(zero_row, 35, f'=IF(COUNT(P{excel_row},AI{excel_row},Y{excel_row})=3,P{excel_row}-AI{excel_row}*Y{excel_row},"")', lot["asset"] if lot.get("asset") is not None else "")
        put(zero_row, 36, fy(lot["acq"]), kind="wrap")
        put(zero_row, 37, lot_note(lot), kind="wrap")
        put_formula(zero_row, 38, f'=IF(L{excel_row}="","REVIEW – residential status missing"&IF(OR(C{excel_row}="",F{excel_row}="",G{excel_row}=""),"; confirm issuer / exchange / country",""),IF(OR(C{excel_row}="",F{excel_row}="",G{excel_row}=""),"REVIEW – confirm issuer / exchange / country","Review cost basis / eligibility"))', "REVIEW – residential status missing", kind="wrap")
        sources = [lot["file"]] + ([detail_stock_source] if stock else []) + [rbi_path.name]
        put(zero_row, 39, "; ".join(sources), kind="wrap")
        # Verify helpers (AO:AS) for this transaction. For the excluded lot these are
        # reference-only; its I/M/O cells above stay blank.
        put(zero_row, 40, lot.get("basis"), variant=variant, kind="usd")
        put_formula(zero_row, 41, f'=IF(COUNT(D{excel_row},AO{excel_row})=2,D{excel_row}*AO{excel_row},"")', lot["basis_total"] if lot.get("basis_total") is not None else "", kind="usd")
        put_formula(zero_row, 42, f'=IF(COUNT(D{excel_row},W{excel_row})=2,D{excel_row}*W{excel_row},"")', lot["vii_usd"] if lot.get("vii_usd") is not None else "", kind="usd")
        # Purchase-date RBI (AR/AS): reference for Cost I in this variant (also shown for the excluded lot).
        acq_rbi = lot.get("acq_rbi") or {}
        put(zero_row, 43, acq_rbi.get("rate"), kind="rate")
        put(zero_row, 44, acq_rbi.get("date"), kind="date")

    ws.autofilter(5, 0, manual_row - 1, LAST_COL)
    validation_specs = [
        (4, SECURITY_TYPES, "Quoted securities in this report are equity shares."),
        (6, COUNTRIES, "Country of the established securities market."),
        (11, RESIDENTIAL, "Confirm residential status for the relevant acquisition year; not inferred from source files."),
    ]
    for col, values, prompt in validation_specs:
        ws.data_validation(6, col, manual_row - 1, col, {
            "validate": "list", "source": values, "ignore_blank": True,
            "input_title": "Select or confirm", "input_message": prompt,
            "error_title": "Choose a listed value", "error_message": "Select a value from the list or leave blank for review.", "error_type": "stop",
        })
    ws.data_validation(manual_row - 1, 16, manual_row - 1, 16, {
        "validate": "list", "source": sorted(set(stocks) | {lot["ticker"] for lot in lots}), "ignore_blank": True,
        "input_title": "Select or confirm", "input_message": "Optional manual row: select an available ticker; add source evidence before filing.",
        "error_title": "Choose a listed value", "error_message": "Select a value from the list or leave blank for review.", "error_type": "stop",
    })
    ws.conditional_format(6, 11, last_group_row - 1, 11, {"type": "blanks", "format": f["warn_wrap"]})
    ws.conditional_format(6, 29, last_group_row - 1, 29, {"type": "cell", "criteria": ">", "value": 0, "format": f["warn_money"]})
    wb.close()
    return {"output": output_path, "holder": holder, "lots": lots, "groups": groups, "detail_lots": detail, "fx": fx,
            "warnings": warnings, "manual_row": manual_row, "total_row": total_row,
            "stock_rows": sum(len(rows) for rows in stocks.values()), "rbi_rows": len(rbi_data), "sbi_rows": len(sbi_data),
            "detail_first_row": detail_first_row, "detail_last_row": detail_last_row, "last_row": detail_last_row}


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build the simplified one-sheet FADS 2026 Form 1 stock report.")
    parser.add_argument("--holder", default="", help="Holder name (required; no default is prefilled)")
    parser.add_argument("--source", action="store_true", help="Use the bundled inputs/ folder (default)")
    parser.add_argument("--input-dir", type=Path, help="Use an existing input folder as-is (broker/previous/market)")
    parser.add_argument("--output", type=Path, help="Output .xlsx path (default: output/FADS_2026_Single_Sheet_Report.xlsx)")
    parser.add_argument("--output-dir", type=Path, help="Output folder; filename is generated automatically")
    parser.add_argument("--market-dir", type=Path, help="Optional override folder for the three market workbooks")
    parser.add_argument("--broker-file", dest="broker_files", action="append", metavar="PATH", help="Explicit broker workbook to read (repeatable; overrides scanning inputs/broker/)")
    parser.add_argument("--prior-file", dest="prior_files", action="append", metavar="PATH", help="Optional prior workbook for column AE (repeatable)")
    args = parser.parse_args(argv)
    try:
        result = build_report(holder=args.holder, input_dir=args.input_dir, output=args.output,
                              output_dir=args.output_dir, market_dir=args.market_dir, use_source=args.source,
                              broker_files=args.broker_files, prior_files=args.prior_files)
    except (ReportError, OSError) as exc:
        parser.exit(2, f"Error: {exc}\n")
    print(f"Created: {result['output']}")
    print(f"Worksheet: {SHEET} | A1:{xl_col_to_name(LAST_COL)}{result['last_row']} | {len(result['groups'])} Form 1 group(s) | {len(result['lots'])} lots")
    for warning in result["warnings"]:
        print(f"Warning: {warning}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
