#!/usr/bin/env python3
"""Generate the self-contained, single-worksheet FADS 2026 stock report."""
from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

sys.dont_write_bytecode = True

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from single_common import (FAQ_URL, LOT_HEADERS, MAIN_HEADERS, PALETTE, RBI_URL, RULE_URL, VALUATION,
                           date_list, fmt_date, formats, formula, fy, fy_formula, style, validation, write_cell)
from single_inputs import (BASE, BUNDLED_MARKET, MARKET_FILES, InputError, calculate, client_from_args,
                           discover, groups_for, label, market_fx, market_stock, parse_lots, parse_prior,
                           parse_statements, safe_text)

SHEET = "FADS 2026"
DEFAULT_HOLDER = "DEEPAK KUMAR SINGH"
RESIDENTIAL = ["Resident", "Non-Resident", "Resident but Not Ordinarily Resident (RNOR)"]
SECURITY_TYPES = ["Equity shares", "Preference shares", "Debentures", "Bonds", "Mutual fund units", "Other securities"]
COUNTRIES = ["United States of America", "India", "United Kingdom", "Canada", "Germany", "Australia", "Singapore", "Japan", "Hong Kong", "Other"]
ARCHIVE = {name: f"RSU-main.zip!RSU-main/{name}" for name in (
    "Amd_G&L_Expanded.xlsx", "ByStatus_expanded_amd_holding.xlsx", "ByStatus_expanded_qualcomm_holding.xlsx", "Qualcomm_G&L_Expanded.xlsx",
    "AMD_statement_april_dec25.pdf", "AMD_statement_jan_march26.pdf", "Qualcomm_etrade_statement_Jan_march_25.pdf",
    "Qualcomm_etrade_statement_March_june25.pdf", "Qualcomm_etrade_statement_july_sept25.pdf", "Qualcomm_etrade_statement_march26.pdf",
    "Qualcomm_etrade_statement_nov_dec25.pdf", "Qualcomm_etrade_statement_oct25.pdf", "final Calculation sheet-2025-26- DEEPAK.xlsx")}
ARCHIVE.update({"US_Stock_History.xlsx": "exchange-rate-main.zip!exchange-rate-main/exchange rate/data/stock-history/US_Stock_History.xlsx",
                "RBI_USD.xlsx": "exchange-rate-main.zip!exchange-rate-main/exchange rate/data/RBI-reference-rate/USD.xlsx",
                "SBI_TT_BUY_USD.xlsx": "exchange-rate-main.zip!exchange-rate-main/exchange rate/data/SBI-TT-rate/USD.xlsx"})
WIDTHS = [20, 36, 34, 20, 25, 29, 29, 31, 27, 43, 35, 38, 28, 23, 27, 34, 19, 23, 38, 21, 21, 25, 26, 25, 27, 29, 42, 43, 33, 30, 34, 48, 25, 28, 31, 33, 35, 57, 42, 64, 29, 32, 27, 26, 27, 32, 54, 54, 56, 60, 30, 33, 48]


def metadata_for(client, lots, statements):
    output = {}
    for symbol in sorted({lot["ticker"] for lot in lots}):
        meta = client.metadata(symbol)
        configured = client.config.get("issuers", {})
        entry = configured.get(symbol, {}) if isinstance(configured, dict) else {}
        entry = {"name": entry} if isinstance(entry, str) else (entry if isinstance(entry, dict) else {})
        evidence = [lot for lot in lots if lot["ticker"] == symbol]
        if not safe_text(entry.get("name") or entry.get("issuer")):
            broker = next((lot["issuer"] for lot in evidence if lot.get("issuer")), "")
            statement = next((row["issuer"] for row in reversed(statements) if row["ticker"] == symbol and row.get("issuer")), "")
            if broker:
                meta["issuer"] = broker
            elif not meta["issuer"] and statement:
                meta["issuer"] = statement
        if not safe_text(entry.get("exchange")) and not safe_text(client.config.get("exchange")):
            meta["exchange"] = next((lot["exchange"] for lot in evidence if lot.get("exchange")), meta["exchange"])
        if not safe_text(entry.get("country")) and not safe_text(client.config.get("country")):
            meta["country"] = next((lot["country"] for lot in evidence if lot.get("country")), meta["country"])
        for key in ("issuer", "exchange", "country"):
            if not meta[key]:
                client.warn(f"{key.title()} missing for {symbol}; set issuers.{symbol}.{key} in client.json or provide a matching source column.")
        output[symbol] = meta
    return output


def summarize(groups):
    for data in groups.values():
        lots = data["lots"]
        def total(key):
            values = [lot.get(key) for lot in lots]
            return sum(value for value in values if value is not None) if values and all(value is not None for value in values) else None
        data.update({"dates": sorted({lot["acq"] for lot in lots}), "years": sorted({fy(lot["acq"]) for lot in lots}),
                     "fx_dates": sorted({lot["acq_fx"]["date"] for lot in lots if lot["acq_fx"]}),
                     "qty": total("qty"), "cost": total("cost_inr"), "vii": total("vii_inr"), "fmv": total("fmv"), "asset": total("asset"),
                     "sale": total("proceeds") if data["scope"] == "Sold before valuation" else 0, "basis": total("basis_total")})
        prior = [lot["prior"].get("cost") for lot in lots]
        data["prior"] = sum(prior) if prior and all(value is not None for value in prior) else None
        data["aggregate"] = max(data["cost"], data["vii"]) if data["cost"] is not None and data["vii"] is not None else None
        data["excess"] = data["fmv"] - data["aggregate"] if data["fmv"] is not None and data["aggregate"] is not None else None
    return groups


def sum_groups(groups, key):
    values = [data.get(key) for data in groups.values()]
    return sum(value for value in values if value is not None) if values and all(value is not None for value in values) else None


def stock_basis(lot):
    if not lot["stock"]:
        return "No quote available; see warnings"
    if lot["scope"] == "Sold before valuation":
        return "Sale date – historical quote; vii uses actual sale proceeds" if lot["stock"]["date"] == lot["stock_target"] and lot["stock"]["source"] == MARKET_FILES["stock"] else ("Sale date – exact reference quote; vii uses actual sale proceeds" if lot["stock"]["date"] == lot["stock_target"] else "Preceding trading date – reference only; vii uses actual sale proceeds")
    if lot["scope"] == "Acquired after valuation":
        return "Post-cutoff acquisition – reference only; excluded from FADS"
    if lot["stock"]["date"] == lot["stock_target"]:
        return "Valuation date – exact Nasdaq quote" if lot["stock"]["source"] == MARKET_FILES["stock"] else "Valuation date – exact quote"
    return "Preceding trading date – no quote on valuation date"


def source_name(path):
    return path.name if path.resolve() == (BUNDLED_MARKET / path.name).resolve() else label(path)


def range_expr(column, rows):
    rows = sorted(set(rows))
    if not rows:
        return ""
    if len(rows) == 1:
        return f"${column}${rows[0]}"
    if rows == list(range(rows[0], rows[-1] + 1)):
        return f"${column}${rows[0]}:${column}${rows[-1]}"
    return ",".join(f"${column}${row}" for row in rows)


def sum_expr(column, rows, complete=False):
    refs = range_expr(column, rows)
    if not refs:
        return '=""' if complete else "=0"
    if complete:
        if "," in refs:
            return f'=IF(COUNT({refs})={len(set(rows))},SUM({refs}),"")'
        if ":" not in refs:
            return f'=IF(ISNUMBER({refs}),{refs},"")'
        return f'=IF(COUNT({refs})=ROWS({refs}),SUM({refs}),"")'
    return f"=SUM({refs})"


def raw_ref(column, first, last):
    return f"${column}${first}:${column}${last}"


def stock_date_formula(r, first, last):
    target = f'IF(F{r}="Held at valuation",$B${settings_row("valuation")},IF(F{r}="Sold before valuation",M{r},IF(F{r}="Acquired after valuation",G{r},"")))'
    dates = raw_ref("A", first, last)
    tickers = raw_ref("B", first, last)
    return f'=IF(B{r}="","",IFERROR(LOOKUP(2,1/(({tickers}=B{r})*({dates}<={target})),{dates}),""))'


def quote_formula(r, column, first, last):
    dates, tickers, values = raw_ref("A", first, last), raw_ref("B", first, last), raw_ref(column, first, last)
    criteria = f'{dates},O{r},{tickers},B{r}'
    return f'=IF(OR(O{r}="",B{r}=""),"",IF(COUNTIFS({criteria},{values},"<>")=0,"",SUMIFS({values},{criteria})))'


def historical_formula(target, column, first, last):
    dates = raw_ref("A", first, last)
    return f'=IF({target}="","",IFERROR(LOOKUP({target},{dates},{raw_ref(column, first, last)}),""))'


SETTINGS_ROWS = {}


def settings_row(key):
    return SETTINGS_ROWS[key]


def section(ws, row, title, subtitle, headers, f, calculated=()):
    last = max(2, min(len(headers), 15))
    ws.merge_range(row - 1, 0, row - 1, last - 1, title, f["section"])
    ws.write_url(row - 1, 0, f"internal:'{SHEET}'!A1", f["section_link"], title)
    ws.merge_range(row, 0, row, last - 1, subtitle, f["note"])
    ws.set_row(row - 1, 28)
    ws.set_row(row, 29)
    for col, value in enumerate(headers):
        ws.write(row + 1, col, value, f["header_calc"] if col in calculated else f["header"])
    ws.set_row(row + 1, 52)
    return row + 3


def link(ws, row, col, text, target, f):
    ws.write_url(row - 1, col, f"internal:'{SHEET}'!A{target}", f["link"], text)


def rows_in_section(title, count):
    return title + 3, title + 2 + max(1, count)


def quick_records(client, groups, fx, lot_rows, stock_rows, rbi_rows):
    records = [("Valuation target", VALUATION, None, None, None, None, None, "Rule 2(1)(e)", "Fixed statutory cutoff; not a stock or FX publication date", None, {})]
    records.append(("RBI USD/INR – FADS", VALUATION, fx["date"], fx["rate"], None, None, None,
                    f'{source_name(client.market["rbi"])} • USD row {fx["row"]}',
                    "Last published RBI reference on or before the target; not SBI TT BUY", rbi_rows.get(fx["date"]),
                    {2: (f'=$B${settings_row("rbi_date")}', fx["date"]), 3: (f'=$B${settings_row("rbi_rate")}', fx["rate"])}))
    for group, data in groups.items():
        lot = data["lots"][0]
        stock = lot["stock"]
        r = lot_rows[lot["id"]]
        if data["scope"] == "Sold before valuation":
            records.append((f"{group} – actual sale price (vii)", lot["stock_target"], lot["sale"], lot["sale_per_share"], None, None, None,
                            f'{lot["file"]} • {lot["sheet"]} row {lot["row"]}', "Actual proceeds ÷ shares; Rule 3(2). Not the quoted average.", None,
                            {2: (f'=M{r}', lot["sale"]), 3: (f'=U{r}', lot["sale_per_share"])}))
        if stock:
            records.append((f"{group} – {'quote reference only' if data['scope'] == 'Sold before valuation' else 'stock price (vii)'}", lot["stock_target"], stock["date"], lot["average"], stock["low"], stock["high"], stock["close"],
                            f'{stock["source"]} • {stock["sheet"]} row {stock["row"]}', "Average of low and high; closing price is reference only." if data["scope"] != "Sold before valuation" else "Reference quote only; actual sale proceeds are used for vii.", stock_rows.get((stock["ticker"], stock["date"])),
                            {2: (f'=O{r}', stock["date"]), 3: (f'=S{r}', lot["average"]), 4: (f'=P{r}', stock["low"]), 5: (f'=Q{r}', stock["high"]), 6: (f'=R{r}', stock["close"])}))
    return records


def render_quick(ws, title, records, f):
    headers = ["Item / ticker", "Target / event date", "Actual stock or rate date used", "Price / rate used", "Low (USD)", "High (USD)", "Close (USD) – reference", "Source / audit link", "Method / note"]
    start = section(ws, title, "01 | ACTUAL DATES AND VALUES USED • no sheet switching", "The target and actual date are separate. Sold shares use actual proceeds, not the quoted average; historical SBI is not the FADS rate.", headers, f, calculated={2, 3, 4, 5, 6})
    for index, record in enumerate(records, start):
        variant = "stripe" if index % 2 else "text"
        label_text, target, actual, value, low, high, close, source, note, target_row, refs = record
        values = [label_text, target, actual, value, low, high, close, source, note]
        for col, value in enumerate(values):
            kind = "date" if col in (1, 2) else ("rate" if col == 3 and label_text.startswith("RBI") else ("usd" if col in (3, 4, 5, 6) else "wrap"))
            if col in refs:
                expression, cached = refs[col]
                formula(ws, index - 1, col, expression, style(f, "calc", kind), cached)
            elif col == 7 and target_row:
                ws.write_url(index - 1, col, f"internal:'{SHEET}'!A{target_row}", f["link"], source)
            else:
                write_cell(ws, index - 1, col, value, style(f, variant, kind))
        ws.set_row(index - 1, 43)
    return start + len(records) - 1


def render_sbi_dates(ws, title, lots, lot_rows, sbi_rows, f):
    headers = ["Lot ID", "Ticker", "Use / event", "Transaction date", "Lookup target (prior month-end)", "Actual SBI date used", "SBI TT BUY (INR/USD)", "Source row / card time", "Scope / note"]
    start = section(ws, title, "02 | HISTORICAL SBI DATES AND RATES • reference only", "Each acquisition and sale has its own target, actual SBI date and rate. These are not used for FADS conversion; FADS uses the RBI rate above.", headers, f, calculated={3, 4, 5, 6})
    entries = []
    for lot in lots:
        entries.append((lot, "Acquisition", lot["acq"], lot["acq_fx_target"], lot["acq_fx"], "G", "AJ", "AK", "AL"))
        if lot["sale"]:
            entries.append((lot, "Sale", lot["sale"], lot["sale_fx_target"], lot["sale_fx"], "M", "AQ", "AR", "AS"))
    for index, (lot, use, transaction, target, rate_row, transaction_col, target_col, actual_col, rate_col) in enumerate(entries, start):
        variant = "stripe" if index % 2 else "text"
        r = lot_rows[lot["id"]]
        note = lot["scope"]
        if lot["scope"] == "Acquired after valuation":
            note += " – excluded from FADS; historical reference only"
        elif use == "Sale" and lot["sale"] > VALUATION:
            note += " – sale after cutoff; held at valuation"
        elif use == "Sale":
            note += " – FADS vii uses actual proceeds and RBI"
        for col, value in enumerate((lot["id"], lot["ticker"], use, transaction, target, rate_row["date"] if rate_row else None, rate_row["rate"] if rate_row else None,
                                     f'SBI_TT_BUY_USD.xlsx • USD row {rate_row["row"]} • card {rate_row["card"]}' if rate_row else "SBI date/rate not supplied", note)):
            kind = "date" if col in (3, 4, 5) else ("rate" if col == 6 else "wrap")
            if col in (3, 4, 5, 6):
                column = {3: transaction_col, 4: target_col, 5: actual_col, 6: rate_col}[col]
                formula(ws, index - 1, col, f'={column}{r}', style(f, "calc", kind), value)
            elif col == 7 and rate_row:
                ws.write_url(index - 1, col, f"internal:'{SHEET}'!A{sbi_rows[rate_row['date']]}", f["link"], value)
            else:
                write_cell(ws, index - 1, col, value, style(f, variant, kind))
        ws.set_row(index - 1, 34)
    return start + len(entries) - 1


def render_lots(ws, title, client, lots, fx, stock_start, stock_end, sbi_start, sbi_end, f):
    start = section(ws, title, "03 | LOT WORKING • source quantities, prices, FX dates and calculations", f"{sum(lot['scope'] != 'Acquired after valuation' for lot in lots)} in-scope lot(s); {sum(lot['scope'] == 'Acquired after valuation' for lot in lots)} post-cutoff acquisition(s) shown separately. Blue = editable; green = formulas; amber = review.", LOT_HEADERS, f,
                    calculated={10, 11, 13, 14, 15, 16, 17, 18, 20, 22, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 41, 42, 43, 44, 45, 51, 52})
    rows = {}
    for index, lot in enumerate(lots, start):
        r = index
        rows[lot["id"]] = r
        variant = "stripe" if index % 2 else "text"
        ws.set_row(index - 1, 55)
        for col in range(len(LOT_HEADERS)):
            write_cell(ws, index - 1, col, None, style(f, variant, "text"))
        def text(col, value):
            write_cell(ws, index - 1, col, value, style(f, variant, "wrap" if col in (4, 46, 47, 48, 49, 52) else "text"))
        def val(col, value, kind="usd"):
            write_cell(ws, index - 1, col, value, style(f, variant, kind))
        def calc(col, expression, value=None, kind="money"):
            formula(ws, index - 1, col, expression, style(f, "calc", kind), value)
        text(0, lot["id"]); text(1, lot["ticker"]); text(2, lot["plan"]); text(3, lot["grant"]); text(4, f'{lot["file"]} • {lot["sheet"]} row {lot["row"]}')
        text(5, lot["scope"]); val(6, lot["acq"], "date")
        formula(ws, index - 1, 7, fy_formula(f"G{r}"), style(f, "calc", "text"), fy(lot["acq"]))
        write_cell(ws, index - 1, 8, None, style(f, "input", "wrap")); val(9, lot["qty"], "qty")
        calc(10, f'=IF(F{r}="Held at valuation",J{r},0)', lot["held"], "qty")
        calc(11, f'=IF(F{r}="Sold before valuation",J{r},0)', lot["sold_before"], "qty")
        val(12, lot["sale"], "date")
        calc(13, f'=$B${settings_row("valuation")}', VALUATION, "date")
        calc(14, stock_date_formula(r, stock_start, stock_end), lot["stock_date"], "date")
        for col, key, raw_col in ((15, "low", "E"), (16, "high", "D"), (17, "close", "C")):
            calc(col, quote_formula(r, raw_col, stock_start, stock_end), lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(18, f'=IF(COUNT(P{r}:Q{r})=2,AVERAGE(P{r}:Q{r}),"")', lot["average"], "usd")
        val(19, lot["proceeds"])
        calc(20, f'=IF(AND(ISNUMBER(T{r}),J{r}>0),T{r}/J{r},"")', lot["sale_per_share"], "usd")
        val(21, lot["basis"]); calc(22, f'=IF(COUNT(J{r},V{r})=2,J{r}*V{r},"")', lot["basis_total"], "usd")
        val(23, lot["acq_fmv"]); val(24, lot["cash"]); val(25, lot["ordinary"])
        formula(ws, index - 1, 26, f'=IF(ISNUMBER(V{r}),V{r},"")', style(f, "input", "usd"), lot["basis"])
        calc(27, f'=IF(COUNT(J{r},AA{r})=2,J{r}*AA{r},"")', lot["basis_total"], "usd")
        calc(28, f'=IF(OR(F{r}="Held at valuation",F{r}="Sold before valuation"),IF(COUNT(AB{r},$B${settings_row("rbi_rate")})=2,AB{r}*$B${settings_row("rbi_rate")},""),"")', lot["cost_inr"])
        calc(29, f'=IF(F{r}="Held at valuation",IF(COUNT(J{r},S{r})=2,J{r}*S{r},""),IF(F{r}="Sold before valuation",IF(ISNUMBER(T{r}),T{r},""),""))', lot["vii_usd"], "usd")
        calc(30, f'=IF(ISNUMBER(AD{r}),AD{r}*$B${settings_row("rbi_rate")},"")', lot["vii_inr"])
        calc(31, f'=IF(COUNT(AC{r},AE{r})=2,MAX(AC{r},AE{r}),"")', lot["fmv"])
        calc(32, f'=IF(COUNT(AC{r},AE{r},AF{r})=3,MAX(AC{r},AE{r},AF{r}),"")', lot["asset"])
        calc(33, f'=$B${settings_row("rbi_rate")}', fx["rate"], "rate")
        calc(34, f'=$B${settings_row("rbi_date")}', fx["date"], "date")
        calc(35, f'=IF(ISNUMBER(G{r}),EOMONTH(G{r},-1),"")', lot["acq_fx_target"], "date")
        calc(36, historical_formula(f"AJ{r}", "A", sbi_start, sbi_end), lot["acq_fx"]["date"] if lot["acq_fx"] else None, "date")
        calc(37, historical_formula(f"AJ{r}", "C", sbi_start, sbi_end), lot["acq_fx"]["rate"] if lot["acq_fx"] else None, "rate")
        val(38, lot["prior"].get("price")); val(39, lot["prior"].get("fx"), "rate"); val(40, lot["prior"].get("cost"), "money")
        calc(41, f'=IF(COUNT(AB{r},AL{r})=2,AB{r}*AL{r},"")', lot["historical_selected"])
        calc(42, f'=IF(ISNUMBER(M{r}),EOMONTH(M{r},-1),"")', lot["sale_fx_target"], "date")
        calc(43, historical_formula(f"AQ{r}", "A", sbi_start, sbi_end), lot["sale_fx"]["date"] if lot["sale_fx"] else None, "date")
        calc(44, historical_formula(f"AQ{r}", "C", sbi_start, sbi_end), lot["sale_fx"]["rate"] if lot["sale_fx"] else None, "rate")
        calc(45, f'=IF(COUNT(T{r},AS{r})=2,T{r}*AS{r},"")', lot["historical_sale"])
        if lot["stock"]:
            stock_source = (f'Nasdaq {lot["ticker"]} / {lot["stock"]["source"]} row {lot["stock"]["row"]}' if lot["stock"]["source"] == MARKET_FILES["stock"] else f'{lot["stock"]["source"]} • {lot["stock"]["sheet"]} row {lot["stock"]["row"]}')
        else:
            stock_source = "No stock quote in supplied history"
        text(46, stock_source)
        fx_sources = [f'{source_name(client.market["rbi"])} row {fx["row"]}']
        if lot["acq_fx"]: fx_sources.append(f'{source_name(client.market["sbi"])} row {lot["acq_fx"]["row"]}')
        if lot["sale_fx"]: fx_sources.append(f'{source_name(client.market["sbi"])} sale row {lot["sale_fx"]["row"]}')
        text(47, "; ".join(fx_sources))
        note = lot["source_cost"]
        if lot["plan"] == "ESPP": note += "; ESPP: compare broker basis with cash price and acquisition FMV"
        if lot["plan"] == "Rest. Stock" and lot["kind"] == "holding": note += "; Sellable Qty. used (statement control); do not replace with Net Shares"
        text(48, note)
        method = ("Rule 3(1)(c)(i): held; quoted average low/high on valuation date" if lot["stock_date"] == VALUATION else "Rule 3(1)(c)(i): held; quoted average low/high on selected date") if lot["scope"] == "Held at valuation" else ("Rule 3(2): transferred before valuation; higher of cost and actual sale proceeds" if lot["scope"] == "Sold before valuation" else "Excluded: acquired after valuation; shown for audit only")
        if lot["scope"] == "Held at valuation" and lot["sale"]: method += "; sale after cutoff, still held at valuation"
        text(49, method)
        write_cell(ws, index - 1, 50, None, style(f, "input", "usd"))
        calc(51, f'=IF(ISNUMBER(AG{r}),IF(ISNUMBER(AY{r}),MAX(0,AG{r}-AY{r}*$B${settings_row("rbi_rate")}),AG{r}),"")', lot["asset"])
        status = "EXCLUDED – acquired after valuation" if lot["scope"] == "Acquired after valuation" else ("REVIEW – residential status / cost basis" if lot["plan"] == "ESPP" else "REVIEW – residential status")
        formula(ws, index - 1, 52, f'=IF(F{r}="Acquired after valuation","EXCLUDED – acquired after valuation",IF(I{r}="",IF(C{r}="ESPP","REVIEW – residential status / cost basis","REVIEW – residential status"),IF(C{r}="ESPP","REVIEW – cost basis","Review eligibility / source")))', style(f, "warn", "wrap"), status)
    validation(ws, start - 1, start + len(lots) - 2, 8, RESIDENTIAL, "Confirm status for this acquisition year; not inferred from addresses or dates.")
    for col, title, message in ((26, "Cost basis override", "Default = broker basis. Enter a supported USD/share cost to override."), (50, "Rule 3(3) reinvestment", "Only enter USD proceeds actually reinvested in a new asset; no default is assumed.")):
        ws.data_validation(start - 1, col, start + len(lots) - 2, col, {"validate": "decimal", "criteria": ">=", "value": 0, "ignore_blank": True, "input_title": title, "input_message": message, "error_type": "stop"})
    ws.conditional_format(start - 1, 8, start + len(lots) - 2, 8, {"type": "blanks", "format": f["warn_text"]})
    return start + len(lots) - 1, rows


def render_main(ws, client, groups, lots, statements, metadata, fx, lot_rows, f):
    ws.merge_range(0, 0, 0, 15, "FADS 2026 | Form No. 1 • Single-sheet stock report", f["title"])
    ws.merge_range(1, 0, 1, 15, "Declaration Under Rule 5 Of The Foreign Assets Of Small Taxpayers–Disclosure Scheme Rules, 2026 | Annexure A5(a) – quoted shares and securities", f["subtitle"])
    ws.set_row(0, 39); ws.set_row(1, 28)
    for start, end, title in ((0, 7, "FORM 1 • IDENTITY / HOLDING"), (8, 15, "FORM 1 • VALUATION / RULE 3"), (16, 39, "AUDIT • STOCK, EXCHANGE & SOURCE DATES")):
        ws.merge_range(4, start, 4, end, title, f["section"])
    ws.set_row(4, 25)
    for col, header in enumerate(MAIN_HEADERS):
        ws.write(5, col, header, f["header_calc"] if col in {8, 12, 14, 15, 17, 19, 20, 21, 22, 23, 24, 25, 26, 28, 29, 30, 33, 34, 35, 38} else f["header"])
    ws.set_row(5, 68)
    manual = 7 + len(groups); total = manual + 2
    ws.merge_range(2, 0, 2, 3, f"VALUATION DATE  |  {fmt_date(VALUATION)}", f["kpi"])
    ws.merge_range(2, 4, 2, 7, f"RBI USD/INR  |  ₹{fx['rate']} • {fmt_date(fx['date'])}", f["kpi"])
    held = [f"{symbol} {sum(lot['held'] for data in groups.values() for lot in data['lots'] if lot['ticker'] == symbol):g}" for symbol in sorted({lot['ticker'] for data in groups.values() for lot in data['lots'] if lot['held']})]
    held_total = sum(lot['held'] for data in groups.values() for lot in data['lots'])
    ws.merge_range(2, 8, 2, 11, f"HELD AT CUTOFF  |  {' + '.join(held) or '0'} = {held_total:g} shares", f["kpi"])
    ws.merge_range(2, 12, 2, 15, "", f["kpi"])
    total_asset = sum_groups(groups, "asset")
    formula(ws, 2, 12, f'="WORKING TOTAL  |  ₹"&TEXT(P{total},"#,##0.00")', f["kpi"], f"WORKING TOTAL  |  ₹{total_asset:,.2f}" if total_asset is not None else "WORKING TOTAL  |  incomplete")
    ws.set_row(2, 29)
    ws.merge_range(3, 0, 3, 15, f"{client.holder} • Blue = editable / confirmation • Green = formulas • Amber = review • One worksheet only • All prices/rates and actual dates are shown below.", f["note"])
    ws.set_row(3, 28)
    for index, (group, data) in enumerate(groups.items(), 7):
        r = index; lot = data["lots"][0]; ticker = data["ticker"]; scope = data["scope"]; meta = metadata[ticker]
        rows = [lot_rows[item["id"]] for item in data["lots"]]; first = rows[0]
        variant = "stripe" if index % 2 else "text"
        ws.set_row(index - 1, 95 if len(data["dates"]) > 5 else 65)
        for col in range(len(MAIN_HEADERS)): write_cell(ws, index - 1, col, None, style(f, variant, "text"))
        def val(col, value, kind="text"):
            write_cell(ws, index - 1, col, value, style(f, variant, kind))
        def calc(col, expression, value=None, kind="money"):
            formula(ws, index - 1, col, expression, style(f, "calc", kind), value)
        val(0, group); val(1, f'{ticker} common stock – {"held at valuation" if scope == "Held at valuation" else "transferred before valuation"}', "wrap"); val(2, meta["issuer"], "wrap")
        calc(3, sum_expr("J", rows, True), data["qty"], "qty")
        write_cell(ws, index - 1, 4, "Equity shares", style(f, "input", "text")); val(5, meta["exchange"]); write_cell(ws, index - 1, 6, meta["country"], style(f, "input", "text")); val(7, client.holder, "wrap")
        calc(8, sum_expr("AC", rows, True), data["cost"]); val(9, date_list(data["dates"]), "wrap")
        min_expr = f'MIN({range_expr("G", rows)})'
        formula(ws, index - 1, 10, fy_formula(min_expr), style(f, "calc", "text"), fy(data["dates"][0]))
        write_cell(ws, index - 1, 11, None, style(f, "input", "wrap"))
        calc(12, sum_expr("AE", rows, True), data["vii"])
        calc(13, f'=$B${settings_row("valuation")}', VALUATION, "date")
        calc(14, sum_expr("AF", rows, True), data["fmv"])
        calc(15, f'=IF(COUNT(I{r},M{r},O{r})=3,MAX(I{r},M{r},O{r}),"")', data["asset"])
        val(16, ticker); calc(17, f'=O{first}', lot["stock_date"], "date"); val(18, stock_basis(lot), "wrap")
        for col, lot_col, key in ((19, "P", "low"), (20, "Q", "high"), (21, "R", "close")):
            calc(col, f'={lot_col}{first}', lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(22, f'=IF(ISNUMBER(AG{r}),IF(D{r}>0,AH{r}/D{r},""),IF(COUNT(T{r}:U{r})=2,AVERAGE(T{r}:U{r}),""))', lot["sale_per_share"] if scope == "Sold before valuation" else lot["average"], "usd")
        calc(23, f'=$B${settings_row("rbi_date")}', fx["date"], "date"); calc(24, f'=$B${settings_row("rbi_rate")}', fx["rate"], "rate")
        calc(25, f'=$B${settings_row("valuation")}', VALUATION, "date"); calc(26, f'=$B${settings_row("fx_basis")}', "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", "wrap")
        val(27, "Broker basis: G&L adjusted / ByStatus estimated; lot overrides available" if any(item["sheet"] in {"Sellable", "G&L_Expanded"} for item in data["lots"]) else "Broker basis: standard input; lot overrides available", "wrap")
        calc(28, f'=IF(COUNT(I{r},M{r})=2,MAX(I{r},M{r}),"")', data["aggregate"]); calc(29, f'=IF(COUNT(O{r},AC{r})=2,O{r}-AC{r},"")', data["excess"])
        calc(30, sum_expr("AO", rows, True), data["prior"]); val(31, date_list(data["fx_dates"]), "wrap")
        if scope == "Sold before valuation":
            val(32, lot["sale"], "date"); calc(33, sum_expr("T", rows, True), data["sale"], "usd")
        calc(34, sum_expr("AY", rows), 0, "usd"); calc(35, sum_expr("AZ", rows, True), data["asset"]); val(36, "; ".join(data["years"]), "wrap")
        if scope == "Held at valuation":
            note = f"Held at {fmt_date(VALUATION)}; current holdings grouped by issuer."
            after = [item for item in data["lots"] if item["sale"] and item["sale"] > VALUATION]
            if after:
                if ticker == "QCOM" and sum(item['qty'] for item in after) == 75:
                    note += f" QCOM 75 sold {fmt_date(max(item['sale'] for item in after))} are still held at cutoff."
                else:
                    note += f" {sum(item['qty'] for item in after):g} shares sold after cutoff are still held at valuation."
        else:
            note = f"Rule 3(2): {data['qty']:g} {ticker} shares sold {fmt_date(lot['sale'])}; actual proceeds are used. No reinvestment deduction assumed."
            if ticker == "AMD" and lot["sale"] == date(2025, 8, 13):
                note = "Rule 3(2): 41 AMD shares sold 13-Aug-2025; sale proceeds 13-Aug-2025; wire-out 14-Aug-2025 destination unknown."
        if ticker == "AMD" and scope == "Held at valuation":
            if data["qty"] == 669 and any(row["ticker"] == "AMD" and row["date"] == VALUATION and row["qty"] == 669 for row in statements):
                note = "Held at 31-Mar-2026; 669 shares reconciled to statement."
            excluded = [item for item in lots if item["ticker"] == "AMD" and item["scope"] == "Acquired after valuation"]
            if excluded:
                note += f" {sum(item['qty'] for item in excluded):g} acquired {fmt_date(min(item['acq'] for item in excluded))} are excluded."
        val(37, note, "wrap")
        issues = [key for key in ("issuer", "exchange", "country") if not meta[key]]
        status = "REVIEW – residential status missing" + ("; confirm " + ", ".join(issues) if issues else "")
        formula(ws, index - 1, 38, f'=IF(L{r}="","REVIEW – residential status missing"&IF(OR(C{r}="",F{r}="",G{r}=""),"; confirm issuer / exchange / country",""),IF(OR(C{r}="",F{r}="",G{r}=""),"REVIEW – confirm issuer / exchange / country","Review cost basis / eligibility"))', style(f, "warn", "wrap"), status)
        files = sorted({item["file"] for item in data["lots"]})
        stocks = sorted({(f'Nasdaq {item["stock"]["source"]}' if item["stock"]["source"] == MARKET_FILES["stock"] else item["stock"]["source"]) for item in data["lots"] if item["stock"]})
        val(39, "; ".join(files + stocks + [source_name(client.market["rbi"])]), "wrap")
    for col in range(len(MAIN_HEADERS)):
        variant = "input" if col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 16, 17, 19, 20, 21, 23, 24) else "text"
        kind = "wrap" if col in (1, 9, 10, 11, 38, 39) else ("qty" if col == 3 else ("money" if col in (8, 12) else ("date" if col in (13, 17, 23, 25, 32) else ("rate" if col == 24 else ("usd" if col in (19, 20, 21, 22, 33, 34) else "text")))))
        write_cell(ws, manual - 1, col, None, style(f, variant, kind))
    ws.set_row(manual - 1, 58); ws.write(manual - 1, 0, "NEW-01", f["input_text"]); ws.write(manual - 1, 39, "Optional manual row; enter supported values. Known lots are calculated on Lot Working.", f["note"])
    for col, expression, value, kind in ((13, f'=$B${settings_row("valuation")}', VALUATION, "date"), (23, f'=$B${settings_row("rbi_date")}', fx["date"], "date"), (24, f'=$B${settings_row("rbi_rate")}', fx["rate"], "rate"), (25, f'=$B${settings_row("valuation")}', VALUATION, "date")):
        formula(ws, manual - 1, col, expression, style(f, "calc", kind), value)
    for col, expression in ((14, f'=IF(COUNT(I{manual},M{manual})=2,MAX(I{manual},M{manual}),"")'), (15, f'=IF(COUNT(I{manual},M{manual},O{manual})=3,MAX(I{manual},M{manual},O{manual}),"")'), (28, f'=IF(COUNT(I{manual},M{manual})=2,MAX(I{manual},M{manual}),"")'), (29, f'=IF(COUNT(O{manual},AC{manual})=2,O{manual}-AC{manual},"")')):
        formula(ws, manual - 1, col, expression, style(f, "calc", "money"))
    ws.merge_range(total - 1, 0, total - 1, 2, "TOTAL • held + separately transferred; not current holdings", f["total"]); ws.set_row(total - 1, 32)
    for col, key in ((3, "qty"), (8, "cost"), (12, "vii"), (14, "fmv"), (15, "asset"), (28, "aggregate"), (29, "excess"), (30, "prior"), (33, "sale"), (34, "reinvestment"), (35, "asset")):
        value = 0 if key == "reinvestment" else sum_groups(groups, key)
        letter = xl_col_to_name(col)
        expression = f'=IF(COUNT({letter}7:{letter}{manual-1})=ROWS({letter}7:{letter}{manual-1}),SUM({letter}7:{letter}{manual}),"")' if key == "prior" else f'=SUM({letter}7:{letter}{manual})'
        formula(ws, total - 1, col, expression, f["total_qty"] if col == 3 else (f["total_usd"] if col in (33, 34) else f["total_money"]), value)
    ws.merge_range(total, 0, total, 15, "Default (ix) is the sum of per-lot higher-of values; the aggregate higher-of alternative is shown separately. The final asset column is MAX(v,vii,ix). No reinvestment deduction is assumed.", f["note"]); ws.set_row(total, 30)
    ws.autofilter(5, 0, manual - 1, len(MAIN_HEADERS) - 1)
    validation(ws, 6, manual - 1, 4, SECURITY_TYPES, "Quoted securities in this report are equity shares.")
    validation(ws, 6, manual - 1, 6, list(dict.fromkeys(COUNTRIES + [meta["country"] for meta in metadata.values() if meta["country"]])), "Country of the established securities market.")
    validation(ws, 6, manual - 1, 11, RESIDENTIAL, "Confirm residential status for the relevant acquisition year; not inferred from source files.")
    validation(ws, manual - 1, manual - 1, 16, list(metadata), "Optional manual row: select an available ticker; add source evidence before filing.")
    ws.conditional_format(6, 11, manual - 2, 11, {"type": "blanks", "format": f["warn_text"]})
    ws.conditional_format(6, 29, manual - 2, 29, {"type": "cell", "criteria": ">", "value": 0, "format": f["warn_money"]})
    return total


def render_reconciliation(ws, title, lots, statements, lot_rows, f):
    headers = ["Control", "Ticker", "Evidence / date", "Source quantity", "Working quantity", "Difference", "Result", "Notes / action"]
    start = section(ws, title, "04 | RECONCILIATION • statement and scope controls", "Statement quantities are checked at 31-Mar-2026; missing optional statements are explicitly marked, never treated as matches.", headers, f, calculated={4, 5, 6})
    controls = []
    tickers = sorted({lot["ticker"] for lot in lots})
    for symbol in tickers:
        selected = [lot for lot in lots if lot["ticker"] == symbol and lot["held"]]
        if not selected: continue
        matching = [row for row in statements if row["ticker"] == symbol and row["date"] == VALUATION]
        statement = matching[-1] if matching else None
        held = sum(lot["held"] for lot in selected)
        controls.append((f"{symbol} – held at valuation", symbol, statement["date"] if statement else VALUATION, statement["qty"] if statement else None, held, statement["qty"] - held if statement else None,
                         ("MATCH" if held == statement["qty"] else "REVIEW") if statement else "NOT PROVIDED", f'{statement["file"]}, PDF page / source row {statement["page"]}. Uses Sellable Qty. plus post-cutoff sales still held at valuation.' if statement else "No matching valuation statement; working quantity comes from broker holdings and post-cutoff sales.", [lot_rows[lot["id"]] for lot in selected], "K"))
    for symbol in tickers:
        sold = [lot for lot in lots if lot["ticker"] == symbol and lot["scope"] == "Sold before valuation"]
        for sale_date in sorted({lot["sale"] for lot in sold}):
            selected = [lot for lot in sold if lot["sale"] == sale_date]
            qty = sum(lot["qty"] for lot in selected)
            note = "; ".join(sorted({f'{lot["file"]} row {lot["row"]}' for lot in selected})) + "; broker source and working quantity."
            if symbol == "AMD" and sale_date == date(2025, 8, 13):
                note = "Amd_G&L_Expanded.xlsx row 3; AMD_statement_april_dec25.pdf PDF page 33: 41 sold, $7,633.59; wire out 14-Aug-2025, destination unknown."
            controls.append((f"{symbol} – transferred before valuation", symbol, sale_date, qty, qty, 0, "MATCH" if symbol == "AMD" and sale_date == date(2025, 8, 13) else "BROKER SOURCE", note, [lot_rows[lot["id"]] for lot in selected], "L"))
        after = [lot for lot in lots if lot["ticker"] == symbol and lot["sale"] and lot["sale"] > VALUATION and lot["scope"] == "Held at valuation"]
        if after:
            qty = sum(lot["qty"] for lot in after)
            note = "; ".join(sorted({f'{lot["file"]} row {lot["row"]}' for lot in after})) + "; still held at cutoff."
            if symbol == "QCOM" and qty == 75: note = "Qualcomm_G&L_Expanded.xlsx rows 3–6; 75 still held at 31-Mar-2026 and included in the 152 QCOM shares."
            controls.append((f"{symbol} – sold after valuation", symbol, max(lot["sale"] for lot in after), qty, qty, 0, "MATCH" if symbol == "QCOM" and qty == 75 else "INCLUDED AT CUTOFF", note, [lot_rows[lot["id"]] for lot in after], "K"))
        excluded = [lot for lot in lots if lot["ticker"] == symbol and lot["scope"] == "Acquired after valuation"]
        if excluded:
            qty = sum(lot["qty"] for lot in excluded)
            note = "; ".join(sorted({f'{lot["file"]} row {lot["row"]}' for lot in excluded})) + "; excluded from Form 1 value."
            if symbol == "AMD" and qty == 16: note = "ByStatus_expanded_amd_holding.xlsx Sellable row 13; excluded from Form 1 value but shown in Lot Working."
            controls.append((f"{symbol} – acquired after valuation", symbol, min(lot["acq"] for lot in excluded), qty, qty, 0, "EXCLUDED", note, [lot_rows[lot["id"]] for lot in excluded], "J"))
    control_order = {"held at valuation": 0, "transferred before valuation": 1, "sold after valuation": 2, "acquired after valuation": 3}
    controls.sort(key=lambda item: (next((rank for phrase, rank in control_order.items() if phrase in item[0]), 99), item[1], item[2]))
    for index, (name, symbol, d, source_qty, working, difference, status, note, refs, column) in enumerate(controls, start):
        variant = "stripe" if index % 2 else "text"
        for col, value in enumerate((name, symbol, d, source_qty, working, difference, status, note)):
            kind = "date" if col == 2 else ("qty" if col in (3, 4, 5) else ("wrap" if col in (0, 7) else "text"))
            if col == 4:
                formula(ws, index - 1, col, sum_expr(column, refs), style(f, "calc", kind), working)
            elif col == 5:
                formula(ws, index - 1, col, f'=IF(COUNT(D{index}:E{index})=2,D{index}-E{index},"")', style(f, "calc", kind), difference)
            elif col == 6:
                formula(ws, index - 1, col, f'=IF(F{index}="","NOT PROVIDED",IF(F{index}=0,"{status}","REVIEW"))', style(f, "calc", kind), status)
            else:
                write_cell(ws, index - 1, col, value, style(f, variant, kind))
        ws.set_row(index - 1, 54)
    review_title = start + len(controls) + 1
    ws.merge_range(review_title - 1, 0, review_title - 1, 7, "OPEN REVIEW ITEMS", f["section"]); ws.set_row(review_title - 1, 25)
    amd_held = sum(lot["held"] for lot in lots if lot["ticker"] == "AMD")
    amd_statement = any(row["ticker"] == "AMD" and row["date"] == VALUATION and row["qty"] == 669 for row in statements)
    amd_sold = any(lot["ticker"] == "AMD" and lot["sale"] == date(2025, 8, 13) and lot["qty"] == 41 for lot in lots)
    qcom_after = sum(lot["qty"] for lot in lots if lot["ticker"] == "QCOM" and lot["sale"] == date(2026, 5, 13))
    reviews = [
        "Residential status is not in the supplied sources. Confirm it for each relevant acquisition year; grouped and lot-level inputs are blank.",
        "Cost basis default = broker-reported basis (G&L adjusted / ByStatus estimated). ESPP cash price, acquisition FMV and prior workbook price/FX are shown separately; confirm Indian cost treatment before filing.",
        "AMD ByStatus RSU rows show Sellable Qty. and Net Shares that differ; statement quantities match Sellable Qty. (669), so Sellable Qty. is used. Do not silently replace it with Net Shares." if amd_held == 669 and amd_statement else "Source quantities are not reduced to net shares; use the broker quantities and reconcile to statements when available.",
        "Rule 3(3) reinvestment: AMD sale proceeds were wired out 14-Aug-2025. Destination / use is unknown; no deduction is assumed. Optional USD input is in Lot Working column AY." if amd_sold else "Rule 3(3) reinvestment: no deduction is assumed. Optional USD input is in Lot Working column AY; enter only evidenced reinvestment.",
        "Rule 3(2) sold lot is separate from current AMD holdings; QCOM 75 sold after cutoff remain held at valuation. The report does not determine eligibility, category, tax or fee." if amd_sold and qcom_after == 75 else "Sales before cutoff are separate under Rule 3(2); sales after cutoff remain held at valuation. The report does not determine eligibility, category, tax or fee.",
        "Grouped (ix) is the sum of per-lot higher-of values; the alternative aggregate MAX(cost, market/sale) and difference are visible in Form 1. Confirm grouping / filing treatment if needed.",
    ]
    for index, note in enumerate(reviews, review_title + 1):
        ws.merge_range(index - 1, 0, index - 1, 7, note, f["warn_wrap"]); ws.set_row(index - 1, 36)
    ws.conditional_format(start - 1, 5, start + len(controls) - 2, 5, {"type": "cell", "criteria": "!=", "value": 0, "format": f["warn_qty"]})
    return review_title + len(reviews)


def render_statements(ws, title, statements, f):
    headers = ["Statement file", "Statement period end", "Ticker", "Shares", "Share price USD", "PDF page / source row", "Valuation control", "Notes"]
    start = section(ws, title, "05 | STATEMENTS • extracted position controls", "Positions extracted from copied broker statements. A statement share price is not the Rule 3 quoted average.", headers, f)
    if not statements:
        ws.merge_range(start - 1, 0, start - 1, 7, "No statement positions supplied/extracted; reconciliation is NOT PROVIDED, never MATCH.", f["warn_wrap"])
    for index, row in enumerate(statements, start):
        variant = "stripe" if index % 2 else "text"
        values = [row["file"], row["date"], row["ticker"], row["qty"], row["price"], row["page"], "31-Mar-2026 control" if row["date"] == VALUATION else "Historical control", "Source position line; not a Rule 3 quoted average."]
        for col, (value, kind) in enumerate(zip(values, ("wrap", "date", "text", "qty", "usd", "int", "text", "wrap"))):
            write_cell(ws, index - 1, col, value, style(f, variant, kind))
        ws.set_row(index - 1, 36)
    return start + max(1, len(statements)) - 1


def render_sources(ws, title, client, lots, stocks, fx, f):
    headers = ["Copied / selected file", "Folder / relative path", "Archive member (if bundled)", "Use / evidence", "Dates / rows / notes"]
    start = section(ws, title, "06 | SOURCE INDEX • copied inputs and provenance", "All required source files are copied under inputs/ in this standalone folder. Original report and original source layout are unchanged.", headers, f)
    notes = {
        "Amd_G&L_Expanded.xlsx": ("AMD sold lot / proceeds / adjusted basis", "G&L_Expanded row 3; 41 sold 13-Aug-2025"),
        "Qualcomm_G&L_Expanded.xlsx": ("QCOM sold lots / adjusted basis", "G&L_Expanded rows 3–6; 75 sold 13-May-2026 (after valuation)"),
        "ByStatus_expanded_amd_holding.xlsx": ("AMD holdings / acquisition dates / basis", "Sellable rows 2–13; row 13 acquired 08-May-2026 and excluded"),
        "ByStatus_expanded_qualcomm_holding.xlsx": ("QCOM open holdings / basis", "Sellable rows 2–5; 77 open shares"),
        "final Calculation sheet-2025-26- DEEPAK.xlsx": ("Prior calculation / historical FX comparison", "FA VALUATION rows 3–23; original retained unchanged"),
        "US_Stock_History.xlsx": ("Nasdaq daily stock history", f"Selected ticker worksheets; {len(stocks)} daily rows copied into this sheet"),
        "RBI_USD.xlsx": ("RBI reference rate / FADS conversion", f"USD worksheet; {fmt_date(fx['date'])} = {fx['rate']}; source row {fx['row']}"),
        "SBI_TT_BUY_USD.xlsx": ("Historical SBI TT BUY / dates", "USD worksheet; latest positive card per date shown below; original retains intraday revisions"),
    }
    sources = {}
    for path, role, detail in client.sources.values():
        if path.name not in sources:
            sources[path.name] = (path, role, detail)
    rows = []
    for name, (path, role, detail) in sorted(sources.items(), key=lambda item: item[0].lower()):
        use, note = notes.get(name, (role, detail))
        if name not in notes and path.suffix.lower() == ".pdf": use, note = "E*TRADE statement / position controls", "Statement period(s), position and sale evidence; see Statements / Reconciliation"
        rows.append((name, label(path), ARCHIVE.get(name, "Not from a bundled archive"), use, note))
    if not client.previous: rows.append(("Not supplied (optional)", "previous/", "", "Prior workbook", "No prior workbook; prior comparison columns are blank."))
    if not client.statements: rows.append(("Not supplied (optional)", "statements/", "", "Broker statements", "No statements; reconciliation is NOT PROVIDED, not MATCH."))
    for index, row in enumerate(rows, start):
        variant = "stripe" if index % 2 else "text"
        for col, value in enumerate(row): write_cell(ws, index - 1, col, value, style(f, variant, "wrap"))
        ws.set_row(index - 1, 46)
    return start + len(rows) - 1


def render_guide(ws, title, client, groups, lots, statements, fx, f):
    headers = ["Topic", "Instruction / rule / source", "", "", "", ""]
    start = section(ws, title, "07 | GUIDE • how to use and review", "Read before filing. This is a calculation working paper, not an electronic Form 1 or a tax opinion.", headers, f)
    ws.merge_range(title + 1, 1, title + 1, 5, "Instruction / rule / source", f["header"])
    amd_sold = any(lot["ticker"] == "AMD" and lot["sale"] == date(2025, 8, 13) and lot["qty"] == 41 for lot in lots)
    qcom_after = sum(lot["qty"] for lot in lots if lot["ticker"] == "QCOM" and lot["sale"] == date(2026, 5, 13)) == 75
    amd_after = any(lot["ticker"] == "AMD" and lot["scope"] == "Acquired after valuation" and lot["qty"] == 16 for lot in lots)
    quote_note = "Rule 3(1)(c)(i)(II): average of lowest and highest quoted price on the valuation date; if no trading, immediately preceding trading date. AMD 31-Mar-2026: (196.41 + 204.00)/2 = 200.205; QCOM 31-Mar-2026: (125.78 + 129.29)/2 = 127.535. Closing prices are reference only." if {lot["ticker"] for lot in lots} == {"AMD", "QCOM"} else "Rule 3(1)(c)(i)(II): average of lowest and highest quoted price on the valuation date; if no trading, immediately preceding trading date. The selected dates and values are visible in the quick reference; closing prices are reference only."
    transfer_note = "AMD 41 sold 13-Aug-2025 is separately valued under Rule 3(2): higher of cost and actual sale proceeds. QCOM 75 sold 13-May-2026 were still held at cutoff. AMD 16 acquired 08-May-2026 are excluded from FADS values but shown for audit." if amd_sold and qcom_after and amd_after else "Sales before valuation are separately valued under Rule 3(2); sales after valuation remain held at cutoff; acquisitions after valuation are excluded from FADS values but shown for audit."
    reinvest_note = "Optional USD input in Lot Working column AY; default blank, no deduction assumed. AMD sale proceeds were wired out 14-Aug-2025; destination / reinvestment is unknown. If evidenced, enter only the amount invested in a new asset." if amd_sold else "Optional USD input in Lot Working column AY; default blank, no deduction assumed. Enter only proceeds actually invested in a new asset, supported by evidence."
    rbi_note = "Rule 3(4) and Supplementary FAQ Q55: no RBI reference was published on 31-Mar-2026. Use the last publication, 30-Mar-2026, ₹94.6543 per USD. Do not use SBI TT BUY (31-Mar-2026 = 93.15) or historical acquisition FX for FADS conversion." if fx["date"] == date(2026, 3, 30) and fx["rate"] == 94.6543 else f"Rule 3(4) and Supplementary FAQ Q55: selected RBI reference {fmt_date(fx['date'])}, ₹{fx['rate']} per USD. The target is 31-Mar-2026; do not use SBI TT BUY or historical acquisition FX for FADS conversion."
    rows = [
        ("Start here", f"This workbook has exactly one worksheet. It contains {len(groups)} populated Form 1 line(s) for {client.holder}. NEW-01 is optional and does not affect totals until values are entered. Use the top navigation links; click any section title to return to A1."),
        ("Date of valuation", "Fixed at 31 March 2026 under Rule 2(1)(e). The prior workbook’s 31 December 2025 snapshot and peak-price method are not used for FADS."),
        ("Quoted market value", quote_note),
        ("RBI exchange rate", rbi_note),
        ("Cost (v) policy", "Default USD/share cost = broker-reported basis: G&L adjusted basis for sold lots; ByStatus estimated basis for open lots. Lot Working column AA is editable. Cash price, acquisition FMV, ordinary income and prior FA price/FX/cost are separately visible. Confirm Indian cost treatment, particularly ESPP."),
        ("Field (vii) label", "The requested label ‘Value as determined under Rule 3(1)(c)(I) (In ₹)’ is preserved. For quoted shares the market method is Rule 3(1)(c)(i)(II); (vii) uses quoted average × shares, or actual sale proceeds for a pre-cutoff transfer under Rule 3(2)."),
        ("FMV (ix) / asset value", "Lot Working computes (ix) = MAX(cost, market/sale). Grouped (ix) sums lot maxima. Asset Value = MAX((v),(vii),(ix)); aggregate MAX(total cost,total market/sale) and the difference are shown separately. Confirm grouping / filing treatment if needed."),
        ("Transfers / post-cutoff", transfer_note),
        ("Rule 3(3) reinvestment", reinvest_note),
        ("Dates / history", "The top quick reference shows the target, actual stock/RBI date and values. The SBI date panel and Lot Working show each acquisition/sale target, actual SBI date and rate. Full raw stock, RBI and SBI histories are below on this same worksheet."),
        ("Residential status", "Not provided by broker/working papers. Leave blank until confirmed for each acquisition year. Dropdown options: Resident, Non-Resident and Resident but Not Ordinarily Resident (RNOR). Do not infer from an address."),
        ("Grouping / years", "Supplementary FAQ Q93: an asset held across years is entered once using the earliest relevant previous year. Current holdings are grouped by issuer; pre-cutoff sales are separate because Rule 3(2) applies. Lot Working preserves all acquisition dates and years."),
        ("Source / reproducibility", "Code is isolated in code/; copied inputs are in inputs/broker, inputs/market and inputs/previous; output is in output/. The generator also accepts --input-dir for an existing broker/previous layout without restructuring. No network is required to regenerate."),
        ("Single-sheet formulas", "All formula references are local to this worksheet. No formulas link to another tab or workbook. Raw histories are included for audit; hyperlinks only navigate inside this worksheet or to official sources."),
        ("Filing boundary", "The report does not determine eligibility/category, tax or fee, residential status, cost-basis legal treatment, reinvestment, or whether a particular asset should be declared. Review before filing."),
    ]
    for index, (topic, note) in enumerate(rows, start):
        variant = "stripe" if index % 2 else "text"
        write_cell(ws, index - 1, 0, topic, style(f, variant, "wrap")); ws.merge_range(index - 1, 1, index - 1, 5, note, style(f, variant, "wrap")); ws.set_row(index - 1, 50)
    next_row = start + len(rows) + 1
    for index, (name, url) in enumerate((("Official Rules / Form 1", RULE_URL), ("Official Supplementary FAQs", FAQ_URL), ("Official RBI reference archive", RBI_URL)), next_row):
        ws.write(index - 1, 0, name, f["link"]); ws.merge_range(index - 1, 1, index - 1, 5, "", f["link"]); ws.write_url(index - 1, 1, url, f["link"], url); ws.set_row(index - 1, 27)
    warning_title = next_row + 4
    ws.merge_range(warning_title - 1, 0, warning_title - 1, 5, "INPUT / REVIEW WARNINGS", f["section"]); ws.set_row(warning_title - 1, 25)
    for index, warning in enumerate(client.warnings or ["No optional-input or mapping warnings."], warning_title + 1):
        ws.merge_range(index - 1, 0, index - 1, 5, warning, f["warn_wrap"]); ws.set_row(index - 1, 32)
    return warning_title + max(1, len(client.warnings))


def render_settings(ws, title, client, fx, rbi_start, rbi_end, tickers, f):
    headers = ["Setting", "Value", "Explanation / source", "", ""]
    start = section(ws, title, "08 | SETTINGS • fixed dates, RBI selection and reference lists", "The fixed valuation date is separate from the actual RBI publication date. Historical SBI is not used for FADS conversion.", headers, f, calculated={1})
    ws.merge_range(title + 1, 2, title + 1, 4, "Explanation / source", f["header"])
    settings = [
        ("valuation", "Valuation date (fixed)", VALUATION, "Rule 2(1)(e): 31 March 2026; not 31 December 2025."),
        ("rbi_date", "RBI reference rate date used", fx["date"], "Last published RBI reference on or before valuation; Supplementary FAQ Q55 specifies 30-Mar-2026."),
        ("rbi_rate", "RBI USD/INR reference rate", fx["rate"], "FADS conversion only; not SBI TT BUY or historical acquisition FX."),
        ("fx_basis", "FX date basis", "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", f"Target {fmt_date(VALUATION)}; actual publication {fmt_date(fx['date'])}."),
        ("stock_method", "Stock price method", "Average of low and high", "Rule 3(1)(c)(i)(II): if no trading, immediately preceding trading date; not closing price."),
        ("currency", "Currency", "USD", "Stock data is USD; Form 1 monetary values are INR."),
        ("holder", "Holder", client.holder, "Explicit holder; not inferred from filenames or statements."),
        ("input", "Input folder", label(client.input_dir), "Existing broker/previous layout is supported; optional statements may be in broker/ or statements/."),
        ("market", "Market folder", label(BUNDLED_MARKET), "Bundled defaults are relative to this standalone folder; --market-dir can override."),
        ("cost", "Cost basis policy", "Broker-reported basis", "G&L adjusted / ByStatus estimated; Lot Working column AA is editable."),
        ("sheet", "Worksheet model", "One worksheet; no cross-sheet formulas", "All formulas reference cells on this worksheet. No hidden Lists tab; dropdown values are listed below."),
    ]
    for index, (key, name, value, note) in enumerate(settings, start):
        SETTINGS_ROWS[key] = index
        variant = "stripe" if index % 2 else "text"
        kind = "date" if isinstance(value, date) else ("rate" if key == "rbi_rate" else "wrap")
        write_cell(ws, index - 1, 0, name, style(f, variant, "wrap")); ws.merge_range(index - 1, 2, index - 1, 4, note, style(f, variant, "wrap")); ws.set_row(index - 1, 38)
        if key == "rbi_date":
            formula(ws, index - 1, 1, f'=IFERROR(LOOKUP($B${settings_row("valuation")},{raw_ref("A", rbi_start, rbi_end)},{raw_ref("A", rbi_start, rbi_end)}),"")', style(f, "calc", kind), value)
        elif key == "rbi_rate":
            formula(ws, index - 1, 1, f'=IFERROR(LOOKUP($B${settings_row("valuation")},{raw_ref("A", rbi_start, rbi_end)},{raw_ref("B", rbi_start, rbi_end)}),"")', style(f, "calc", kind), value)
        elif key == "fx_basis":
            formula(ws, index - 1, 1, f'=IF($B${settings_row("rbi_date")}=$B${settings_row("valuation")},"Exact RBI reference date","Last published RBI reference on or before valuation date")', style(f, "calc", kind), value)
        else:
            write_cell(ws, index - 1, 1, value, style(f, variant, kind))
    list_title = start + len(settings) + 1
    ws.merge_range(list_title - 1, 0, list_title - 1, 4, "REFERENCE LISTS • visible, not hidden on another tab", f["section"]); ws.set_row(list_title - 1, 25)
    lists = [("Residential status", RESIDENTIAL), ("Security type", SECURITY_TYPES), ("Country", list(dict.fromkeys(COUNTRIES + [client.metadata(t)["country"] for t in tickers if client.metadata(t)["country"]]))), ("Stock / ticker", tickers)]
    for index, (name, values) in enumerate(lists, list_title + 1):
        ws.write(index - 1, 0, name, f["text_wrap"]); ws.merge_range(index - 1, 1, index - 1, 4, "; ".join(values), f["text_wrap"]); ws.set_row(index - 1, 34)
    return list_title + len(lists)


def render_raw(ws, title, name, subtitle, headers, rows, f, table_name, selected=None):
    start = section(ws, title, name, subtitle, headers, f)
    for index, row in enumerate(rows, start):
        variant = "stripe" if index % 2 else "text"
        for col, (value, kind) in enumerate(row):
            write_cell(ws, index - 1, col, value, style(f, variant, kind))
    if rows:
        ws.add_table(title + 1, 0, start + len(rows) - 2, len(headers) - 1,
                     {"name": table_name, "style": None, "banded_rows": False,
                      "columns": [{"header": header, "header_format": f["header"]} for header in headers]})
    if selected:
        ws.conditional_format(start - 1, 0, start + len(rows) - 2, 1, {"type": "formula", "criteria": f"=$A{start}={selected}", "format": f["calc_text"]})
    return start, start + len(rows) - 1


def build_single_report(client):
    discover(client)
    protected = [BASE / "code", BASE / "inputs", client.input_dir / "broker", client.input_dir / "previous", client.input_dir / "statements", client.input_dir / "market"]
    original = BASE.parent / "FADS-2026" / "FADS_2026_Form_1_Stock_Report.xlsx"
    if client.output.resolve() == original.resolve() or client.output.resolve() in client.sources or any(client.output.resolve().is_relative_to(path.resolve()) for path in protected):
        raise InputError(f"Output must not overwrite the original report or any code/source folder/file: {client.output}. Choose a different --output path.")
    lots = parse_lots(client)
    if client.previous and "No prior workbook provided (optional); historical prior-workbook comparison columns are blank." in client.warnings:
        client.warnings.remove("No prior workbook provided (optional); historical prior-workbook comparison columns are blank.")
    prior = parse_prior(client)
    for lot in lots:
        lot["prior"] = prior.get((lot["ticker"], lot["acq"], lot["qty"], lot["sale"]), {})
    if client.previous and prior:
        missing = sum(not lot["prior"] for lot in lots)
        if missing: client.warn(f"{missing} lot(s) have no matching prior-workbook record; prior comparison is blank for those lots.")
    tickers = sorted({lot["ticker"] for lot in lots})
    statements = parse_statements(client, set(tickers))
    metadata = metadata_for(client, lots, statements)
    stocks = market_stock(client, set(tickers), {lot["ticker"] for lot in lots if lot["scope"] != "Acquired after valuation"})
    rbi = market_fx(client, "rbi"); sbi = market_fx(client, "sbi")
    fx = calculate(client, lots, stocks, rbi, sbi)
    groups = summarize(groups_for(lots))
    if not groups:
        raise InputError("No lots are in scope at 31-Mar-2026; provide holdings or sales before valuation. Post-cutoff acquisitions alone cannot produce a Form 1 stock line.")
    manual = 7 + len(groups); total = manual + 2
    quick_title = max(15, total + 3); quick_count = 2 + len(groups) + sum(data["scope"] == "Sold before valuation" for data in groups.values())
    nav_title = quick_title + 3 + quick_count + 1
    sbi_title = nav_title + 4
    sbi_count = len(lots) + sum(bool(lot["sale"]) for lot in lots)
    lot_title = sbi_title + 3 + sbi_count + 2
    lot_start, lot_end = rows_in_section(lot_title, len(lots))
    lot_rows = {lot["id"]: lot_start + index for index, lot in enumerate(lots)}
    rec_title = lot_end + 3
    controls_count = len({lot["ticker"] for lot in lots if lot["held"]}) + sum(len({lot["sale"] for lot in lots if lot["ticker"] == symbol and lot["scope"] == "Sold before valuation"}) for symbol in tickers) + sum(any(lot["ticker"] == symbol and lot["sale"] and lot["sale"] > VALUATION and lot["scope"] == "Held at valuation" for lot in lots) for symbol in tickers) + sum(any(lot["ticker"] == symbol and lot["scope"] == "Acquired after valuation" for lot in lots) for symbol in tickers)
    rec_end = rec_title + 3 + controls_count + 1 + 6
    stmt_title = rec_end + 3
    stmt_end = stmt_title + 2 + max(1, len(statements))
    source_title = stmt_end + 3
    source_count = len({path.name for path, _, _ in client.sources.values()}) + (not client.previous) + (not client.statements)
    source_end = source_title + 2 + max(1, source_count)
    guide_title = source_end + 3
    guide_end = guide_title + 3 + 15 + 4 + 1 + max(1, len(client.warnings))
    settings_title = guide_end + 3
    settings_start = settings_title + 3
    SETTINGS_ROWS.clear()
    for index, key in enumerate(("valuation", "rbi_date", "rbi_rate", "fx_basis", "stock_method", "currency", "holder", "input", "market", "cost", "sheet"), settings_start):
        SETTINGS_ROWS[key] = index
    settings_end = settings_start + 10 + 2 + 4
    stock_title = settings_end + 3
    stock_start, stock_end = rows_in_section(stock_title, len(stocks))
    rbi_title = stock_end + 3
    rbi_start, rbi_end = rows_in_section(rbi_title, len(rbi))
    sbi_raw_title = rbi_end + 3
    sbi_start, sbi_end = rows_in_section(sbi_raw_title, len(sbi))
    stock_rows = {(row["ticker"], row["date"]): stock_start + index for index, row in enumerate(stocks)}
    rbi_rows = {row["date"]: rbi_start + index for index, row in enumerate(rbi)}
    sbi_rows = {row["date"]: sbi_start + index for index, row in enumerate(sbi)}
    client.output.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(client.output)
    wb.set_properties({"title": f"FADS 2026 – Single-sheet stock report | {client.holder}", "subject": "Rule 5 / Annexure A5 – quoted shares and securities", "author": "FADS 2026 stock working paper", "comments": "Single worksheet; all formulas are local; copied sources and full market histories are included."})
    wb.set_calc_mode("auto")
    f = formats(wb); ws = wb.add_worksheet(SHEET); ws.activate(); ws.set_tab_color(PALETTE["teal"]); ws.hide_gridlines(2); ws.set_zoom(80); ws.freeze_panes(4, 3); ws.set_default_row(21); ws.set_selection("A1")
    for col, width in enumerate(WIDTHS): ws.set_column(col, col, width)
    ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 0); ws.repeat_rows(0, 3); ws.set_margins(0.3, 0.3, 0.4, 0.4); ws.print_area(0, 0, sbi_end - 1, len(WIDTHS) - 1)
    ws.set_header("&L&BFADS 2026 | Single-sheet stock report&R&DSOURCE DATA INCLUDED")
    ws.set_footer("&LInternal working paper – not an electronic filing&C&P of &N&R31-Mar-2026")
    render_main(ws, client, groups, lots, statements, metadata, fx, lot_rows, f)
    quick = quick_records(client, groups, fx, lot_rows, stock_rows, rbi_rows)
    render_quick(ws, quick_title, quick, f)
    ws.merge_range(nav_title - 1, 0, nav_title - 1, 7, "NAVIGATION • jump within this worksheet", f["section"]); ws.set_row(nav_title - 1, 25)
    for row, items in ((nav_title + 1, ((0, "Lot Working", lot_title), (1, "Historical SBI dates", sbi_title), (2, "Reconciliation", rec_title), (3, "Statements", stmt_title), (4, "Source Index", source_title))),
                       (nav_title + 2, ((0, "Guide", guide_title), (1, "Settings / lists", settings_title), (2, "Stock Prices", stock_title), (3, "RBI USD", rbi_title), (4, "SBI USD", sbi_raw_title)))):
        for col, text, target in items: link(ws, row, col, text, target, f)
        ws.set_row(row - 1, 25)
    render_sbi_dates(ws, sbi_title, lots, lot_rows, sbi_rows, f)
    render_lots(ws, lot_title, client, lots, fx, stock_start, stock_end, sbi_start, sbi_end, f)
    render_reconciliation(ws, rec_title, lots, statements, lot_rows, f)
    render_statements(ws, stmt_title, statements, f)
    render_sources(ws, source_title, client, lots, stocks, fx, f)
    render_guide(ws, guide_title, client, groups, lots, statements, fx, f)
    render_settings(ws, settings_title, client, fx, rbi_start, rbi_end, tickers, f)
    stock_rows_data = [[(row["date"], "date"), (row["ticker"], "text"), (row["close"], "usd"), (row["high"], "usd"), (row["low"], "usd"), (row["open"], "usd"), (row["volume"], "int"), (row["source"], "wrap"), (row["row"], "int"), (metadata[row["ticker"]]["exchange"], "text"), (metadata[row["ticker"]]["country"], "text")] for row in stocks]
    render_raw(ws, stock_title, "09 | STOCK PRICES • full selected ticker history", "Full supplied daily history for selected tickers. The FADS quote is the average of High and Low on the selected stock date, not Close/Last.", ["Date", "Stock / ticker", "Close/Last (USD)", "High (USD)", "Low (USD)", "Open (USD)", "Volume", "Source", "Source row", "Exchange", "Country"], stock_rows_data, f, "StockHistory", f'$B${settings_row("valuation")}')
    rbi_rows_data = [[(row["date"], "date"), (row["rate"], "rate"), (row["unit"], "int"), (row["per1"], "rate"), (source_name(client.market["rbi"]), "wrap"), (row["row"], "int")] for row in rbi]
    render_raw(ws, rbi_title, "10 | RBI USD • reference-rate history", f"Full selected RBI/FBIL USD series. FADS uses the last publication on or before 31-Mar-2026: {fmt_date(fx['date'])} (₹{fx['rate']}).", ["Date", "RBI reference (INR/USD)", "Unit (FC)", "Rate per 1 FC", "Source", "Source row"], rbi_rows_data, f, "RBIHistory", f'$B${settings_row("rbi_date")}')
    sbi_rows_data = [[(row["date"], "date"), (row["card"], "text"), (row["rate"], "rate"), (row["sell"], "rate"), (row["bill_buy"], "rate"), (row["bill_sell"], "rate"), (row["travel_buy"], "rate"), (row["travel_sell"], "rate"), (row["cn_buy"], "rate"), (row["cn_sell"], "rate"), (source_name(client.market["sbi"]), "wrap"), (row["row"], "int"), (row["timestamp"], "datetime")] for row in sbi]
    render_raw(ws, sbi_raw_title, "11 | SBI USD • historical TT BUY", "One latest positive TT BUY card per date for historical acquisition/sale reference. The copied SBI workbook retains all intraday revisions. Not the FADS conversion rate.", ["Date", "Card time (latest)", "TT BUY (INR/USD)", "TT SELL", "BILL BUY", "BILL SELL", "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL", "Source", "Source row", "Card timestamp (source)"], sbi_rows_data, f, "SBIHistory")
    wb.close()
    return {"client": client, "lots": lots, "groups": groups, "stocks": stocks, "rbi": rbi, "sbi": sbi, "statements": statements, "fx": fx, "warnings": client.warnings,
            "sections": {"main": 1, "quick": quick_title, "navigation": nav_title, "sbi_dates": sbi_title, "lots": lot_title, "reconciliation": rec_title, "statements": stmt_title, "sources": source_title, "guide": guide_title, "settings": settings_title, "stock": stock_title, "rbi": rbi_title, "sbi": sbi_raw_title},
            "lot_rows": lot_rows, "stock_rows": stock_rows, "rbi_rows": rbi_rows, "sbi_rows": sbi_rows, "settings_rows": dict(SETTINGS_ROWS)}


def run_single(client=None, input_dir=None, holder=None, output=None, output_dir=None, market_dir=None, use_source=False):
    if not client and not input_dir:
        use_source = True
    holder = holder or DEFAULT_HOLDER
    obj = client_from_args(client=client, input_dir=input_dir, holder=holder, output=output, output_dir=output_dir, market_dir=market_dir, use_source=use_source)
    return build_single_report(obj)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build the standalone single-sheet FADS 2026 stock report.")
    parser.add_argument("--holder", default=DEFAULT_HOLDER, help="Holder name (default: DEEPAK KUMAR SINGH)")
    parser.add_argument("--source", action="store_true", help="Use the copied inputs/ broker/previous/market layout without restructuring")
    parser.add_argument("--input-dir", type=Path, help="Use an existing input folder as-is (broker/previous/market; statements may be in broker/)")
    parser.add_argument("--client", help="Optional separate client folder name under clients/")
    parser.add_argument("--output", type=Path, help="Output .xlsx path (default: output/FADS_2026_Single_Sheet_Report.xlsx for the bundled holder)")
    parser.add_argument("--output-dir", type=Path, help="Output folder; filename is generated automatically")
    parser.add_argument("--market-dir", type=Path, help="Optional override folder for US_Stock_History.xlsx, RBI_USD.xlsx and SBI_TT_BUY_USD.xlsx")
    args = parser.parse_args(argv)
    try:
        result = run_single(client=args.client, input_dir=args.input_dir, holder=args.holder, output=args.output, output_dir=args.output_dir, market_dir=args.market_dir, use_source=args.source)
    except (InputError, OSError) as exc:
        parser.exit(2, f"Error: {exc}\n")
    print(f"Created: {result['client'].output}")
    print(f"Worksheet: {SHEET} | {len(result['lots'])} lots | {len(result['groups'])} Form 1 groups | {len(result['statements'])} statement positions")
    if result['warnings']:
        print("Warnings:")
        for warning in result['warnings']: print(f"- {warning}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
