"""Reusable FADS 2026 report for a client-selected input folder."""
from __future__ import annotations

from datetime import date

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from client_inputs import (BASE, BUNDLED_MARKET, InputError, calculate, client_from_args, discover, groups_for,
                           label, market_fx, market_stock, parse_lots, parse_prior, parse_statements, safe_text)
from report_common import (FAQ_URL, LOT_HEADERS, MAIN_HEADERS, PALETTE, RBI_URL, RULE_URL, VALUATION, complete_sum,
                           date_list, fmt_date, formats, formula, fy, fy_formula, header, historical_formula, quote_formula,
                           ref, setup_sheet, style, validation, write_cell)


def stock_date_formula(row, end):
    target = f'IF(F{row}="Held at valuation",N{row},IF(F{row}="Sold before valuation",M{row},IF(F{row}="Acquired after valuation",G{row},"")))'
    return f'=IF(B{row}="","",IFERROR(LOOKUP(2,1/((\'Stock Prices\'!$B$7:$B${end}=B{row})*(\'Stock Prices\'!$A$7:$A${end}<={target})),\'Stock Prices\'!$A$7:$A${end}),""))'


def source_name(path):
    return path.name if path == BUNDLED_MARKET / path.name else label(path)


def stock_basis(lot):
    if not lot["stock"]:
        return "No quote available; see warnings"
    if lot["scope"] == "Sold before valuation":
        return ("Sale date – exact reference quote; vii uses actual sale proceeds" if lot["stock"]["date"] == lot["stock_target"] else "Preceding trading date – reference only; vii uses actual sale proceeds")
    return ("Valuation date – exact quote" if lot["stock"]["date"] == lot["stock_target"] else "Preceding trading date – no quote on valuation date")


def metadata_for(client, lots, statements):
    output = {}
    for symbol in sorted({lot["ticker"] for lot in lots}):
        meta = client.metadata(symbol)
        configured = client.config.get("issuers", {})
        entry = configured.get(symbol, {}) if isinstance(configured, dict) else {}
        entry = {"name": entry} if isinstance(entry, str) else (entry if isinstance(entry, dict) else {})
        evidence = [lot for lot in lots if lot["ticker"] == symbol]
        positions = [row for row in statements if row["ticker"] == symbol and row.get("issuer")]
        if not safe_text(entry.get("name") or entry.get("issuer")):
            broker_issuer = next((lot["issuer"] for lot in evidence if lot.get("issuer")), "")
            if broker_issuer:
                meta["issuer"] = broker_issuer
            elif not meta["issuer"] and positions:
                meta["issuer"] = positions[-1]["issuer"]
        if not safe_text(entry.get("exchange")) and not safe_text(client.config.get("exchange")):
            meta["exchange"] = next((lot["exchange"] for lot in evidence if lot.get("exchange")), meta["exchange"])
        if not safe_text(entry.get("country")) and not safe_text(client.config.get("country")):
            meta["country"] = next((lot["country"] for lot in evidence if lot.get("country")), meta["country"])
        if not meta["issuer"]:
            client.warn(f"Issuer name missing for {symbol}; set issuers.{symbol}.name in client.json or provide an issuer column.")
        if not meta["exchange"]:
            client.warn(f"Exchange missing for {symbol}; set issuers.{symbol}.exchange in client.json or provide an exchange column.")
        if not meta["country"]:
            client.warn(f"Country missing for {symbol}; set issuers.{symbol}.country in client.json or provide a country column.")
        output[symbol] = meta
    return output


def summarize(groups):
    for group, data in groups.items():
        selected = data["lots"]
        def total(key):
            values = [lot.get(key) for lot in selected]
            return sum(value for value in values if value is not None) if values and all(value is not None for value in values) else None
        data.update({"dates": sorted({lot["acq"] for lot in selected}), "years": sorted({fy(lot["acq"]) for lot in selected}),
                     "fx_dates": sorted({lot["acq_fx"]["date"] for lot in selected if lot["acq_fx"]}),
                     "qty": total("qty"), "cost": total("cost_inr"), "vii": total("vii_inr"), "fmv": total("fmv"), "asset": total("asset"),
                     "sale": total("proceeds") if data["scope"] == "Sold before valuation" else 0,
                     "basis": total("basis_total")})
        prior_values = [lot["prior"].get("cost") for lot in selected]
        data["prior"] = sum(prior_values) if prior_values and all(value is not None for value in prior_values) else None
        data["aggregate"] = max(data["cost"], data["vii"]) if data["cost"] is not None and data["vii"] is not None else None
        data["excess"] = data["fmv"] - data["aggregate"] if data["fmv"] is not None and data["aggregate"] is not None else None
    return groups


def sum_groups(groups, key):
    values = [data.get(key) for data in groups.values()]
    return sum(value for value in values if value is not None) if values and all(value is not None for value in values) else None


def market_sheet(ws, headers, rows, f, title, subtitle, widths, sections):
    setup_sheet(ws, title, subtitle, widths, f, sections, freeze=(6, 2), zoom=90)
    header(ws, headers, f)
    for index, row in enumerate(rows, 6):
        variant = "stripe" if index % 2 else "text"
        for col, (value, kind) in enumerate(row):
            write_cell(ws, index, col, value, style(f, variant, kind))
    ws.autofilter(5, 0, max(6, 5 + len(rows)), len(headers) - 1)


def build_client_report(client):
    discover(client)
    protected = [BASE / "source", client.input_dir / "broker", client.input_dir / "previous", client.input_dir / "statements", client.input_dir / "market"]
    if client.output.resolve() == (BASE / "FADS_2026_Form_1_Stock_Report.xlsx").resolve() or client.output.resolve() in client.sources or any(client.output.resolve().is_relative_to(path.resolve()) for path in protected):
        raise InputError(f"Output must not overwrite the original report or a source folder/file: {client.output}. Choose a different --output path.")
    lots = parse_lots(client)
    if client.previous and "No prior workbook provided (optional); historical prior-workbook comparison columns are blank." in client.warnings:
        client.warnings.remove("No prior workbook provided (optional); historical prior-workbook comparison columns are blank.")
    prior = parse_prior(client)
    for lot in lots:
        lot["prior"] = prior.get((lot["ticker"], lot["acq"], lot["qty"], lot["sale"]), {})
    if client.previous and prior:
        missing = sum(not lot["prior"] for lot in lots)
        if missing:
            client.warn(f"{missing} lot(s) have no matching prior-workbook record; prior comparison is blank for those lots.")
    tickers = sorted({lot["ticker"] for lot in lots})
    statements = parse_statements(client, set(tickers))
    metadata = metadata_for(client, lots, statements)
    stocks = market_stock(client, set(tickers), {lot["ticker"] for lot in lots if lot["scope"] != "Acquired after valuation"})
    rbi = market_fx(client, "rbi")
    sbi = market_fx(client, "sbi")
    fx = calculate(client, lots, stocks, rbi, sbi)
    groups = summarize(groups_for(lots))
    if not groups:
        raise InputError("No lots are in scope at 31-Mar-2026; provide holdings or sales before valuation. Post-cutoff acquisitions alone cannot produce a Form 1 stock line.")
    stock_end = max(7, 6 + len(stocks))
    rbi_end = max(7, 6 + len(rbi))
    sbi_end = max(7, 6 + len(sbi))
    lot_rows = {lot["id"]: 7 + index for index, lot in enumerate(lots)}
    group_ranges = {group: (lot_rows[data["lots"][0]["id"]], lot_rows[data["lots"][-1]["id"]]) for group, data in groups.items()}
    manual_index = 6 + len(groups)
    manual_row = manual_index + 1
    total_index = manual_index + 2
    total_row = total_index + 1
    client.output.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(client.output)
    wb.set_properties({"title": f"FADS 2026 – Form 1 stock declaration working paper | {client.holder}", "subject": "Rule 5 / Annexure A5 – quoted shares and securities", "author": "FADS 2026 stock working paper", "comments": "Prepared from client broker and shared market data; not an electronic filing."})
    wb.set_calc_mode("auto")
    f = formats(wb)
    names = ["Form 1 Stocks", "Lot Working", "Reconciliation", "Stock Prices", "RBI USD", "SBI USD", "Statements", "Source Index", "Guide", "Settings", "Lists"]
    sheets = {name: wb.add_worksheet(name) for name in names}
    for name, ws in sheets.items():
        ws.set_tab_color(PALETTE["teal"] if name in {"Form 1 Stocks", "Lot Working"} else (PALETTE["navy"] if name in {"Guide", "Settings"} else PALETTE["gray"]))
    sheets["Lists"].hide()
    sheets["Form 1 Stocks"].activate()

    settings = sheets["Settings"]
    setup_sheet(settings, "Settings | FADS 2026 fixed valuation inputs", "Fixed statutory date and selected RBI rate. Historical SBI columns are separate and are not used for FADS conversion.", [43, 42, 35, 25, 65], f, [(0, 4, "VALUATION • CURRENCY • SOURCE")], freeze=(6, 1), zoom=95)
    settings.write(5, 0, "Setting", f["header"]); settings.write(5, 1, "Value", f["header_calc"]); settings.merge_range(5, 2, 5, 4, "Explanation / source", f["header"])
    fx_note = ("No RBI reference rate was published on 31 March 2026; Supplementary FAQ Q55 specifies 30 March 2026, ₹94.6543." if fx["date"] == date(2026, 3, 30) and fx["rate"] == 94.6543 else "Last RBI publication on or before valuation; verify selected source and date before filing.")
    settings_rows = [
        ("Valuation date (fixed)", VALUATION, "Rule 2(1)(e): 31 March 2026."),
        ("RBI reference rate date used", fx["date"], fx_note),
        ("RBI USD/INR reference rate", fx["rate"], "Use the selected RBI reference rate for FADS conversion; not SBI TT BUY or historical acquisition FX."),
        ("FX date basis", "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", f"Valuation target {fmt_date(VALUATION)}; actual selected publication {fmt_date(fx['date'])}."),
        ("Stock price method", "Average of low and high", "Rule 3(1)(c)(i)(II): if no trading, immediately preceding trading date; closing price is reference only."),
        ("Currency", "USD", "Bundled stock data is USD; Form 1 monetary values are INR."),
        ("Client / holder", client.holder, "Explicit holder; not inferred from filenames or statements."),
        ("Input folder", label(client.input_dir), "Client-specific broker, optional previous and statements folders; no hardcoded machine paths."),
        ("Market mapping", label(BUNDLED_MARKET), "Bundled stock, RBI and SBI workbooks are mapped relative to build_report.py; per-client market/ can override individual files."),
        ("Cost basis policy", "Broker-reported basis", "Lot Working AA is editable; cash price, acquisition FMV and prior workbook are separately visible."),
    ]
    for index, (name, value, note) in enumerate(settings_rows, 6):
        variant = "stripe" if index % 2 else "text"
        kind = "date" if isinstance(value, date) else ("rate" if name == "RBI USD/INR reference rate" else "wrap")
        if index == 7:
            formula(settings, index, 1, f'=IFERROR(LOOKUP(B7,\'RBI USD\'!$A$7:$A${rbi_end},\'RBI USD\'!$A$7:$A${rbi_end}),"")', style(f, "calc", kind), value)
        elif index == 8:
            formula(settings, index, 1, f'=IFERROR(LOOKUP(B7,\'RBI USD\'!$A$7:$A${rbi_end},\'RBI USD\'!$B$7:$B${rbi_end}),"")', style(f, "calc", kind), value)
        elif index == 9:
            formula(settings, index, 1, '=IF(B8=B7,"Exact RBI reference date","Last published RBI reference on or before valuation date")', style(f, "calc", kind), value)
        else:
            write_cell(settings, index, 1, value, style(f, variant, kind))
        write_cell(settings, index, 0, name, style(f, variant, "wrap"))
        settings.merge_range(index, 2, index, 4, note, style(f, variant, "wrap"))
        settings.set_row(index, 42)
    for index, (name, url) in enumerate((("CBDT Notification 114/2026 – Rules and Form 1", RULE_URL), ("CBDT Supplementary FAQs – Q55, Q73, Q93", FAQ_URL), ("RBI reference rate archive", RBI_URL)), 18):
        settings.write(index, 0, name, f["link"]); settings.merge_range(index, 1, index, 4, url, f["link"]); settings.write_url(index, 1, url, f["link"], url)

    lists = sheets["Lists"]
    lists.write_row(0, 0, ["Residential status", "Security type", "Country", "Stock / ticker"])
    for row, value in enumerate(["Resident", "Non-Resident", "Resident but Not Ordinarily Resident (RNOR)"], 1): lists.write(row, 0, value)
    for row, value in enumerate(["Equity shares", "Preference shares", "Debentures", "Bonds", "Mutual fund units", "Other securities"], 1): lists.write(row, 1, value)
    countries = list(dict.fromkeys(["United States of America", "India", "United Kingdom", "Canada", "Germany", "Australia", "Singapore", "Japan", "Hong Kong", "Other"] + [meta["country"] for meta in metadata.values() if meta["country"]]))
    for row, value in enumerate(countries, 1): lists.write(row, 2, value)
    for row, value in enumerate(tickers, 1): lists.write(row, 3, value)
    wb.define_name("ResidentialStatus", "='Lists'!$A$2:$A$4")
    wb.define_name("SecurityType", "='Lists'!$B$2:$B$7")
    wb.define_name("MarketCountry", f"='Lists'!$C$2:$C${1 + len(countries)}")
    wb.define_name("StockTicker", f"='Lists'!$D$2:$D${1 + len(tickers)}")

    stock_rows = []
    for row in stocks:
        stock_rows.append([(row["date"], "date"), (row["ticker"], "text"), (row["close"], "usd"), (row["high"], "usd"), (row["low"], "usd"), (row["open"], "usd"), (row["volume"], "int"), (row["source"], "wrap"), (row["row"], "int"), (metadata[row["ticker"]]["exchange"], "text"), (metadata[row["ticker"]]["country"], "text")])
    market_sheet(sheets["Stock Prices"], ["Date", "Stock / ticker", "Close/Last (USD)", "High (USD)", "Low (USD)", "Open (USD)", "Volume", "Source", "Source row", "Exchange", "Country"], stock_rows, f,
                 "Stock Prices | daily history", f"Client tickers: {', '.join(tickers)}. Quote = average of low and high on the selected date, not Close/Last.", [18, 15, 19, 18, 18, 18, 18, 55, 12, 21, 30], [(0, 6, "DAILY MARKET DATA"), (7, 10, "PROVENANCE")])
    sheets["Stock Prices"].conditional_format(6, 0, stock_end - 1, 1, {"type": "formula", "criteria": "=$A7=Settings!$B$7", "format": f["calc_date"]})
    rbi_rows = [[(row["date"], "date"), (row["rate"], "rate"), (row["unit"], "int"), (row["per1"], "rate"), (source_name(client.market["rbi"]), "text"), (row["row"], "int")] for row in rbi]
    market_sheet(sheets["RBI USD"], ["Date", "RBI reference (INR/USD)", "Unit (FC)", "Rate per 1 FC", "Source", "Source row"], rbi_rows, f,
                 "RBI USD | reference-rate history", f"Full selected RBI/FBIL USD series. FADS uses the last publication on or before 31-Mar-2026: {fmt_date(fx['date'])} (₹{fx['rate']}).", [19, 28, 16, 22, 30, 13], [(0, 3, "RBI / FBIL REFERENCE • NOT SBI"), (4, 5, "PROVENANCE")])
    sheets["RBI USD"].conditional_format(6, 0, rbi_end - 1, 1, {"type": "formula", "criteria": "=$A7=Settings!$B$8", "format": f["calc_date"]})
    sbi_rows = [[(row["date"], "date"), (row["card"], "text"), (row["rate"], "rate"), (row["sell"], "rate"), (row["bill_buy"], "rate"), (row["bill_sell"], "rate"), (row["travel_buy"], "rate"), (row["travel_sell"], "rate"), (row["cn_buy"], "rate"), (row["cn_sell"], "rate"), (source_name(client.market["sbi"]), "text"), (row["row"], "int"), (row["timestamp"], "datetime")] for row in sbi]
    market_sheet(sheets["SBI USD"], ["Date", "Card time (latest)", "TT BUY (INR/USD)", "TT SELL", "BILL BUY", "BILL SELL", "FOREX TRAVEL CARD BUY", "FOREX TRAVEL CARD SELL", "CN BUY", "CN SELL", "Source", "Source row", "Card timestamp (source)"], sbi_rows, f,
                 "SBI USD | historical TT BUY", "Latest positive TT BUY card per date for historical acquisition/sale reference; not the FADS conversion rate.", [19, 19, 23, 18, 18, 18, 23, 23, 18, 18, 30, 13, 25], [(0, 9, "HISTORICAL SBI TT BUY • REFERENCE ONLY"), (10, 12, "PROVENANCE")])

    lot_ws = sheets["Lot Working"]
    lot_widths = [15, 14, 17, 23, 50, 27, 20, 18, 32, 19, 18, 19, 20, 20, 20, 18, 18, 19, 22, 24, 23, 25, 24, 25, 25, 25, 28, 25, 24, 25, 25, 25, 27, 23, 23, 28, 25, 22, 25, 23, 28, 29, 28, 25, 23, 28, 50, 38, 50, 54, 28, 29, 55]
    in_scope = sum(lot["scope"] != "Acquired after valuation" for lot in lots)
    setup_sheet(lot_ws, "Lot Working | stock and FX date audit", f"{in_scope} in-scope lot(s); {len(lots) - in_scope} post-cutoff acquisition(s) shown separately. Blue = editable; green = formulas. Source quantities are not reduced to RSU net shares.", lot_widths, f, [(0, 8, "LOT ID / ACQUISITION / RESIDENCY"), (9, 20, "QUANTITY / SALE / STOCK DATES"), (21, 32, "COST / RULE 3 / ASSET VALUE"), (33, 45, "RBI / SBI / HISTORICAL DATES"), (46, 52, "EVIDENCE / OPTIONAL ADJUSTMENT")], freeze=(6, 3), zoom=75)
    header(lot_ws, LOT_HEADERS, f, calculated={10, 11, 13, 14, 15, 16, 17, 18, 20, 22, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 41, 42, 43, 44, 45, 51, 52})
    for index, lot in enumerate(lots, 6):
        r = index + 1
        variant = "stripe" if index % 2 else "text"
        lot_ws.set_row(index, 55)
        for col in range(len(LOT_HEADERS)): write_cell(lot_ws, index, col, None, style(f, variant, "text"))
        text = lambda col, value: write_cell(lot_ws, index, col, value, style(f, variant, "wrap" if col in (4, 46, 47, 48, 49, 52) else "text"))
        val = lambda col, value, kind="usd": write_cell(lot_ws, index, col, value, style(f, variant, kind))
        calc = lambda col, expression, value=None, kind="money": formula(lot_ws, index, col, expression, style(f, "calc", kind), value)
        text(0, lot["id"]); text(1, lot["ticker"]); text(2, lot["plan"]); text(3, lot["grant"]); text(4, f'{lot["file"]} • {lot["sheet"]} row {lot["row"]}')
        text(5, lot["scope"]); val(6, lot["acq"], "date")
        formula(lot_ws, index, 7, fy_formula(f"G{r}"), style(f, "calc", "text"), fy(lot["acq"]))
        write_cell(lot_ws, index, 8, None, style(f, "input", "wrap"))
        val(9, lot["qty"], "qty")
        calc(10, f'=IF(F{r}="Held at valuation",J{r},0)', lot["held"], "qty")
        calc(11, f'=IF(F{r}="Sold before valuation",J{r},0)', lot["sold_before"], "qty")
        val(12, lot["sale"], "date")
        calc(13, '=Settings!$B$7', VALUATION, "date")
        calc(14, stock_date_formula(r, stock_end), lot["stock_date"], "date")
        for col, key, stock_col in ((15, "low", "E"), (16, "high", "D"), (17, "close", "C")):
            calc(col, quote_formula(r, stock_col, stock_end), lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(18, f'=IF(COUNT(P{r}:Q{r})=2,AVERAGE(P{r}:Q{r}),"")', lot["average"], "usd")
        val(19, lot["proceeds"])
        calc(20, f'=IF(AND(ISNUMBER(T{r}),J{r}>0),T{r}/J{r},"")', lot["sale_per_share"], "usd")
        val(21, lot["basis"])
        calc(22, f'=IF(COUNT(J{r},V{r})=2,J{r}*V{r},"")', lot["basis_total"], "usd")
        val(23, lot["acq_fmv"]); val(24, lot["cash"]); val(25, lot["ordinary"])
        formula(lot_ws, index, 26, f'=IF(ISNUMBER(V{r}),V{r},"")', style(f, "input", "usd"), lot["basis"])
        calc(27, f'=IF(COUNT(J{r},AA{r})=2,J{r}*AA{r},"")', lot["basis_total"], "usd")
        calc(28, f'=IF(OR(F{r}="Held at valuation",F{r}="Sold before valuation"),IF(COUNT(AB{r},Settings!$B$9)=2,AB{r}*Settings!$B$9,""),"")', lot["cost_inr"])
        calc(29, f'=IF(F{r}="Held at valuation",IF(COUNT(J{r},S{r})=2,J{r}*S{r},""),IF(F{r}="Sold before valuation",IF(ISNUMBER(T{r}),T{r},""),""))', lot["vii_usd"], "usd")
        calc(30, f'=IF(ISNUMBER(AD{r}),AD{r}*Settings!$B$9,"")', lot["vii_inr"])
        calc(31, f'=IF(COUNT(AC{r},AE{r})=2,MAX(AC{r},AE{r}),"")', lot["fmv"])
        calc(32, f'=IF(COUNT(AC{r},AE{r},AF{r})=3,MAX(AC{r},AE{r},AF{r}),"")', lot["asset"])
        calc(33, '=Settings!$B$9', fx["rate"], "rate")
        calc(34, '=Settings!$B$8', fx["date"], "date")
        calc(35, f'=IF(ISNUMBER(G{r}),EOMONTH(G{r},-1),"")', lot["acq_fx_target"], "date")
        calc(36, historical_formula(f"AJ{r}", "A", sbi_end), lot["acq_fx"]["date"] if lot["acq_fx"] else None, "date")
        calc(37, historical_formula(f"AJ{r}", "C", sbi_end), lot["acq_fx"]["rate"] if lot["acq_fx"] else None, "rate")
        val(38, lot["prior"].get("price")); val(39, lot["prior"].get("fx"), "rate"); val(40, lot["prior"].get("cost"), "money")
        calc(41, f'=IF(COUNT(AB{r},AL{r})=2,AB{r}*AL{r},"")', lot["historical_selected"])
        calc(42, f'=IF(ISNUMBER(M{r}),EOMONTH(M{r},-1),"")', lot["sale_fx_target"], "date")
        calc(43, historical_formula(f"AQ{r}", "A", sbi_end), lot["sale_fx"]["date"] if lot["sale_fx"] else None, "date")
        calc(44, historical_formula(f"AQ{r}", "C", sbi_end), lot["sale_fx"]["rate"] if lot["sale_fx"] else None, "rate")
        calc(45, f'=IF(COUNT(T{r},AS{r})=2,T{r}*AS{r},"")', lot["historical_sale"])
        text(46, f'{lot["stock"]["source"]} • {lot["stock"]["sheet"]} row {lot["stock"]["row"]}' if lot["stock"] else "No stock quote in supplied history")
        text(47, f'{source_name(client.market["rbi"])} row {fx["row"]}; {source_name(client.market["sbi"])} row {lot["acq_fx"]["row"]}' if lot["acq_fx"] else f'{source_name(client.market["rbi"])} row {fx["row"]}; SBI acquisition history missing')
        text(48, lot["source_cost"] + ("; ESPP: compare broker basis with cash price and acquisition FMV" if lot["plan"] == "ESPP" else ""))
        method = ("Rule 3(1)(c)(i): held; quoted average low/high on selected date" if lot["scope"] == "Held at valuation" else ("Rule 3(2): transferred before valuation; higher of cost and actual sale proceeds" if lot["scope"] == "Sold before valuation" else "Excluded: acquired after valuation; shown for audit only"))
        if lot["scope"] == "Held at valuation" and lot["sale"]: method += "; sale after cutoff, still held at valuation"
        text(49, method)
        write_cell(lot_ws, index, 50, None, style(f, "input", "usd"))
        calc(51, f'=IF(ISNUMBER(AG{r}),IF(ISNUMBER(AY{r}),MAX(0,AG{r}-AY{r}*Settings!$B$9),AG{r}),"")', lot["asset"])
        status = "EXCLUDED – acquired after valuation" if lot["scope"] == "Acquired after valuation" else ("REVIEW – residential status / cost basis" if lot["plan"] == "ESPP" else "REVIEW – residential status")
        formula(lot_ws, index, 52, f'=IF(F{r}="Acquired after valuation","EXCLUDED – acquired after valuation",IF(I{r}="",IF(C{r}="ESPP","REVIEW – residential status / cost basis","REVIEW – residential status"),IF(C{r}="ESPP","REVIEW – cost basis","Review eligibility / source")))', style(f, "warn", "wrap"), status)
    validation(lot_ws, 6, 5 + len(lots), 8, "=ResidentialStatus", "Confirm status for this acquisition year; not inferred from addresses or dates.")
    lot_ws.data_validation(6, 26, 5 + len(lots), 26, {"validate": "decimal", "criteria": ">=", "value": 0, "ignore_blank": True, "input_title": "Cost basis override", "input_message": "Default = broker basis. Enter a supported USD/share cost to override.", "error_type": "stop"})
    lot_ws.data_validation(6, 50, 5 + len(lots), 50, {"validate": "decimal", "criteria": ">=", "value": 0, "ignore_blank": True, "input_title": "Rule 3(3) reinvestment", "input_message": "Only enter USD proceeds actually reinvested in a new asset; no default is assumed.", "error_type": "stop"})
    lot_ws.autofilter(5, 0, 5 + len(lots), len(LOT_HEADERS) - 1)
    lot_ws.conditional_format(6, 8, 5 + len(lots), 8, {"type": "blanks", "format": f["warn_text"]})

    main = sheets["Form 1 Stocks"]
    main_widths = [21, 39, 36, 20, 23, 29, 29, 32, 26, 45, 36, 40, 29, 22, 27, 35, 16, 21, 42, 19, 19, 25, 25, 24, 25, 27, 43, 43, 34, 30, 34, 48, 24, 27, 30, 33, 34, 58, 45, 65]
    setup_sheet(main, "FADS 2026 | Form No. 1 • Stock declaration", "Declaration Under Rule 5 Of The Foreign Assets Of Small Taxpayers–Disclosure Scheme Rules, 2026 | Annexure A5(a) – quoted shares and securities", main_widths, f, [(0, 7, "FORM 1 • IDENTITY / HOLDING"), (8, 15, "FORM 1 • VALUATION / RULE 3"), (16, 39, "AUDIT • STOCK, EXCHANGE & SOURCE DATES")], freeze=(6, 3), zoom=75)
    header(main, MAIN_HEADERS, f, calculated={8, 12, 14, 15, 17, 19, 20, 21, 22, 23, 24, 25, 26, 28, 29, 30, 33, 34, 35, 38})
    main.merge_range(2, 0, 2, 3, "VALUATION DATE  |  31-Mar-2026", f["kpi"])
    main.merge_range(2, 4, 2, 7, f"RBI USD/INR  |  ₹{fx['rate']} • {fmt_date(fx['date'])}", f["kpi"])
    held_parts = [f"{symbol} {sum(lot['held'] for lot in lots if lot['ticker'] == symbol):g}" for symbol in tickers if any(lot['ticker'] == symbol and lot['held'] for lot in lots)]
    held_total = sum(lot["held"] for lot in lots)
    main.merge_range(2, 8, 2, 11, f"HELD AT CUTOFF  |  {' + '.join(held_parts) or '0'} = {held_total:g} shares", f["kpi"])
    main.merge_range(2, 12, 2, 15, "", f["kpi"])
    total_asset = sum_groups(groups, "asset")
    formula(main, 2, 12, f'="WORKING TOTAL  |  ₹"&TEXT(P{total_row},"#,##0.00")', f["kpi"], f"WORKING TOTAL  |  ₹{total_asset:,.2f}" if total_asset is not None else "WORKING TOTAL  |  incomplete")
    main.set_row(2, 29)
    main.merge_range(3, 0, 3, 15, f"Blue = editable / missing confirmation • Green = formulas • Amber = review • Quoted value = average of low and high, not close • {len(client.warnings)} input/review warning(s); see Guide / Reconciliation", f["note"])
    main.set_row(3, 28)
    for index, (group, data) in enumerate(groups.items(), 6):
        r = index + 1
        first, last = group_ranges[group]
        ticker = data["ticker"]
        scope = data["scope"]
        lot = data["lots"][0]
        meta = metadata[ticker]
        variant = "stripe" if index % 2 else "text"
        main.set_row(index, 95 if len(data["dates"]) > 5 else 65)
        for col in range(len(MAIN_HEADERS)): write_cell(main, index, col, None, style(f, variant, "text"))
        val = lambda col, value, kind="text": write_cell(main, index, col, value, style(f, variant, kind))
        calc = lambda col, expression, value=None, kind="money": formula(main, index, col, expression, style(f, "calc", kind), value)
        val(0, group); val(1, f'{ticker} common stock – {"held at valuation" if scope == "Held at valuation" else "transferred before valuation"}', "wrap"); val(2, meta["issuer"], "wrap")
        calc(3, f'={complete_sum("J", first, last)}', data["qty"], "qty")
        write_cell(main, index, 4, "Equity shares", style(f, "input", "text"))
        val(5, meta["exchange"]); write_cell(main, index, 6, meta["country"], style(f, "input", "text")); val(7, client.holder, "wrap")
        calc(8, f'={complete_sum("AC", first, last)}', data["cost"])
        val(9, date_list(data["dates"]), "wrap")
        min_formula = f'MIN({ref("Lot Working", "G", first, last)})'
        formula(main, index, 10, f'=IF({min_formula}=0,"",IF(MONTH({min_formula})>=4,YEAR({min_formula})&"-"&RIGHT(YEAR({min_formula})+1,2),YEAR({min_formula})-1&"-"&RIGHT(YEAR({min_formula}),2)))', style(f, "calc", "text"), fy(data["dates"][0]))
        write_cell(main, index, 11, None, style(f, "input", "wrap"))
        calc(12, f'={complete_sum("AE", first, last)}', data["vii"])
        calc(13, '=Settings!$B$7', VALUATION, "date")
        calc(14, f'={complete_sum("AF", first, last)}', data["fmv"])
        calc(15, f'=IF(COUNT(I{r},M{r},O{r})=3,MAX(I{r},M{r},O{r}),"")', data["asset"])
        val(16, ticker)
        calc(17, f"='Lot Working'!O{first}", lot["stock_date"], "date")
        val(18, stock_basis(lot), "wrap")
        for col, lot_col, key in ((19, "P", "low"), (20, "Q", "high"), (21, "R", "close")):
            calc(col, f"='Lot Working'!{lot_col}{first}", lot["stock"].get(key) if lot["stock"] else None, "usd")
        calc(22, f'=IF(ISNUMBER(AG{r}),IF(D{r}>0,AH{r}/D{r},""),IF(COUNT(T{r}:U{r})=2,AVERAGE(T{r}:U{r}),""))', lot["sale_per_share"] if scope == "Sold before valuation" else lot["average"], "usd")
        calc(23, '=Settings!$B$8', fx["date"], "date")
        calc(24, '=Settings!$B$9', fx["rate"], "rate")
        calc(25, '=Settings!$B$7', VALUATION, "date")
        calc(26, '=Settings!$B$10', "Last published RBI reference on or before valuation date" if fx["date"] != VALUATION else "Exact RBI reference date", "wrap")
        val(27, "Broker basis: G&L adjusted / ByStatus estimated or standard input; lot overrides available", "wrap")
        calc(28, f'=IF(COUNT(I{r},M{r})=2,MAX(I{r},M{r}),"")', data["aggregate"])
        calc(29, f'=IF(COUNT(O{r},AC{r})=2,O{r}-AC{r},"")', data["excess"])
        if data["prior"] is not None:
            calc(30, f'={complete_sum("AO", first, last)}', data["prior"])
        else:
            calc(30, f'={complete_sum("AO", first, last)}', None)
        val(31, date_list(data["fx_dates"]), "wrap")
        if scope == "Sold before valuation":
            val(32, lot["sale"], "date")
            calc(33, f'={complete_sum("T", first, last)}', data["sale"], "usd")
        calc(34, f'=SUM({ref("Lot Working", "AY", first, last)})', 0, "usd")
        calc(35, f'={complete_sum("AZ", first, last)}', data["asset"])
        val(36, "; ".join(data["years"]), "wrap")
        if scope == "Held at valuation":
            note = f"Held at {fmt_date(VALUATION)}; current holdings grouped by issuer."
            after = [lot for lot in data["lots"] if lot["sale"] and lot["sale"] > VALUATION]
            if after: note += f" {sum(lot['qty'] for lot in after):g} shares sold after cutoff are still held at valuation."
        else:
            note = f"Rule 3(2): {data['qty']:g} {ticker} shares sold {fmt_date(lot['sale'])}; actual proceeds are used. No reinvestment deduction assumed."
        val(37, note, "wrap")
        issues = []
        if not meta["issuer"]: issues.append("issuer")
        if not meta["exchange"]: issues.append("exchange")
        if not meta["country"]: issues.append("country")
        status = "REVIEW – residential status missing" + ("; confirm " + ", ".join(issues) if issues else "")
        formula(main, index, 38, f'=IF(L{r}="","REVIEW – residential status missing"&IF(OR(C{r}="",F{r}="",G{r}=""),"; confirm issuer / exchange / country",""),IF(OR(C{r}="",F{r}="",G{r}=""),"REVIEW – confirm issuer / exchange / country","Review cost basis / eligibility"))', style(f, "warn", "wrap"), status)
        files = sorted({lot["file"] for lot in data["lots"]})
        stock_sources = sorted({lot["stock"]["source"] for lot in data["lots"] if lot["stock"]})
        val(39, "; ".join(files + stock_sources + [source_name(client.market["rbi"])]), "wrap")
    for col in range(len(MAIN_HEADERS)):
        variant = "input" if col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 16, 17, 19, 20, 21, 23, 24) else "text"
        kind = "wrap" if col in (1, 9, 10, 11, 38, 39) else ("qty" if col == 3 else ("money" if col in (8, 12) else ("date" if col in (13, 17, 23, 25, 32) else ("rate" if col == 24 else ("usd" if col in (19, 20, 21, 22, 33, 34) else "text")))))
        write_cell(main, manual_index, col, None, style(f, variant, kind))
    main.set_row(manual_index, 58)
    main.write(manual_index, 0, "NEW-01", f["input_text"])
    main.write(manual_index, 39, "Optional manual row; enter supported values. Known lots are calculated on Lot Working.", f["note"])
    for col, expression, value, kind in ((13, '=Settings!$B$7', VALUATION, "date"), (23, '=Settings!$B$8', fx["date"], "date"), (24, '=Settings!$B$9', fx["rate"], "rate"), (25, '=Settings!$B$7', VALUATION, "date")):
        formula(main, manual_index, col, expression, style(f, "calc", kind), value)
    for col, expression in ((14, f'=IF(COUNT(I{manual_row},M{manual_row})=2,MAX(I{manual_row},M{manual_row}),"")'), (15, f'=IF(COUNT(I{manual_row},M{manual_row},O{manual_row})=3,MAX(I{manual_row},M{manual_row},O{manual_row}),"")'), (28, f'=IF(COUNT(I{manual_row},M{manual_row})=2,MAX(I{manual_row},M{manual_row}),"")'), (29, f'=IF(COUNT(O{manual_row},AC{manual_row})=2,O{manual_row}-AC{manual_row},"")')):
        formula(main, manual_index, col, expression, style(f, "calc", "money"))
    main.merge_range(total_index, 0, total_index, 2, "TOTAL • held + separately transferred; not current holdings", f["total"])
    main.set_row(total_index, 32)
    for col, key in ((3, "qty"), (8, "cost"), (12, "vii"), (14, "fmv"), (15, "asset"), (28, "aggregate"), (29, "excess"), (30, "prior"), (33, "sale"), (34, "reinvestment"), (35, "asset")):
        value = 0 if key == "reinvestment" else sum_groups(groups, key)
        letter = xl_col_to_name(col)
        formula(main, total_index, col, f'=IF(COUNT({letter}7:{letter}{manual_row-1})=ROWS({letter}7:{letter}{manual_row-1}),SUM({letter}7:{letter}{manual_row}),"")' if key == "prior" else f'=SUM({letter}7:{letter}{manual_row})', f["total_qty"] if col == 3 else (f["total_usd"] if col in (33, 34) else f["total_money"]), value)
    main.merge_range(total_index + 1, 0, total_index + 1, 15, "Default (ix) is the sum of per-lot higher-of values; the aggregate higher-of alternative is shown separately. The final asset column is MAX(v,vii,ix). The optional reinvestment adjustment is not assumed.", f["note"])
    main.set_row(total_index + 1, 30)
    main.autofilter(5, 0, manual_index, len(MAIN_HEADERS) - 1)
    validation(main, 6, manual_index, 4, "=SecurityType", "Quoted securities in this report are equity shares.")
    validation(main, 6, manual_index, 6, "=MarketCountry", "Country of the established securities market.")
    validation(main, 6, manual_index, 11, "=ResidentialStatus", "Confirm residential status for the relevant acquisition year; not inferred from source files.")
    validation(main, manual_index, manual_index, 16, "=StockTicker", "Optional manual row: select an available ticker; add source evidence before filing.")
    main.conditional_format(6, 11, manual_index - 1, 11, {"type": "blanks", "format": f["warn_text"]})
    main.conditional_format(6, 29, manual_index - 1, 29, {"type": "cell", "criteria": ">", "value": 0, "format": f["warn_money"]})
    main.set_print_scale(65)

    rec = sheets["Reconciliation"]
    rec_headers = ["Control", "Ticker", "Evidence / date", "Source quantity", "Working quantity", "Difference", "Result", "Notes / action"]
    setup_sheet(rec, "Reconciliation | source quantities and scope", "Statement controls at 31 March 2026; missing optional statements are explicitly marked, never treated as matches.", [40, 15, 31, 21, 21, 18, 28, 105], f, [(0, 2, "CONTROL / DATE"), (3, 6, "QUANTITY / RESULT"), (7, 7, "NOTES")], freeze=(6, 2), zoom=95)
    header(rec, rec_headers, f, calculated={4, 5, 6})
    controls = []
    for symbol in tickers:
        held = sum(lot["held"] for lot in lots if lot["ticker"] == symbol)
        if not held: continue
        matching = [row for row in statements if row["ticker"] == symbol and row["date"] == VALUATION]
        if matching:
            statement = matching[-1]
            controls.append((f"{symbol} – held at valuation", symbol, statement["date"], statement["qty"], held, statement["qty"] - held, "MATCH" if held == statement["qty"] else "REVIEW", f'{statement["file"]}, page/row {statement["page"]}; working includes post-cutoff sales still held at valuation.'))
        else:
            controls.append((f"{symbol} – held at valuation", symbol, VALUATION, None, held, None, "NOT PROVIDED", "No matching valuation statement. Optional; working quantity comes from broker holdings and post-cutoff sales."))
    for symbol in tickers:
        sold = [lot for lot in lots if lot["ticker"] == symbol and lot["scope"] == "Sold before valuation"]
        if sold:
            for sale_date in sorted({lot["sale"] for lot in sold}):
                selected = [lot for lot in sold if lot["sale"] == sale_date]
                qty = sum(lot["qty"] for lot in selected)
                controls.append((f"{symbol} – transferred before valuation", symbol, sale_date, qty, qty, 0, "BROKER SOURCE", "; ".join(sorted({f'{lot["file"]} row {lot["row"]}' for lot in selected})) + "; source/working are from broker, not an independent statement match."))
        after = [lot for lot in lots if lot["ticker"] == symbol and lot["sale"] and lot["sale"] > VALUATION and lot["scope"] == "Held at valuation"]
        if after:
            qty = sum(lot["qty"] for lot in after)
            controls.append((f"{symbol} – sold after valuation", symbol, max(lot["sale"] for lot in after), qty, qty, 0, "INCLUDED AT CUTOFF", "Broker sale after cutoff; shares are still held at 31-Mar-2026 and included in held quantity."))
        excluded = [lot for lot in lots if lot["ticker"] == symbol and lot["scope"] == "Acquired after valuation"]
        if excluded:
            qty = sum(lot["qty"] for lot in excluded)
            controls.append((f"{symbol} – acquired after valuation", symbol, min(lot["acq"] for lot in excluded), qty, qty, 0, "EXCLUDED", "Broker acquisition after cutoff; excluded from Form 1 value but shown in Lot Working."))
    for index, (name, symbol, d, source_qty, working_qty, difference, status, note) in enumerate(controls, 6):
        variant = "stripe" if index % 2 else "text"
        rec.set_row(index, 52)
        for col, value in enumerate((name, symbol, d, source_qty, working_qty, difference, status, note)):
            kind = "date" if col == 2 else ("qty" if col in (3, 4, 5) else ("wrap" if col in (0, 7) else "text"))
            if col == 5:
                formula(rec, index, col, f'=IF(COUNT(D{index+1}:E{index+1})=2,D{index+1}-E{index+1},"")', style(f, "calc", "qty"), value)
            elif col == 6:
                formula(rec, index, col, f'=IF(F{index+1}="","NOT PROVIDED",IF(F{index+1}=0,"{status}","REVIEW"))', style(f, "calc", "text"), value)
            else:
                write_cell(rec, index, col, value, style(f, variant, kind))
    rec.autofilter(5, 0, 5 + len(controls), len(rec_headers) - 1)
    rec.conditional_format(6, 5, 5 + len(controls), 5, {"type": "cell", "criteria": "!=", "value": 0, "format": f["warn_qty"]})
    reviews = ["Residential status is not in broker sources. Confirm it for each relevant acquisition year; grouped Form 1 rows and Lot Working inputs are blank.",
               "Cost basis default = broker-reported basis. Cash price, acquisition FMV and prior workbook are separately visible; confirm Indian cost treatment, particularly ESPP.",
               "Rule 3(3) reinvestment: no deduction assumed. Optional USD input is in Lot Working AY; provide evidence before entering any amount.",
               "The grouped (ix) is the sum of per-lot higher-of values; aggregate MAX(cost, market/sale) is shown separately. Confirm grouping / filing treatment if needed.",
               "This working paper does not determine eligibility, category, tax or fee. Review before filing."] + client.warnings
    rec.merge_range(8 + len(controls), 0, 8 + len(controls), 7, "OPEN REVIEW ITEMS", f["section"])
    for index, note in enumerate(reviews, 9 + len(controls)):
        rec.merge_range(index, 0, index, 7, note, f["warn_wrap"]); rec.set_row(index, 35)

    stmt = sheets["Statements"]
    stmt_headers = ["Statement file", "Statement period end", "Ticker", "Shares", "Share price USD", "PDF page / source row", "Valuation control", "Notes"]
    setup_sheet(stmt, "Statements | extracted position controls", "Recognized broker statement positions are optional. No statement is not treated as a match.", [60, 25, 16, 19, 24, 24, 28, 75], f, [(0, 5, "BROKER STATEMENT EVIDENCE"), (6, 7, "CONTROL / NOTES")], freeze=(6, 2), zoom=95)
    header(stmt, stmt_headers, f)
    for index, row in enumerate(statements, 6):
        variant = "stripe" if index % 2 else "text"
        for col, (value, kind) in enumerate([(row["file"], "wrap"), (row["date"], "date"), (row["ticker"], "text"), (row["qty"], "qty"), (row["price"], "usd"), (row["page"], "int"), ("31-Mar-2026 control" if row["date"] == VALUATION else "Historical control", "text"), ("Source position line; not a Rule 3 quoted average.", "wrap")]):
            write_cell(stmt, index, col, value, style(f, variant, kind))
        stmt.set_row(index, 34)
    if not statements:
        stmt.merge_range(6, 0, 6, 7, "No statement positions supplied/extracted; see Reconciliation (NOT PROVIDED).", f["warn_wrap"])
    stmt.autofilter(5, 0, max(6, 5 + len(statements)), len(stmt_headers) - 1)

    source = sheets["Source Index"]
    source_headers = ["Copied / selected file", "Folder / relative path", "Use / evidence", "Dates / rows / notes"]
    setup_sheet(source, "Source Index | client and bundled provenance", "Market files are bundled and mapped relative to the project; client inputs are read from their explicit folder. Optional missing inputs are listed below.", [65, 100, 50, 115], f, [(0, 1, "SOURCE FILE"), (2, 3, "USE / EVIDENCE")], freeze=(6, 1), zoom=85)
    header(source, source_headers, f)
    source_rows = [(path.name, label(path), role, detail) for path, role, detail in client.sources.values()]
    if not client.previous: source_rows.append(("Not supplied (optional)", "previous/", "Prior workbook", "No prior workbook provided; prior comparison columns are blank."))
    if not client.statements: source_rows.append(("Not supplied (optional)", "statements/", "Broker statements", "No statements provided; reconciliation is NOT PROVIDED, not MATCH."))
    for index, row in enumerate(source_rows, 6):
        variant = "stripe" if index % 2 else "text"
        for col, value in enumerate(row): write_cell(source, index, col, value, style(f, variant, "wrap"))
        source.set_row(index, 46)
    source.autofilter(5, 0, 5 + len(source_rows), len(source_headers) - 1)

    guide = sheets["Guide"]
    setup_sheet(guide, "Guide | how to use and review", "Read before filing. This is a calculation working paper, not an electronic Form 1 or a tax opinion.", [38, 115, 85], f, [(0, 2, "METHOD / INPUT / REVIEW")], freeze=(6, 1), zoom=95)
    guide.write(5, 0, "Topic", f["header"]); guide.merge_range(5, 1, 5, 2, "Instruction / rule / source", f["header"])
    guide_rows = [
        ("Start here", f"Form 1 Stocks contains {len(groups)} populated group(s) for {client.holder}. NEW-01 is optional and does not affect totals until values are entered."),
        ("Date of valuation", "Fixed at 31 March 2026 under Rule 2(1)(e). Do not use a prior workbook snapshot or calendar-year peak as a substitute."),
        ("Quoted market value", "Rule 3(1)(c)(i)(II): average of low and high on the valuation date; if no trading, immediately preceding trading date. The selected stock date is visible; closing price is reference only."),
        ("RBI exchange rate", f"Rule 3(4) and Supplementary FAQ Q55: selected RBI reference {fmt_date(fx['date'])}, ₹{fx['rate']}. Do not use SBI TT BUY or historical acquisition FX for FADS conversion."),
        ("Cost (v) policy", "Default = broker-reported USD/share basis. Lot Working AA is editable; cash price, acquisition FMV, ordinary income and optional prior comparison are separately visible. Confirm Indian cost treatment, particularly ESPP."),
        ("Field (vii) label", "The requested label ‘Value as determined under Rule 3(1)(c)(I) (In ₹)’ is preserved. For quoted shares the market method is Rule 3(1)(c)(i)(II); (vii) uses quoted average × shares, or actual sale proceeds for a pre-cutoff transfer under Rule 3(2)."),
        ("FMV (ix) / asset value", "Lot Working computes (ix) = MAX(cost, market/sale). Grouped (ix) sums lot maxima. Asset Value = MAX((v),(vii),(ix)); an aggregate MAX alternative and difference are shown separately."),
        ("Transfers / post-cutoff", "Sales before valuation are separate under Rule 3(2); sales after valuation remain held at cutoff; acquisitions after valuation are excluded but shown for audit."),
        ("Rule 3(3) reinvestment", "Optional USD input in Lot Working AY; default blank, no deduction assumed. Only enter proceeds actually invested in a new asset, supported by evidence."),
        ("Dates / history", "Form 1 Stocks shows selected stock and RBI dates; Lot Working adds acquisition/sale dates and historical SBI FX targets/actual dates. Raw histories are in Stock Prices, RBI USD and SBI USD."),
        ("Residential status", "Not inferred from an address or source filename. Leave blank until confirmed for each acquisition year; dropdown offers Resident, Non-Resident and RNOR."),
        ("Grouping / years", "Current holdings are grouped by ticker/issuer; pre-cutoff sales are grouped separately by ticker and sale date. The earliest relevant previous year is shown; Lot Working preserves all dates and years."),
        ("Source / reproducibility", f"Client inputs: {label(client.input_dir)}. Market defaults: FADS-2026/source/market/ (US_Stock_History.xlsx, RBI_USD.xlsx, SBI_TT_BUY_USD.xlsx). No local path edits in code are needed."),
        ("Optional prior / statements", "Prior workbooks and statements are optional. Missing prior comparison stays blank; missing statements are NOT PROVIDED, never MATCH. See Source Index and Reconciliation."),
        ("Filing boundary", "This report does not determine eligibility/category, tax or fee, residential status, cost-basis legal treatment, reinvestment, or whether a particular asset should be declared."),
    ]
    for index, (name, note) in enumerate(guide_rows, 6):
        guide.write(index, 0, name, f["stripe_wrap"] if index % 2 else f["text_wrap"])
        guide.merge_range(index, 1, index, 2, note, f["stripe_wrap"] if index % 2 else f["text_wrap"])
        guide.set_row(index, 50)
    for index, (name, url) in enumerate((("Official Rules / Form 1", RULE_URL), ("Official Supplementary FAQs", FAQ_URL), ("Official RBI reference archive", RBI_URL)), 6 + len(guide_rows) + 1):
        guide.write(index, 0, name, f["link"]); guide.merge_range(index, 1, index, 2, url, f["link"]); guide.write_url(index, 1, url, f["link"], url)
    warning_start = 6 + len(guide_rows) + 5
    guide.merge_range(warning_start, 0, warning_start, 2, "INPUT / REVIEW WARNINGS", f["section"])
    for index, warning in enumerate(client.warnings or ["No optional-input or mapping warnings."], warning_start + 1):
        guide.merge_range(index, 0, index, 2, warning, f["warn_wrap"]); guide.set_row(index, 35)
    wb.close()
    return {"client": client, "lots": lots, "groups": groups, "stocks": stocks, "rbi": rbi, "sbi": sbi, "statements": statements, "fx": fx, "warnings": client.warnings}


def run_client(client=None, input_dir=None, holder=None, output=None, output_dir=None, market_dir=None, use_source=False,
               selected_broker=None, selected_statements=None, selected_previous=None, selected_market=None, stock_sheets=None):
    client = client_from_args(client=client, input_dir=input_dir, holder=holder, output=output, output_dir=output_dir, market_dir=market_dir, use_source=use_source)
    client.selected_broker = selected_broker
    client.selected_statements = selected_statements
    client.selected_previous = selected_previous
    client.selected_market = selected_market
    client.stock_sheets = stock_sheets
    return build_client_report(client)
