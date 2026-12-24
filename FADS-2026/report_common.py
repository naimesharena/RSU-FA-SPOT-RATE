"""Shared, client-independent formatting and Excel helpers for FADS reports."""
from __future__ import annotations

import calendar
import re
from datetime import date, datetime, time, timedelta

VALUATION = date(2026, 3, 31)
RULE_URL = "https://www.incometaxindia.gov.in/documents/d/guest/notification-no-114-2026-pdf"
FAQ_URL = "https://www.incometaxindia.gov.in/documents/d/guest/supplementary-faqs-fast-ds-pdf"
RBI_URL = "https://www.rbi.org.in/scripts/referenceratearchive.aspx"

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


def normalize(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").lower())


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
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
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


def latest(series, target):
    if not target:
        return None
    return next((row for row in reversed(series) if row["date"] <= target), None)


def fmt_date(value):
    return value.strftime("%d-%b-%Y") if value else ""


def date_list(values):
    return "; ".join(fmt_date(value) for value in values)


def ref(sheet, col, first, last=None):
    last = first if last is None else last
    return f"'{sheet}'!${col}${first}:${col}${last}"


def complete_sum(column, first, last):
    if first == last:
        return f'IF(ISNUMBER(\'Lot Working\'!{column}{first}),\'Lot Working\'!{column}{first},"")'
    rng = ref("Lot Working", column, first, last)
    return f'IF(COUNT({rng})=ROWS({rng}),SUM({rng}),"")'


def quote_formula(lot_row, column, stock_end):
    date_ref = f"O{lot_row}"
    ticker_ref = f"B{lot_row}"
    conditions = f"'Stock Prices'!$A$7:$A${stock_end},{date_ref},'Stock Prices'!$B$7:$B${stock_end},{ticker_ref}"
    return f'=IF(OR({date_ref}="",{ticker_ref}=""),"",IF(COUNTIFS({conditions},\'Stock Prices\'!${column}$7:${column}${stock_end},"<>")=0,"",SUMIFS(\'Stock Prices\'!${column}$7:${column}${stock_end},{conditions})))'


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


def validation(ws, first, last, col, source, prompt):
    ws.data_validation(first, col, last, col, {"validate": "list", "source": source, "ignore_blank": True,
        "input_title": "Select or confirm", "input_message": prompt, "error_title": "Choose a listed value", "error_message": "Select a value from the list or leave blank for review.", "error_type": "stop"})
