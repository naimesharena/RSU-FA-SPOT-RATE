"""Client-specific discovery and data import; all market defaults are project-relative."""
from __future__ import annotations

import csv
import json
import os
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field as dataclass_field
from datetime import date, datetime, time
from pathlib import Path

import openpyxl
from pypdf import PdfReader

from single_common import VALUATION, first_num, latest, month_end, normalize, num, to_date

BASE = Path(__file__).resolve().parent.parent
SOURCE = BASE / "inputs"
BUNDLED_MARKET = SOURCE / "market"
CLIENTS = BASE / "clients"
MARKET_FILES = {"stock": "US_Stock_History.xlsx", "rbi": "RBI_USD.xlsx", "sbi": "SBI_TT_BUY_USD.xlsx"}
KNOWN = {
    "AAPL": ("Apple Inc.", "NASDAQ"), "ADBE": ("Adobe Inc.", "NASDAQ"), "AMD": ("Advanced Micro Devices, Inc.", "NASDAQ"),
    "AMZN": ("Amazon.com, Inc.", "NASDAQ"), "AVGO": ("Broadcom Inc.", "NASDAQ"), "GOOGL": ("Alphabet Inc. (Class A)", "NASDAQ"),
    "INTC": ("Intel Corporation", "NASDAQ"), "META": ("Meta Platforms, Inc.", "NASDAQ"), "MSFT": ("Microsoft Corporation", "NASDAQ"),
    "MU": ("Micron Technology, Inc.", "NASDAQ"), "NVDA": ("NVIDIA Corporation", "NASDAQ"), "QCOM": ("QUALCOMM Incorporated", "NASDAQ"),
    "SNDK": ("Sandisk Corporation", "NASDAQ"), "SNPS": ("Synopsys, Inc.", "NASDAQ"), "SOXX": ("iShares Semiconductor ETF", "NYSE Arca"),
}
SUPPORTED = {".xlsx", ".xlsm", ".csv", ".pdf"}


class InputError(ValueError):
    """An actionable missing or malformed client input."""


def slug(value):
    value = re.sub(r"-+", "-", "".join(char if char.isalnum() or unicodedata.category(char).startswith("M") else "-" for char in value.strip().lower())).strip("-")
    if not value:
        raise InputError("Client name must contain at least one letter or digit.")
    return value


def ticker(value):
    text = str(value or "").strip().upper().lstrip("$")
    if ":" in text:
        text = text.rsplit(":", 1)[-1]
    if not text or text in {"--", "N/A", "NONE", "TOTAL", "SUMMARY", "OVERALL TOTAL"}:
        return ""
    if not re.fullmatch(r"[A-Z0-9][A-Z0-9.^/_-]{0,19}", text):
        return ""
    return text


def safe_text(value):
    if value is None or isinstance(value, (date, datetime)):
        return ""
    text = str(value).strip()
    return "" if text in {"--", "-", "N/A", "NA"} else text


def label(path):
    try:
        return path.resolve().relative_to(BASE).as_posix()
    except ValueError:
        return os.path.relpath(path.resolve(), BASE).replace(os.sep, "/")


def header_map(values):
    output = {}
    for index, value in enumerate(values):
        key = normalize(value)
        if key:
            output.setdefault(key, index)
    return output


def field(mapping, values, *aliases, start=0):
    for alias in aliases:
        index = mapping.get(normalize(alias))
        if index is not None and index >= start and index < len(values):
            value = values[index]
            if value is not None and str(value).strip() not in {"", "--", "-"}:
                return value
    return None


def field_any(mapping, *aliases):
    return any(normalize(alias) in mapping for alias in aliases)


def workbook_rows(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            rows = list(csv.reader(stream))
        yield path.stem, rows
        return
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise InputError(f"Cannot read {label(path)}: {exc}") from exc
    try:
        for ws in wb.worksheets:
            yield ws.title, list(ws.iter_rows(values_only=True))
    finally:
        wb.close()


def find_header(rows, predicate):
    for index, row in enumerate(rows[:20]):
        mapping = header_map(row)
        if predicate(mapping):
            return index, mapping
    return None, {}


def is_broker(mapping):
    return (field_any(mapping, "symbol", "ticker", "stock", "stockticker") and
            field_any(mapping, "dateacquired", "acquisitiondate", "purchasedate", "purchase date") and
            field_any(mapping, "sellableqty", "quantity", "shares", "qty", "numberofsecurities"))


def is_prior(mapping):
    return (field_any(mapping, "stockname", "symbol", "ticker", "stock") and
            field_any(mapping, "purchasedate", "acquisitiondate", "dateacquired") and
            field_any(mapping, "shares", "quantity", "qty") and
            field_any(mapping, "sharepriceusd", "shareprice$", "shareprice", "priceusd", "price") and
            field_any(mapping, "inrrate", "acquisitionfx", "fx", "exchangerate") and
            field_any(mapping, "total", "costinr", "acquisitioncostinr"))


def has_prior_layout(path):
    if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
        return False
    for _, rows in workbook_rows(path):
        index, _ = find_header(rows, is_prior)
        if index is not None:
            return True
    return False


@dataclass
class Client:
    name: str
    input_dir: Path
    holder: str = ""
    output: Path | None = None
    market_override: Path | None = None
    config_path: Path | None = None
    config: dict = dataclass_field(default_factory=dict)
    sources: dict = dataclass_field(default_factory=dict)
    warnings: list = dataclass_field(default_factory=list)
    market: dict = dataclass_field(default_factory=dict)
    market_stock_paths: list = dataclass_field(default_factory=list)
    broker: list = dataclass_field(default_factory=list)
    statements: list = dataclass_field(default_factory=list)
    previous: list = dataclass_field(default_factory=list)
    selected_broker: list | None = None
    selected_statements: list | None = None
    selected_previous: list | None = None
    selected_market: dict | None = None
    stock_sheets: dict | None = None

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    def add_source(self, path, role, detail=""):
        self.sources[path.resolve()] = (path, role, detail)

    def metadata(self, symbol):
        configured = self.config.get("issuers", {})
        entry = configured.get(symbol, {}) if isinstance(configured, dict) else {}
        if isinstance(entry, str):
            entry = {"name": entry}
        if not isinstance(entry, dict):
            entry = {}
        known = KNOWN.get(symbol, ("", ""))
        return {
            "issuer": safe_text(entry.get("name") or entry.get("issuer")) or known[0],
            "exchange": safe_text(entry.get("exchange")) or safe_text(self.config.get("exchange")) or known[1],
            "country": safe_text(entry.get("country")) or safe_text(self.config.get("country")) or ("United States of America" if symbol in KNOWN else ""),
        }


def client_from_args(client=None, input_dir=None, holder=None, output=None, output_dir=None, market_dir=None, use_source=False):
    requested_input = Path(input_dir).expanduser().resolve() if input_dir else None
    if use_source and requested_input and requested_input != SOURCE.resolve():
        raise InputError("--source cannot be combined with a different --input-dir; omit --input-dir to use the copied inputs/ folder.")
    client_slug = slug(client) if client else ""
    if use_source or (not client and not input_dir and holder):
        input_path = SOURCE
        name = client_slug
    elif client and requested_input:
        input_path = requested_input
        name = client_slug
    elif client:
        candidate = CLIENTS / client_slug
        input_path = candidate if candidate.is_dir() else SOURCE
        name = client_slug
    elif requested_input:
        input_path = requested_input
        name = slug(input_path.name)
    else:
        raise InputError("Use --holder NAME with the copied inputs/ folders, --source, --client NAME, or --input-dir FOLDER; omit these for the original report.")
    source_layout = input_path.resolve() == SOURCE.resolve()
    if not input_path.is_dir():
        raise InputError(f"Client input folder does not exist: {input_path}. Use the copied inputs/ layout or provide --input-dir.")
    config_path = input_path / "client.json"
    config = {}
    if config_path.is_file():
        try:
            config = json.loads(config_path.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            raise InputError(f"Cannot read {label(config_path)}: {exc}") from exc
        if not isinstance(config, dict):
            raise InputError(f"{label(config_path)} must contain a JSON object.")
    if "issuers" in config and not isinstance(config["issuers"], dict):
        raise InputError(f"{label(config_path)}: issuers must be a JSON object keyed by ticker.")
    if isinstance(config.get("issuers"), dict):
        config["issuers"] = {ticker(key) or str(key).strip().upper(): value for key, value in config["issuers"].items()}
    holder = safe_text(holder) or safe_text(config.get("holder"))
    if not holder:
        raise InputError(f"Holder name is required. Pass --holder 'FULL NAME' or set holder in {label(config_path)}.")
    if source_layout and not client_slug:
        name = slug(holder)
    filename = "FADS_2026_Single_Sheet_Report.xlsx" if source_layout and holder == "DEEPAK KUMAR SINGH" else f"FADS_2026_Single_Sheet_Report_{name}.xlsx"
    if output:
        output_path = Path(output).expanduser().resolve()
    elif output_dir:
        output_path = Path(output_dir).expanduser().resolve() / filename
    elif config.get("output"):
        output_value = Path(str(config["output"])).expanduser()
        output_base = BASE if source_layout else input_path
        output_path = (output_base / output_value).resolve() if not output_value.is_absolute() else output_value.resolve()
    else:
        output_path = BASE / "output" / filename
    if output_path.suffix.lower() != ".xlsx":
        raise InputError(f"Output must end in .xlsx: {output_path}")
    obj = Client(name=name, input_dir=input_path, holder=holder, output=output_path,
                 market_override=Path(market_dir).expanduser().resolve() if market_dir else None,
                 config_path=config_path if config_path.is_file() else None, config=config)
    if config_path.is_file():
        obj.add_source(config_path, "Client configuration", "Holder and optional ticker metadata; not a financial source")
    return obj


def initialize_client(name, holder=None):
    name = slug(name)
    path = CLIENTS / name
    path.mkdir(parents=True, exist_ok=True)
    for folder in ("broker", "previous", "statements", "market", "output"):
        (path / folder).mkdir(exist_ok=True)
    config = path / "client.json"
    if not config.exists():
        config.write_text(json.dumps({"holder": holder or "", "issuers": {}}, indent=2) + "\n", encoding="utf-8")
    elif holder:
        try:
            data = json.loads(config.read_text(encoding="utf-8-sig"))
        except (OSError, ValueError) as exc:
            raise InputError(f"Cannot read {label(config)}: {exc}") from exc
        if not isinstance(data, dict):
            raise InputError(f"{label(config)} must contain a JSON object.")
        data["holder"] = holder
        config.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")
    return path


def files_in(path, recursive=True):
    if not path.is_dir():
        return []
    iterator = path.rglob("*") if recursive else path.iterdir()
    return sorted((item for item in iterator if item.is_file() and item.suffix.lower() in SUPPORTED and not item.name.startswith("~$")), key=lambda p: p.as_posix().lower())


def discover(client):
    root = client.input_dir
    broker_folder = root / "broker"
    previous_folder = root / "previous"
    statements_folder = root / "statements"
    def explicit(values, role, allowed):
        result = []
        for value in values or []:
            path = Path(value).expanduser().resolve()
            if not path.is_file():
                raise InputError(f"Selected {role} file does not exist: {path}")
            if path.suffix.lower() not in allowed:
                raise InputError(f"Unsupported {role} file: {path.name}. Expected {', '.join(sorted(allowed))}.")
            if path not in result:
                result.append(path)
                client.add_source(path, role, "Explicitly selected in the GUI")
        return result
    if client.selected_broker is not None:
        client.broker = explicit(client.selected_broker, "Broker data", {".xlsx", ".xlsm", ".csv"})
    if client.selected_statements is not None:
        client.statements = explicit(client.selected_statements, "Broker statement (optional)", {".pdf", ".xlsx", ".xlsm", ".csv"})
    if client.selected_previous is not None:
        client.previous = explicit(client.selected_previous, "Prior workbook (optional)", {".xlsx", ".xlsm", ".csv"})
    candidates = list(files_in(broker_folder)) if broker_folder.is_dir() else []
    # Root files are convenient for uploaded archives; do not scan output or market folders.
    candidates.extend(files_in(root, recursive=False))
    candidates = list(dict.fromkeys(p.resolve() for p in candidates))
    market_names = {name.lower() for name in MARKET_FILES.values()}
    for path in candidates:
        if path == client.output.resolve() or path.name.lower() in market_names:
            continue
        if path.suffix.lower() == ".pdf":
            if client.selected_statements is None and path not in client.statements:
                client.statements.append(path)
                client.add_source(path, "Broker statement (optional)", "PDF position controls, if recognizable")
        elif path.suffix.lower() in {".xlsx", ".xlsm", ".csv"}:
            prior_name = bool(re.search(r"prior|previous|fa[ _-]*valuation|calculation", path.stem, re.I))
            if (prior_name or path.parent == previous_folder) and has_prior_layout(path):
                if client.selected_previous is None and path not in client.previous:
                    client.previous.append(path)
                    client.add_source(path, "Prior workbook (optional)", "Historical comparison only; not FADS valuation")
            elif client.selected_broker is None and path not in client.broker:
                client.broker.append(path)
                client.add_source(path, "Broker data", "E*TRADE Sellable / G&L or standard lots format")
    if client.selected_previous is None:
        for path in files_in(previous_folder):
            if path.resolve() not in {p.resolve() for p in client.previous} and path.suffix.lower() in {".xlsx", ".xlsm", ".csv"}:
                client.previous.append(path)
                client.add_source(path, "Prior workbook (optional)", "Historical comparison only; not FADS valuation")
    if client.selected_statements is None:
        for path in files_in(statements_folder):
            if path.resolve() not in {p.resolve() for p in client.statements}:
                client.statements.append(path)
                client.add_source(path, "Broker statement (optional)", "PDF position controls or ticker/date/quantity CSV")
    if client.market_override and not client.market_override.is_dir():
        raise InputError(f"Market override folder does not exist: {client.market_override}. Use an existing folder or omit --market-dir to use bundled inputs/market/.")
    for key, filename in MARKET_FILES.items():
        paths = []
        selected = (client.selected_market or {}).get(key)
        if selected:
            selected = Path(selected).expanduser().resolve()
            if not selected.is_file():
                raise InputError(f"Selected {key.upper()} market file does not exist: {selected}")
            if selected.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
                raise InputError(f"Unsupported {key.upper()} market file: {selected.name}. Expected .xlsx, .xlsm or .csv.")
            paths.append(selected)
        if client.market_override:
            paths.append(client.market_override / filename)
        paths.extend((root / "market" / filename, root / filename, BUNDLED_MARKET / filename))
        selected = next((path for path in paths if path.is_file()), None)
        if not selected:
            raise InputError(f"Missing required {key.upper()} file {filename}. Checked: " + "; ".join(str(path) for path in paths) + ". The default is bundled under inputs/market/.")
        client.market[key] = selected.resolve()
        client.add_source(selected, "Shared market data", f"{key.upper()} • bundled by default; per-client market/ can override individual files")
        if key == "stock":
            client.market_stock_paths = list(dict.fromkeys(path.resolve() for path in paths if path.is_file()))
            for path in client.market_stock_paths:
                client.add_source(path, "Shared stock history", "Ticker/date override order: --market-dir, client market/, bundled inputs/market/")
    if not client.broker:
        raise InputError(f"No broker data found in {broker_folder} or {root}. Put E*TRADE Sellable/G&L XLSX files (or lots.csv) in broker/; PDFs/statements alone are not sufficient.")
    if not client.previous:
        client.warn("No prior workbook provided (optional); historical prior-workbook comparison columns are blank.")
    if not client.statements:
        client.warn("No statements provided (optional); valuation position reconciliation is marked NOT PROVIDED.")
    return client


def parse_lots(client):
    lots = []
    recognized = set()
    for path in client.broker:
        for sheet, rows in workbook_rows(path):
            if normalize(sheet) in {"about", "unvested"}:
                continue
            index, mapping = find_header(rows, is_broker)
            if index is None:
                continue
            if is_prior(mapping):
                if client.selected_previous is None and path not in client.previous:
                    client.previous.append(path)
                    client.add_source(path, "Prior workbook (optional)", "Historical comparison only; not FADS valuation")
                continue
            recognized.add(path.resolve())
            for row_number, values in enumerate(rows[index + 1:], index + 2):
                record = safe_text(field(mapping, values, "recordtype", "type", "transactiontype"))
                if record.lower() in {"summary", "overall total", "total"}:
                    continue
                symbol = ticker(field(mapping, values, "symbol", "ticker", "stock", "stockticker"))
                if not symbol:
                    continue
                if record and record.lower() not in {"grant", "purchase", "sell", "sale", "holding", "hold", "held", "buy", "acquisition", "transfer", "rsu", "espp", "stock", "restricted stock", "restricted stock unit", "equity", "open", "vest", "vesting", "exercise", "stock purchase"}:
                    continue
                acq = to_date(field(mapping, values, "dateacquired", "acquisitiondate", "purchasedate", "purchase date"))
                quantity = num(field(mapping, values, "sellableqty", "quantity", "shares", "qty", "numberofsecurities"))
                if not acq or quantity is None or quantity <= 0:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: {symbol} requires a valid acquisition date and positive quantity.")
                sale = to_date(field(mapping, values, "datesold", "saledate", "sale date", "transferdate"))
                raw_sale = field(mapping, values, "datesold", "saledate", "sale date", "transferdate")
                if raw_sale is not None and not sale:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: invalid sale date {raw_sale!r}.")
                if sale and sale < acq:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: sale date precedes acquisition for {symbol}.")
                is_sale = bool(sale) or record.lower() in {"sell", "sale"} or normalize(sheet) in {"glexpanded", "sales", "transactions"}
                if record.lower() in {"sell", "sale"} and not sale:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: sold {symbol} lot is missing its sale date.")
                if is_sale and not sale and normalize(sheet) in {"glexpanded", "sales", "transactions"}:
                    # A G&L sheet can include summary/other rows; a ticker with no sale date is not a sale record.
                    continue
                if sale and normalize(sheet) == "sellable":
                    is_sale = True
                proceeds = num(field(mapping, values, "totalproceeds", "saleproceedsusd", "saleproceeds", "proceedsusd", "proceeds"))
                if proceeds is None and is_sale:
                    per_share = num(field(mapping, values, "proceedspershare", "salepriceusd", "saleprice", "salepricepershare"))
                    proceeds = per_share * quantity if per_share is not None else None
                basis = first_num(field(mapping, values, "costbasisusd", "costbasisusdshare", "costbasisusdper share", "costbasis", "costpershare", "estcostbasispershare", "adjustedcostbasisper share", "adjustedcostbasispershare", "costbasisper share"),
                                  field(mapping, values, "purchasedatefmv", "purchasedatefairmktvalue", "purchaseprice", "acquisitioncostpershare"))
                if basis is None:
                    total = num(field(mapping, values, "costbasistotalusd", "adjustedcostbasis", "acquisitioncost"))
                    basis = total / quantity if total is not None else None
                plan = safe_text(field(mapping, values, "plantype", "plan"))
                grant = safe_text(field(mapping, values, "grantnumber", "grant", "lotid", "order number", "ordernumber"))
                if normalize(sheet) == "glexpanded":
                    raw_grant = field(mapping, values, "grantnumber", "grant")
                    if raw_grant is None and "grantnumber" in mapping:
                        raw_grant = values[mapping["grantnumber"]] if mapping["grantnumber"] < len(values) else None
                    if str(raw_grant or "").strip() == "--":
                        grant = "--"
                if grant == "--" and normalize(sheet) != "glexpanded":
                    grant = ""
                ordinary = num(field(mapping, values, "ordinaryincomerecognizedpershare", "ordinaryincome", "ordinaryincomeusd"))
                acquisition_fmv = num(field(mapping, values, "purchasedatefmv", "purchasedatefairmktvalue", "acquisitionfmv", "acquisitionfmvusd"))
                if not acquisition_fmv and ordinary is not None:
                    acquisition_fmv = ordinary
                if normalize(sheet) == "glexpanded":
                    cash = first_num(field(mapping, values, "acquisitioncostpershare"), field(mapping, values, "purchaseprice", "cashprice", "exerciseprice"))
                else:
                    cash = num(field(mapping, values, "purchaseprice", "cashprice", "acquisitioncostpershare", "exerciseprice"))
                if cash is None and plan == "Rest. Stock":
                    cash = num(field(mapping, values, "exerciseprice"))
                issuer = safe_text(field(mapping, values, "issuer", "issuername", "companyname", "securityname", "securitydescription", "description"))
                exchange = safe_text(field(mapping, values, "exchange", "market", "securitiesmarket"))
                country = safe_text(field(mapping, values, "country", "marketcountry"))
                scope = "Acquired after valuation" if acq > VALUATION else ("Sold before valuation" if sale and sale < VALUATION else "Held at valuation")
                if scope != "Acquired after valuation" and basis is None:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: {symbol} is missing USD/share cost basis (or a total basis). Supply cost_basis_usd or a broker basis column.")
                if scope == "Sold before valuation" and proceeds is None:
                    raise InputError(f"{label(path)} / {sheet} row {row_number}: sold {symbol} lot is missing sale proceeds USD (sale_proceeds_usd or Total Proceeds).")
                lots.append({"ticker": symbol, "plan": plan, "grant": grant, "file": path.name, "path": path, "sheet": sheet, "row": row_number,
                             "acq": acq, "qty": quantity, "sale": sale, "proceeds": proceeds, "basis": basis,
                             "cash": cash,
                             "acq_fmv": acquisition_fmv,
                             "ordinary": ordinary,
                             "kind": "sale" if is_sale else "holding", "scope": scope, "issuer": issuer, "exchange": exchange, "country": country,
                             "source_cost": ("G&L Sell – Adjusted Cost Basis Per Share" if normalize(sheet) == "glexpanded" else ("ByStatus Sellable – Est. Cost Basis (per share):" if normalize(sheet) == "sellable" else ("Broker-reported basis" if path.suffix.lower() != ".csv" else "Standard lots input cost basis"))),
                             "prior": {}})
    for path in client.broker:
        if path.resolve() not in recognized and path not in client.previous:
            client.warn(f"Unrecognized broker file: {label(path)}. Expected E*TRADE Sellable/G&L columns or the standard lots.csv headers; it was not used.")
    if not lots:
        unrecognized = [warning for warning in client.warnings if warning.startswith("Unrecognized broker file:")]
        detail = " " + "; ".join(unrecognized) if unrecognized else ""
        raise InputError("No usable broker lots found. Supply E*TRADE Sellable/G&L spreadsheets or a CSV with ticker, acquisition_date, quantity and cost_basis_usd; see README.md." + detail)
    # Exact matching grant/date/quantity is a duplicate only if a sale and holding overlap; distinct grants are never merged.
    by_key = defaultdict(list)
    for lot in lots:
        if lot["grant"] and lot["grant"] != "--":
            by_key[(lot["ticker"], lot["acq"], lot["qty"], lot["grant"])].append(lot)
    removed = set()
    for key, matching in by_key.items():
        sales = [lot for lot in matching if lot["sale"]]
        holdings = [lot for lot in matching if not lot["sale"]]
        if sales and holdings:
            for holding in holdings:
                removed.add(id(holding))
            if len(sales) > 1:
                client.warn(f"{key[0]} {key[1]}: multiple sale records share grant {key[3]} and quantity; review overlapping evidence.")
            else:
                client.warn(f"{key[0]} {key[1]}: overlapping holding and sale with identical grant/quantity were counted once (sale record retained).")
    lots = [lot for lot in lots if id(lot) not in removed]
    original_groups = {("AMD", "Held at valuation"): 0, ("AMD", "Sold before valuation"): 1, ("QCOM", "Held at valuation"): 2, ("AMD", "Acquired after valuation"): 3}
    if {lot["ticker"] for lot in lots} <= {"AMD", "QCOM"}:
        lots.sort(key=lambda lot: (original_groups.get((lot["ticker"], lot["scope"]), 99), lot["ticker"], lot["acq"], lot["grant"], lot["row"]))
    else:
        lots.sort(key=lambda lot: (lot["ticker"], 0 if lot["scope"] == "Held at valuation" else (1 if lot["scope"] == "Sold before valuation" else 2), lot["sale"] or lot["acq"], lot["acq"], lot["grant"], lot["file"], lot["row"]))
    for index, lot in enumerate(lots, 1):
        lot["id"] = f"{lot['ticker']}-{index:02d}"
    return lots


def parse_prior(client):
    result = {}
    for path in client.previous:
        found = False
        for sheet, rows in workbook_rows(path):
            index, mapping = find_header(rows, is_prior)
            if index is None:
                continue
            found = True
            for row_number, values in enumerate(rows[index + 1:], index + 2):
                symbol = ticker(field(mapping, values, "stockname", "symbol", "ticker", "stock"))
                acq = to_date(field(mapping, values, "purchasedate", "acquisitiondate", "dateacquired"))
                quantity = num(field(mapping, values, "shares", "quantity", "qty"))
                if not symbol or not acq or not quantity:
                    continue
                sale = to_date(field(mapping, values, "saledate", "datesold"))
                # The original workbook repeats 'Shares' and 'Total'; select the first acquisition-side columns.
                result[(symbol, acq, quantity, sale)] = {
                    "price": num(field(mapping, values, "sharepriceusd", "shareprice$", "shareprice", "priceusd", "price")),
                    "fx": num(field(mapping, values, "inrrate", "acquisitionfx", "fx", "exchangerate")),
                    "cost": num(field(mapping, values, "total", "costinr", "acquisitioncostinr")),
                    "file": path.name, "sheet": sheet, "row": row_number,
                }
        if not found:
            client.warn(f"Prior workbook {label(path)} has no recognized FA VALUATION/standard prior columns; it was not used.")
    return result


def parse_statements(client, tickers):
    output = []
    for path in client.statements:
        if path.suffix.lower() == ".pdf":
            try:
                reader = PdfReader(path)
            except Exception as exc:
                client.warn(f"Could not read statement {label(path)}: {exc}")
                continue
            current = None
            for page_number, page in enumerate(reader.pages, 1):
                text = page.extract_text() or ""
                match = re.search(r"Ending Total Value\s*\(as of\s+([\d/.-]+)\)|Statement\s+(?:Period\s+)?(?:Ending|End|As of)\s*[: ]+([\d/.-]+)", text, re.I)
                if match:
                    current = to_date(match.group(1) or match.group(2))
                if not current:
                    continue
                for line in text.splitlines():
                    match = re.match(r"^\s*(.+?)\s+\(([A-Z][A-Z0-9.^/_-]{0,19})\)\s+([\d,]+(?:\.\d+)?)\s+\$([\d,]+(?:\.\d+)?)", line, re.I)
                    if not match:
                        continue
                    issuer, symbol, qty, price = match.groups()
                    symbol = ticker(symbol)
                    if symbol not in tickers:
                        continue
                    output.append({"file": path.name, "path": path, "date": current, "ticker": symbol, "qty": num(qty), "price": num(price), "page": page_number, "issuer": issuer.strip()})
        elif path.suffix.lower() in {".xlsx", ".xlsm", ".csv"}:
            for sheet, rows in workbook_rows(path):
                index, mapping = find_header(rows, lambda m: field_any(m, "ticker", "symbol", "stock") and field_any(m, "date", "statementdate", "periodend") and field_any(m, "shares", "quantity", "qty"))
                if index is None:
                    continue
                for row_number, values in enumerate(rows[index + 1:], index + 2):
                    symbol = ticker(field(mapping, values, "ticker", "symbol", "stock"))
                    d = to_date(field(mapping, values, "date", "statementdate", "periodend"))
                    qty = num(field(mapping, values, "shares", "quantity", "qty"))
                    if symbol in tickers and d and qty is not None:
                        output.append({"file": path.name, "path": path, "date": d, "ticker": symbol, "qty": qty,
                                       "price": num(field(mapping, values, "priceusd", "shareprice", "price")), "page": row_number, "issuer": safe_text(field(mapping, values, "issuer", "companyname"))})
    if client.statements and not output:
        client.warn("Statements were supplied, but no matching ticker positions could be extracted; reconciliation is NOT PROVIDED. Supported: E*TRADE position PDFs or ticker/date/quantity CSV/XLSX.")
    return sorted(output, key=lambda row: (row["ticker"], row["date"], row["file"], row["page"]))


def market_stock(client, tickers, required_tickers=None):
    required_tickers = set(tickers if required_tickers is None else required_tickers)
    paths = client.market_stock_paths or [client.market["stock"]]
    unique = {}
    available = set()
    conflicts = {}
    overrides = {ticker(symbol): str(sheet) for symbol, sheet in (client.stock_sheets or {}).items() if ticker(symbol) and safe_text(sheet)}
    for path in paths:
        local = set()
        worksheets = list(workbook_rows(path))
        available_sheets = {normalize(sheet): sheet for sheet, _ in worksheets if normalize(sheet) != "about"}
        if path == client.market["stock"] and overrides:
            sheet_rows = {normalize(sheet): rows for sheet, rows in worksheets}
            for symbol, sheet in overrides.items():
                if symbol not in tickers:
                    continue
                if normalize(sheet) not in available_sheets:
                    raise InputError(f"Stock worksheet {sheet!r} mapped to {symbol} does not exist in {label(path)}. Available: {', '.join(available_sheets.values()) or 'none'}.")
                index, _ = find_header(sheet_rows[normalize(sheet)], lambda m: field_any(m, "date", "tradingdate", "pricedate") and field_any(m, "high", "highusd") and field_any(m, "low", "lowusd"))
                if index is None:
                    raise InputError(f"Stock worksheet {sheet!r} mapped to {symbol} in {label(path)} needs Date, High and Low columns (headers within the first 20 rows).")
        for sheet, rows in worksheets:
            sheet_key = normalize(sheet)
            if sheet_key == "about":
                continue
            index, mapping = find_header(rows, lambda m: field_any(m, "date", "tradingdate", "pricedate") and field_any(m, "high", "highusd") and field_any(m, "low", "lowusd"))
            if index is None:
                continue
            symbol = ticker(sheet)
            flat = field_any(mapping, "ticker", "symbol", "stock")
            assigned = [symbol for symbol, selected in overrides.items() if normalize(selected) == sheet_key and symbol in tickers]
            if not flat and not assigned and symbol not in tickers:
                available.add(symbol)
                continue
            if not flat and not assigned and symbol in overrides and normalize(overrides[symbol]) in available_sheets:
                continue
            if not flat and assigned:
                symbol = assigned[0]
                if len(assigned) > 1:
                    client.warn(f"Stock worksheet {sheet} is mapped to multiple tickers ({', '.join(assigned)}); only {symbol} is used for that worksheet.")
            for row_number, values in enumerate(rows[index + 1:], index + 2):
                row_symbol = ticker(field(mapping, values, "ticker", "symbol", "stock")) if flat else symbol
                if row_symbol:
                    available.add(row_symbol)
                if row_symbol not in tickers:
                    continue
                if flat and row_symbol in overrides and normalize(overrides[row_symbol]) in available_sheets and normalize(overrides[row_symbol]) != sheet_key:
                    continue
                d = to_date(field(mapping, values, "date", "tradingdate", "pricedate"))
                if not d:
                    continue
                item = {"date": d, "ticker": row_symbol, "close": num(field(mapping, values, "closelast", "close", "closingprice", "closeusd")),
                        "high": num(field(mapping, values, "high", "highusd")), "low": num(field(mapping, values, "low", "lowusd")),
                        "open": num(field(mapping, values, "open", "openusd")), "volume": num(field(mapping, values, "volume")), "row": row_number, "sheet": sheet,
                        "source": path.name if path == BUNDLED_MARKET / MARKET_FILES["stock"] else label(path)}
                if item["high"] is None or item["low"] is None:
                    continue
                key = (row_symbol, d)
                if key in local:
                    raise InputError(f"Duplicate stock ticker/date {key[0]} {key[1]} in {label(path)}; keep one quote per ticker/date.")
                local.add(key)
                if key not in unique:
                    unique[key] = item
                elif any(unique[key].get(column) != item.get(column) for column in ("high", "low", "close")):
                    conflict = (row_symbol, unique[key]["source"], item["source"])
                    conflicts[conflict] = conflicts.get(conflict, 0) + 1
    for (symbol, selected, fallback), count in conflicts.items():
        client.warn(f"Stock override for {symbol}: {selected} takes precedence over {fallback} on {count} differing ticker/date row(s).")
    for symbol in tickers:
        if symbol in required_tickers and not any(row["ticker"] == symbol for row in unique.values()):
            raise InputError(f"No stock history for {symbol} in {', '.join(label(path) for path in paths)}. Add a {symbol} worksheet to {client.input_dir / 'market' / MARKET_FILES['stock']} (or use --market-dir); bundled tickers: {', '.join(KNOWN)}. Available in selected files: {', '.join(sorted(available)) or 'none'}.")
    return sorted(unique.values(), key=lambda row: (row["date"], row["ticker"], row["sheet"], row["row"]))


def market_fx(client, key):
    path = client.market[key]
    output = []
    for sheet, rows in workbook_rows(path):
        if key == "rbi":
            predicate = lambda m: field_any(m, "date") and field_any(m, "rbireferencerate", "rate", "rateper1fc", "usd", "inrusd")
        else:
            predicate = lambda m: field_any(m, "date") and field_any(m, "ttbuy", "ttbuyrate", "rate", "usd", "inrusd")
        index, mapping = find_header(rows, predicate)
        if index is None:
            continue
        if normalize(sheet) not in {"usd", "rates", "data", "sheet1", normalize(path.stem)} and not field_any(mapping, "currency"):
            continue
        for row_number, values in enumerate(rows[index + 1:], index + 2):
            raw = field(mapping, values, "date")
            d = to_date(raw)
            if not d:
                continue
            if field_any(mapping, "currency") and safe_text(field(mapping, values, "currency")).upper() not in {"USD", "US DOLLAR", "USD/INR", "INR/USD"}:
                continue
            if key == "rbi":
                rate = num(field(mapping, values, "rbireferencerate", "rate", "rateper1fc", "usd", "inrusd"))
                if rate is not None and rate > 0:
                    output.append({"date": d, "rate": rate, "unit": num(field(mapping, values, "unitfc", "unit")), "per1": num(field(mapping, values, "rateper1fc")), "row": row_number})
            else:
                rate = num(field(mapping, values, "ttbuy", "ttbuyrate", "rate", "usd", "inrusd"))
                if rate is None or rate <= 0:
                    continue
                card = safe_text(field(mapping, values, "cardtime", "time")) or "00:00"
                timestamp = raw if isinstance(raw, datetime) else datetime.combine(d, time())
                if not isinstance(raw, datetime) and card != "00:00":
                    try:
                        timestamp = datetime.combine(d, datetime.strptime(card, "%H:%M").time())
                    except ValueError:
                        pass
                output.append({"date": d, "timestamp": timestamp, "card": card, "rate": rate, "row": row_number,
                               "sell": num(field(mapping, values, "ttsell")), "bill_buy": num(field(mapping, values, "billbuy")), "bill_sell": num(field(mapping, values, "billsell")),
                               "travel_buy": num(field(mapping, values, "forextravelcardbuy")), "travel_sell": num(field(mapping, values, "forextravelcardsell")),
                               "cn_buy": num(field(mapping, values, "cnbuy")), "cn_sell": num(field(mapping, values, "cnsell"))})
    if not output:
        raise InputError(f"No usable USD rows in {label(path)}. Expected DATE and {'RBI REFERENCE RATE' if key == 'rbi' else 'TT BUY'} columns.")
    if key == "rbi":
        output.sort(key=lambda row: (row["date"], row["row"]))
        if len({row["date"] for row in output}) != len(output):
            raise InputError(f"Duplicate RBI reference date in {label(path)}; keep one rate per date.")
        return output
    by_date = {}
    for row in output:
        if row["date"] not in by_date or (row["timestamp"], row["row"]) > (by_date[row["date"]]["timestamp"], by_date[row["date"]]["row"]):
            by_date[row["date"]] = row
    return [by_date[d] for d in sorted(by_date)]


def calculate(client, lots, stocks, rbi, sbi):
    fx = latest(rbi, VALUATION)
    if not fx:
        raise InputError(f"No RBI USD reference rate on or before {VALUATION} in {label(client.market['rbi'])}.")
    if fx["date"] != date(2026, 3, 30) or fx["rate"] != 94.6543:
        client.warn("Selected RBI rate/date differs from official Supplementary FAQ Q55 (30-Mar-2026, ₹94.6543); verify the supplied override before filing.")
    if (VALUATION - fx["date"]).days > 7:
        client.warn(f"RBI reference {fx['date']} is {(VALUATION - fx['date']).days} days before valuation; verify that the supplied RBI series is complete.")
    stock_by_ticker = defaultdict(list)
    for row in stocks:
        stock_by_ticker[row["ticker"]].append(row)
    for symbol in stock_by_ticker:
        stock_by_ticker[symbol].sort(key=lambda row: row["date"])
    for lot in lots:
        target = VALUATION if lot["scope"] == "Held at valuation" else (lot["sale"] if lot["scope"] == "Sold before valuation" else lot["acq"])
        lot["stock_target"] = target
        stock = latest(stock_by_ticker[lot["ticker"]], target)
        if not stock and lot["scope"] == "Held at valuation":
            earliest = min((row["date"] for row in stock_by_ticker[lot["ticker"]]), default=None)
            raise InputError(f"No {lot['ticker']} stock quote on or before {target} in {label(client.market['stock'])}. Earliest available: {earliest or 'none'}; add history covering the valuation date.")
        if not stock:
            client.warn(f"No stock quote on or before {target} for {lot['ticker']} ({lot['scope']}) in {label(client.market['stock'])}; the stock reference is blank, not fabricated.")
        elif (target - stock["date"]).days > 7:
            client.warn(f"{lot['ticker']} stock quote {stock['date']} is {(target - stock['date']).days} days before {target}; verify market history completeness.")
        lot["stock"] = stock
        lot["stock_date"] = stock["date"] if stock else None
        lot["average"] = (stock["low"] + stock["high"]) / 2 if stock else None
        lot["held"] = lot["qty"] if lot["scope"] == "Held at valuation" else 0
        lot["sold_before"] = lot["qty"] if lot["scope"] == "Sold before valuation" else 0
        lot["sale_per_share"] = lot["proceeds"] / lot["qty"] if lot["proceeds"] is not None else None
        lot["basis_total"] = lot["basis"] * lot["qty"] if lot["basis"] is not None else None
        lot["acq_fx_target"] = month_end(lot["acq"])
        lot["sale_fx_target"] = month_end(lot["sale"])
        lot["acq_fx"] = latest(sbi, lot["acq_fx_target"])
        lot["sale_fx"] = latest(sbi, lot["sale_fx_target"])
        if not lot["acq_fx"]:
            client.warn(f"No SBI TT BUY on or before {lot['acq_fx_target']} for {lot['ticker']}; historical acquisition FX is blank (not used for FADS).")
        if lot["sale"] and not lot["sale_fx"]:
            client.warn(f"No SBI TT BUY on or before {lot['sale_fx_target']} for {lot['ticker']}; historical sale FX is blank (not used for FADS).")
        if lot["scope"] == "Acquired after valuation":
            lot["cost_inr"] = lot["vii_usd"] = lot["vii_inr"] = lot["fmv"] = lot["asset"] = None
        else:
            lot["cost_inr"] = lot["basis_total"] * fx["rate"] if lot["basis_total"] is not None else None
            lot["vii_usd"] = (lot["average"] * lot["qty"] if lot["scope"] == "Held at valuation" and lot["average"] is not None else (lot["proceeds"] if lot["scope"] == "Sold before valuation" else None))
            lot["vii_inr"] = lot["vii_usd"] * fx["rate"] if lot["vii_usd"] is not None else None
            lot["fmv"] = max(lot["cost_inr"], lot["vii_inr"]) if lot["cost_inr"] is not None and lot["vii_inr"] is not None else None
            lot["asset"] = lot["fmv"]
        lot["historical_selected"] = lot["basis_total"] * lot["acq_fx"]["rate"] if lot["basis_total"] is not None and lot["acq_fx"] else None
        lot["historical_sale"] = lot["proceeds"] * lot["sale_fx"]["rate"] if lot["proceeds"] is not None and lot["sale_fx"] else None
    return fx


def groups_for(lots):
    output = {}
    sale_dates = defaultdict(set)
    for lot in lots:
        if lot["scope"] == "Sold before valuation":
            sale_dates[lot["ticker"]].add(lot["sale"])
    for lot in lots:
        if lot["scope"] == "Acquired after valuation":
            continue
        symbol, scope = lot["ticker"], lot["scope"]
        if scope == "Held at valuation":
            group = f"{symbol}-H"
        elif len(sale_dates[symbol]) > 1:
            group = f"{symbol}-S-{lot['sale'].strftime('%Y%m%d')}"
        else:
            group = f"{symbol}-S"
        output.setdefault(group, {"ticker": symbol, "scope": scope, "lots": []})["lots"].append(lot)
    return output
