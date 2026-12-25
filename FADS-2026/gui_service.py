"""Shared GUI state and generation service for the FADS desktop/browser interfaces."""
from __future__ import annotations

import importlib.util
from pathlib import Path

import openpyxl

import build_report
from client_inputs import (BASE, BUNDLED_MARKET, MARKET_FILES, SOURCE, InputError, field, files_in,
                           find_header, has_prior_layout, is_broker, label, normalize, safe_text, slug, ticker, workbook_rows)
from client_report import run_client

ORIGINAL_HOLDER = build_report.HOLDER
ORIGINAL_REPORT = build_report.REPORT
SINGLE_SHEET_CODE = BASE.parent / "FADS-2026-Single-Sheet" / "code" / "build_report.py"
CATEGORIES = ("gl", "holdings", "pdf", "prior", "other")
_SINGLE_BUILDER = None


def _load_single_builder():
    """Load the standalone simplified builder (FADS-2026-Single-Sheet/code/build_report.py)."""
    global _SINGLE_BUILDER
    if _SINGLE_BUILDER is None:
        if not SINGLE_SHEET_CODE.is_file():
            raise InputError(f"Simplified single-sheet generator not found: {SINGLE_SHEET_CODE}")
        spec = importlib.util.spec_from_file_location("fads_single_sheet_builder", SINGLE_SHEET_CODE)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        _SINGLE_BUILDER = module
    return _SINGLE_BUILDER


def _report_type(payload):
    value = str(payload.get("report_type") or payload.get("mode") or ("single" if payload.get("single") else ("original" if payload.get("original") else "client"))).lower()
    if value not in {"original", "single", "client"}:
        raise InputError("Report mode must be Original, Single-sheet, or Another client.")
    return value


def _single_market_files(payload):
    market = payload.get("market")
    if not isinstance(market, dict):
        return {}
    files = {}
    for key in MARKET_FILES:
        value = market.get(key)
        if not value:
            continue
        path = Path(value).expanduser().resolve()
        if path.is_file():
            files[key] = str(path)
    return files


def file_item(path):
    path = Path(path).expanduser().resolve()
    return {"path": str(path), "name": path.name, "relative": label(path)}


def _workbook_sheets(path):
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _classify_broker(path):
    if path.suffix.lower() == ".pdf":
        return ["pdf"]
    if path.suffix.lower() == ".csv":
        return ["other"]
    try:
        sheets = _workbook_sheets(path)
    except Exception:
        return ["other"]
    categories = []
    normalized = {normalize(sheet) for sheet in sheets}
    if any("gl" in name or name in {"sales", "transactions"} for name in normalized):
        categories.append("gl")
    if any("sellable" in name or "holding" in name or "bystatus" in name for name in normalized):
        categories.append("holdings")
    if not categories:
        stem = normalize(path.stem)
        if "gl" in stem or "gainloss" in stem:
            categories.append("gl")
        if "holding" in stem or "bystatus" in stem:
            categories.append("holdings")
    return categories or ["other"]


def _broker_tickers(paths):
    result = set()
    for raw in paths:
        path = Path(raw)
        if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
            continue
        try:
            for sheet, rows in workbook_rows(path):
                if normalize(sheet) in {"about", "unvested"}:
                    continue
                index, mapping = find_header(rows, is_broker)
                if index is None:
                    continue
                for values in rows[index + 1:]:
                    symbol = ticker(field(mapping, values, "symbol", "ticker", "stock", "stockticker"))
                    if symbol:
                        result.add(symbol)
        except Exception:
            continue
    return sorted(result)


def stock_sheets(path):
    path = Path(path).expanduser().resolve() if path else None
    if not path or not path.is_file():
        return []
    if path.suffix.lower() == ".csv":
        return [{"name": path.stem, "flat": True}]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        output = []
        for ws in wb.worksheets:
            if normalize(ws.title) == "about":
                continue
            flat = False
            for row in ws.iter_rows(min_row=1, max_row=20, values_only=True):
                if any(normalize(value) in {"ticker", "symbol", "stock"} for value in row):
                    flat = True
                    break
            output.append({"name": ws.title, "flat": flat})
        return output
    finally:
        wb.close()


def scan_source(source_dir=SOURCE):
    root = Path(source_dir).expanduser().resolve()
    if not root.is_dir():
        raise InputError(f"Source folder does not exist: {root}")
    groups = {category: [] for category in CATEGORIES}
    seen = set()
    def add(category, path):
        key = (category, path.resolve())
        if key in seen:
            return
        seen.add(key)
        groups[category].append(file_item(path))
    broker = root / "broker"
    candidates = list(files_in(broker)) if broker.is_dir() else []
    candidates.extend(files_in(root, recursive=False))
    market_names = {name.lower() for name in MARKET_FILES.values()}
    for path in candidates:
        if path.name.lower() in market_names:
            continue
        if path.suffix.lower() == ".pdf":
            add("pdf", path)
            continue
        if path.suffix.lower() not in {".xlsx", ".xlsm", ".csv"}:
            continue
        if path.parent == root / "previous":
            add("prior", path)
            continue
        if any(word in normalize(path.stem) for word in ("prior", "previous", "calculation", "favaluation")):
            try:
                prior = has_prior_layout(path)
            except Exception:
                prior = True
            if prior:
                add("prior", path)
                continue
        for category in _classify_broker(path):
            add(category, path)
    for path in files_in(root / "previous"):
        if path.suffix.lower() in {".xlsx", ".xlsm", ".csv"}:
            add("prior", path)
    for path in files_in(root / "statements"):
        add("pdf", path)
    market = {}
    for key, filename in MARKET_FILES.items():
        local = root / "market" / filename
        fallback = BUNDLED_MARKET / filename
        path = local if local.is_file() else (root / filename if (root / filename).is_file() else fallback)
        market[key] = str(path.resolve()) if path.is_file() else ""
    details = refresh_files(groups, market.get("stock"))
    return {"source_dir": str(root), "files": groups, "market": market, **details}


def refresh_files(files, stock_path=None, previous_mapping=None):
    broker_paths = [item["path"] if isinstance(item, dict) else str(item) for category in ("gl", "holdings", "other") for item in files.get(category, [])]
    tickers = _broker_tickers(broker_paths)
    sheets = stock_sheets(stock_path) if stock_path else []
    names = {sheet["name"]: sheet for sheet in sheets}
    previous_mapping = previous_mapping if isinstance(previous_mapping, dict) else {}
    mapping = {}
    for symbol in tickers:
        selected = previous_mapping.get(symbol)
        if selected in names:
            mapping[symbol] = selected
        else:
            mapping[symbol] = next((sheet["name"] for sheet in sheets if ticker(sheet["name"]) == symbol), "")
    return {"tickers": tickers, "stock_sheets": sheets, "ticker_sheets": mapping}


def initial_state(report_type="original"):
    if report_type not in {"original", "single", "client"}:
        report_type = "original"
    state = scan_source(SOURCE)
    state["original_holder"] = ORIGINAL_HOLDER
    if report_type == "single":
        state.update({"original": False, "single": True, "report_type": "single", "mode": "single",
                      "holder": ORIGINAL_HOLDER, "output": str(suggested_output(ORIGINAL_HOLDER, single=True)),
                      "status": "Ready — simplified single-sheet mode (Form 1 summary, transaction-wise details and AO:AQ verify formulas)."})
    elif report_type == "client":
        state.update({"original": False, "single": False, "report_type": "client", "mode": "client",
                      "holder": "", "output": "", "status": "Ready — enter a holder and select another client's inputs."})
    else:
        state.update({"original": True, "single": False, "report_type": "original", "mode": "original",
                      "holder": ORIGINAL_HOLDER, "output": str(suggested_output(ORIGINAL_HOLDER, True)),
                      "status": "Ready — existing source files are loaded."})
    return state


def _paths(items):
    if not isinstance(items, list):
        return []
    return [str(Path(item.get("path") if isinstance(item, dict) else item).expanduser().resolve()) for item in items if item]


def suggested_output(holder, original=False, source_dir=None, single=False):
    if single:
        return BASE / "FADS_2026_Single_Sheet_Report.xlsx"
    if original:
        return BASE / "FADS_2026_Form_1_Stock_Report_original.xlsx"
    root = Path(source_dir).expanduser().resolve() if source_dir else SOURCE.resolve()
    parent = BASE if root == SOURCE.resolve() else root / "output"
    return parent / f"FADS_2026_Form_1_Stock_Report_{slug(holder)}.xlsx"


def generate(payload):
    report_type = _report_type(payload)
    original = report_type == "original"
    single = report_type == "single"
    source_dir = Path(payload.get("source_dir") or SOURCE).expanduser().resolve()
    holder = safe_text(payload.get("holder"))
    output_raw = payload.get("output")
    if single:
        holder = holder or ORIGINAL_HOLDER
        output = Path(output_raw).expanduser().resolve() if output_raw else suggested_output(holder, single=True)
        if output.suffix.lower() != ".xlsx":
            raise InputError("Output must end in .xlsx.")
        if output.is_relative_to(SOURCE.resolve()) or output == ORIGINAL_REPORT.resolve():
            raise InputError(f"Output must not overwrite the original report or a source folder/file: {output}. Choose a different output path; the original workbook is preserved.")
        output.parent.mkdir(parents=True, exist_ok=True)
        builder = _load_single_builder()
        try:
            result = builder.build_report(holder=holder, input_dir=source_dir, output=output, market_files=_single_market_files(payload))
        except builder.ReportError as exc:
            raise InputError(str(exc)) from exc
        note = "Single-sheet mode reads the expanded broker workbooks in the selected source folder; GUI file selections are ignored."
        result = {**result, "warnings": [note, *result.get("warnings", [])]}
    elif original:
        if source_dir != SOURCE.resolve():
            raise InputError("Original mode uses the supplied FADS-2026/source/ files. Switch to Another client to use a different folder.")
        output = Path(output_raw).expanduser().resolve() if output_raw else suggested_output(holder, True)
        if output.suffix.lower() != ".xlsx":
            raise InputError("Output must end in .xlsx.")
        if output.is_relative_to(SOURCE.resolve()) or output == ORIGINAL_REPORT.resolve():
            raise InputError(f"Output must not overwrite the original report or a source folder/file: {output}. Choose a different output path; the original workbook is preserved.")
        output.parent.mkdir(parents=True, exist_ok=True)
        result = build_report.build_report(output)
        holder = ORIGINAL_HOLDER
    else:
        if not holder:
            raise InputError("Enter the full holder name for another client.")
        slug(holder)
        output = Path(output_raw).expanduser().resolve() if output_raw else suggested_output(holder, source_dir=source_dir)
        if output.suffix.lower() != ".xlsx":
            raise InputError("Output must end in .xlsx.")
        selections = {}
        files = payload.get("files")
        if isinstance(files, dict):
            broker = _paths(files.get("gl", [])) + _paths(files.get("holdings", [])) + _paths(files.get("other", []))
            selections.update(selected_broker=list(dict.fromkeys(broker)), selected_statements=_paths(files.get("pdf", [])), selected_previous=_paths(files.get("prior", [])))
        market = payload.get("market")
        if isinstance(market, dict):
            selections["selected_market"] = {key: str(Path(value).expanduser().resolve()) for key, value in market.items() if value and key in MARKET_FILES}
        mapping = payload.get("ticker_sheets")
        if isinstance(mapping, dict):
            selections["stock_sheets"] = {str(key).strip().upper(): str(value).strip() for key, value in mapping.items() if key and value}
        result = run_client(holder=holder, input_dir=source_dir, output=output, use_source=source_dir == SOURCE.resolve(), **selections)
    groups = []
    raw_groups = result["groups"]
    group_items = raw_groups.items() if isinstance(raw_groups, dict) else [(group.get("id"), group) for group in raw_groups]
    for name, group in group_items:
        groups.append({"id": name, "ticker": group.get("ticker") or str(name).rsplit("-", 1)[0], "qty": group.get("qty"),
                       "cost": group.get("cost"), "vii": group.get("vii"), "fmv": group.get("fmv"), "asset": group.get("asset")})
    return {"holder": holder, "original": original, "single": single, "report_type": report_type, "mode": report_type,
            "output": str(output), "filename": output.name,
            "lots": len(result["lots"]), "in_scope": sum(lot["scope"] != "Acquired after valuation" for lot in result["lots"]),
            "stock_rows": result.get("stock_rows", len(result.get("stocks", []))),
            "rbi_rows": result.get("rbi_rows", len(result.get("rbi", []))),
            "sbi_rows": result.get("sbi_rows", len(result.get("sbi", []))),
            "fx_date": result["fx"]["date"].isoformat(), "fx_rate": result["fx"]["rate"], "groups": groups,
            "warnings": result.get("warnings", []), "working_total": sum(group.get("asset") or 0 for group in groups)}
