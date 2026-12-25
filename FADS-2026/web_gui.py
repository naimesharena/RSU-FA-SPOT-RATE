#!/usr/bin/env python3
"""Optional browser interface; uses the same service as the Tkinter GUI."""
from __future__ import annotations

import hashlib
import json
import mimetypes
import shutil
import tempfile
import threading
import webbrowser
from email import policy
from email.parser import BytesParser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

import gui_service as service
from client_inputs import BASE, InputError, MARKET_FILES, SOURCE

STATIC = BASE / "web"
UPLOAD_ROOT = Path(tempfile.mkdtemp(prefix="fads-gui-uploads-"))
MAX_UPLOAD = 64 * 1024 * 1024


def _path(value, base=BASE):
    if not value:
        raise InputError("A path is required.")
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = base / path
    return path.resolve()


def _workspace_path(value):
    path = _path(value)
    if not (path.is_relative_to(BASE.resolve()) or path.is_relative_to(UPLOAD_ROOT.resolve())):
        raise InputError("The browser interface can only read project paths or uploaded files. Use the file picker to upload a local file, or use the desktop GUI for arbitrary folders.")
    return path


def _output_path(value):
    path = _path(value or service.suggested_output(service.ORIGINAL_HOLDER, True))
    if not path.is_relative_to(BASE.resolve()):
        raise InputError("For browser output, use a filename or a folder inside FADS-2026; then download the workbook. The desktop GUI can save anywhere.")
    if path.suffix.lower() != ".xlsx":
        raise InputError("Output must end in .xlsx.")
    return path


def _selected_files(payload):
    files = payload.get("files")
    if not isinstance(files, dict):
        return
    for category in service.CATEGORIES:
        if category not in files:
            continue
        if not isinstance(files[category], list):
            raise InputError(f"{category} files must be a list.")
        for item in files[category]:
            path = item.get("path") if isinstance(item, dict) else item
            if path:
                _workspace_path(path)


def _market(payload):
    market = payload.get("market")
    if not isinstance(market, dict):
        return
    for key, value in market.items():
        if key in MARKET_FILES and value:
            _workspace_path(value)


def _browser_payload(payload):
    if not isinstance(payload, dict):
        raise InputError("Expected a JSON object.")
    source = _workspace_path(payload.get("source_dir") or SOURCE)
    if not source.is_dir():
        raise InputError(f"Source folder does not exist: {source}")
    _selected_files(payload)
    _market(payload)
    payload = dict(payload)
    payload["source_dir"] = str(source)
    report_type = service._report_type(payload)
    payload.setdefault("report_type", report_type)
    payload.setdefault("mode", report_type)
    payload.setdefault("single", report_type == "single")
    payload.setdefault("original", report_type == "original")
    default = service.suggested_output(payload.get("holder") or service.ORIGINAL_HOLDER, report_type == "original", source_dir=source, single=report_type == "single")
    payload["output"] = str(_output_path(payload.get("output") or default))
    return payload


class Handler(BaseHTTPRequestHandler):
    server_version = "FADS-2026-GUI/1.0"

    def log_message(self, format, *args):
        print(f"{self.address_string()} - {format % args}", flush=True)

    def _json(self, value, status=HTTPStatus.OK):
        data = json.dumps(value, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _body(self):
        try:
            size = int(self.headers.get("Content-Length", "0"))
        except ValueError as exc:
            raise InputError("Invalid request length.") from exc
        if size > MAX_UPLOAD:
            raise InputError("Upload is too large (maximum 64 MB per request).")
        return self.rfile.read(size)

    def _json_body(self):
        try:
            return json.loads(self._body().decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise InputError("Invalid JSON request.") from exc

    def _static(self, name):
        path = STATIC / name
        if not path.is_file() or not path.resolve().is_relative_to(STATIC.resolve()):
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        data = path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mimetypes.guess_type(path.name)[0] or "application/octet-stream")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)

    def _download(self, value):
        path = _workspace_path(value)
        if path not in self.server.generated or not path.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "Generate a report before downloading it.")
            return
        with path.open("rb") as stream:
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Length", str(path.stat().st_size))
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(path.name)}")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            shutil.copyfileobj(stream, self.wfile)

    def do_GET(self):
        parsed = urlparse(self.path)
        try:
            if parsed.path in {"/", "/index.html"}:
                self._static("index.html")
            elif parsed.path in {"/styles.css", "/app.js"}:
                self._static(parsed.path.lstrip("/"))
            elif parsed.path == "/favicon.ico":
                self.send_response(HTTPStatus.NO_CONTENT)
                self.end_headers()
            elif parsed.path == "/api/state":
                self._json(service.initial_state(getattr(self.server, "initial_mode", "original")))
            elif parsed.path == "/api/scan":
                query = parse_qs(parsed.query)
                self._json(service.scan_source(_workspace_path(query.get("path", [str(SOURCE)])[0])))
            elif parsed.path == "/api/exists":
                query = parse_qs(parsed.query)
                path = _output_path(query.get("path", [""])[0])
                self._json({"exists": path.is_file(), "original": path == service.ORIGINAL_REPORT.resolve()})
            elif parsed.path == "/api/download":
                query = parse_qs(parsed.query)
                self._download(query.get("path", [""])[0])
            else:
                self.send_error(HTTPStatus.NOT_FOUND)
        except (ValueError, OSError) as exc:
            self._json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
        except Exception as exc:
            self._json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def _upload(self, category):
        if category not in {*service.CATEGORIES, *MARKET_FILES}:
            raise InputError("Unsupported upload category.")
        content_type = self.headers.get("Content-Type", "")
        if not content_type.startswith("multipart/form-data"):
            raise InputError("Expected a multipart file upload.")
        raw = self._body()
        message = BytesParser(policy=policy.default).parsebytes(f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode() + raw)
        if not message.is_multipart():
            raise InputError("No files were uploaded.")
        allowed = {".pdf", ".xlsx", ".xlsm", ".csv"} if category == "pdf" else {".xlsx", ".xlsm", ".csv"}
        if category in MARKET_FILES:
            allowed = {".xlsx", ".xlsm", ".csv"}
        files = []
        for part in message.iter_parts():
            name = part.get_filename()
            if not name:
                continue
            name = Path(name.replace("\\", "/")).name
            if not name or name.startswith(".") or Path(name).suffix.lower() not in allowed:
                raise InputError(f"Unsupported file: {name}. Expected {', '.join(sorted(allowed))}.")
            data = part.get_payload(decode=True) or b""
            if not data:
                raise InputError(f"Uploaded file is empty: {name}.")
            folder = UPLOAD_ROOT / hashlib.sha256(data).hexdigest()[:20]
            folder.mkdir(parents=True, exist_ok=True)
            path = folder / name
            if not path.exists():
                path.write_bytes(data)
            item = service.file_item(path)
            if item not in files:
                files.append(item)
        if not files:
            raise InputError("No files were uploaded.")
        if category in MARKET_FILES:
            if len(files) != 1:
                raise InputError("Select one market workbook at a time.")
            path = files[0]["path"]
            return {"category": category, "path": path, "stock_sheets": service.stock_sheets(path) if category == "stock" else []}
        return {"category": category, "files": files}

    def do_POST(self):
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/upload":
                query = parse_qs(parsed.query)
                self._json(self._upload(query.get("category", [""])[0]))
            elif parsed.path == "/api/refresh":
                payload = self._json_body()
                if not isinstance(payload, dict) or not isinstance(payload.get("files"), dict):
                    raise InputError("Files must be a JSON object.")
                _selected_files(payload)
                _market(payload)
                stock = (payload.get("market") or {}).get("stock")
                self._json(service.refresh_files(payload["files"], stock, payload.get("ticker_sheets")))
            elif parsed.path == "/api/generate":
                payload = _browser_payload(self._json_body())
                result = service.generate(payload)
                path = Path(result["output"])
                self.server.generated.add(path)
                result["download"] = f"/api/download?path={quote(path.relative_to(BASE).as_posix())}"
                self._json(result)
            else:
                self.send_error(HTTPStatus.NOT_FOUND)
        except (ValueError, OSError) as exc:
            self._json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)
        except Exception as exc:
            self._json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)


class Server(ThreadingHTTPServer):
    daemon_threads = True

    def __init__(self, address, initial_mode="original"):
        self.generated = set()
        self.initial_mode = initial_mode if initial_mode in {"original", "single", "client"} else "original"
        super().__init__(address, Handler)


def main(host="127.0.0.1", port=8000, open_browser=True, initial_mode="original"):
    server = Server((host, port), initial_mode=initial_mode)
    display_host = "127.0.0.1" if host == "0.0.0.0" else host
    print(f"FADS 2026 GUI: http://{display_host}:{server.server_port}", flush=True)
    if open_browser:
        threading.Timer(0.3, lambda: webbrowser.open(f"http://{display_host}:{server.server_port}")).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Run the FADS 2026 browser GUI")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    raise SystemExit(main(args.host, args.port, not args.no_browser))
