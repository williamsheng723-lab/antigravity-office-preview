# -*- coding: utf-8 -*-
"""Antigravity Universal Office & Document Preview + Editor Sidecar Server.

Supports: .xlsx, .xlsm, .csv, .tsv, .docx, .pptx, .md, .txt
"""

from __future__ import annotations

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import subprocess
import sys
import traceback
from typing import Any
from urllib.parse import parse_qs, urlparse

from office_core import (
    AuthError,
    ConflictError,
    SUPPORTED_IMAGE_MIME,
    file_mtime_ns,
    is_token_authorized,
    normalize_file_path,
    parse_document,
    resolve_local_image,
    save_document,
)

UI_HTML_PATH = Path(__file__).resolve().with_name("ui.html")


class PreviewHandler(BaseHTTPRequestHandler):
    """HTTP request handler serving UI assets and document read/save APIs."""

    token: str = os.environ.get("ANTIGRAVITY_SIDECAR_UI_TOKEN", "")

    def log_message(self, format: str, *args: Any) -> None:
        sys.stderr.write("[office-preview] " + (format % args) + "\n")

    def _check_auth(self, qs: dict[str, list[str]]) -> None:
        query_token = (qs.get("token") or [""])[0]
        header_token = self.headers.get("X-Sidecar-Token", "")
        if not is_token_authorized(self.token, query_token, header_token):
            raise AuthError("Unauthorized sidecar token")

    def _send_bytes(self, status: int, content_type: str, body: bytes) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, status: int, data: dict[str, Any]) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self._send_bytes(status, "application/json; charset=utf-8", body)

    def _send_html(self, status: int, content: str) -> None:
        self._send_bytes(status, "text/html; charset=utf-8", content.encode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        qs = parse_qs(parsed.query)
        try:
            self._check_auth(qs)
        except AuthError as e:
            self._send_json(401, {"error": str(e)})
            return

        if parsed.path in ("/", "/index.html"):
            if not UI_HTML_PATH.is_file():
                self._send_json(500, {"error": "ui.html missing"})
                return
            self._send_html(200, UI_HTML_PATH.read_text(encoding="utf-8"))
            return

        if parsed.path == "/api/stat":
            raw_file = (qs.get("file") or [""])[0]
            if not raw_file:
                self._send_json(400, {"error": "Missing file parameter"})
                return
            fp = normalize_file_path(raw_file)
            if not fp.exists():
                self._send_json(404, {"error": f"文件不存在: {fp}"})
                return
            self._send_json(200, {"mtimeNs": file_mtime_ns(fp)})
            return

        if parsed.path == "/api/local-asset":
            raw_doc = (qs.get("file") or [""])[0]
            raw_src = (qs.get("src") or [""])[0]
            if not raw_doc or not raw_src:
                self._send_json(400, {"error": "Missing file or src parameter"})
                return
            doc_path = normalize_file_path(raw_doc)
            img_path = resolve_local_image(doc_path, raw_src)
            if img_path is None:
                self._send_json(404, {"error": "Asset not found or unsupported"})
                return
            mime = SUPPORTED_IMAGE_MIME.get(img_path.suffix.lower(), "application/octet-stream")
            self._send_bytes(200, mime, img_path.read_bytes())
            return

        if parsed.path == "/api/data":
            raw_file = (qs.get("file") or [""])[0]
            if not raw_file:
                self._send_json(400, {"error": "Missing file parameter"})
                return
            try:
                max_rows_raw = (qs.get("maxRows") or ["2000"])[0]
                max_rows = max(100, min(50000, int(max_rows_raw))) if max_rows_raw.isdigit() else 2000
                fp = normalize_file_path(raw_file)
                if not fp.exists():
                    self._send_json(404, {"error": f"文件不存在: {fp}"})
                    return
                result = parse_document(fp, max_rows=max_rows)
                self._send_json(200, result)
            except ValueError as e:
                self._send_json(400, {"error": str(e)})
            except Exception as e:
                traceback.print_exc()
                self._send_json(500, {"error": str(e)})
            return

        self._send_json(404, {"error": "Not found"})

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        qs = parse_qs(parsed.query)
        try:
            self._check_auth(qs)
        except AuthError as e:
            self._send_json(401, {"error": str(e)})
            return

        length = int(self.headers.get("Content-Length", "0"))
        body_raw = self.rfile.read(length).decode("utf-8") if length > 0 else "{}"

        if parsed.path == "/api/save":
            try:
                data = json.loads(body_raw)
                fp = normalize_file_path(data.get("file", ""))
                if not fp.exists():
                    self._send_json(404, {"error": f"文件不存在: {fp}"})
                    return
                res = save_document(fp, data)
                self._send_json(200, {"ok": True, **res})
            except ConflictError as e:
                self._send_json(409, {"error": str(e), "conflict": True})
            except PermissionError:
                self._send_json(
                    423,
                    {"error": "该文件正被本地 Office/WPS 占用锁定，请先关闭外部软件中的窗口后再按 Ctrl+S 保存"},
                )
            except ValueError as e:
                self._send_json(400, {"error": str(e)})
            except Exception as e:
                traceback.print_exc()
                self._send_json(500, {"error": str(e)})
            return

        if parsed.path == "/api/action":
            try:
                data = json.loads(body_raw)
                action = data.get("action")
                fp = normalize_file_path(data.get("file", ""))
                if not fp.exists():
                    self._send_json(404, {"error": "File not found"})
                    return
                if action == "open":
                    os.startfile(str(fp))
                elif action == "reveal":
                    subprocess.Popen(["explorer", f"/select,{fp}"])
                self._send_json(200, {"ok": True})
            except Exception as e:
                self._send_json(500, {"error": str(e)})
            return

        self._send_json(404, {"error": "Not found"})


def main() -> None:
    """Start the local HTTP server bound to loopback."""
    port = int(os.environ.get("ANTIGRAVITY_SIDECAR_WEB_PORT", "8765"))
    server = ThreadingHTTPServer(("127.0.0.1", port), PreviewHandler)
    print(f"[office-preview] Listening on http://127.0.0.1:{port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
