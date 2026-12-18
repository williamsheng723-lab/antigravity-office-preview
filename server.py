# -*- coding: utf-8 -*-
"""Antigravity Universal Office & Document Preview + Editor Sidecar Server.

Supports: .xlsx, .xlsm, .csv, .tsv, .docx, .pptx, .md, .txt
"""

from __future__ import annotations

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import io
import re
import os
from pathlib import Path
import subprocess
import sys
import traceback
from typing import Any
from urllib.parse import parse_qs, urlparse

import chat_watch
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

from layout import page_preview
from review_store import drafts

UI_HTML_PATH = Path(__file__).resolve().with_name("ui.html")
SDK_PATH = Path.home() / ".gemini/antigravity/lib/node_modules/sidecar_sdk/preload.js"
BRAIN = Path.home() / ".gemini/antigravity/brain"


def conversation_files(conversation: str) -> list[dict[str, str]]:
    """Only list this conversation's visible outputs and uploads, never other chats."""
    if not re.fullmatch(r"[a-zA-Z0-9_-]{1,128}", conversation):
        return []
    root = BRAIN / conversation
    if root.resolve().parent != BRAIN.resolve() or root.is_symlink():
        return []
    items = []
    allowed = {".docx", ".pptx", ".xlsx", ".xlsm", ".csv", ".tsv", ".md", ".markdown", ".txt"}
    for directory, label in [(root, "产物"), (root / ".user_uploaded", "上传"), (root / "scratch", "生成")]:
        if not directory.is_dir() or directory.resolve() != directory.absolute():
            continue
        for path in directory.iterdir():
            ext = path.suffix.lower()
            if ext not in SUPPORTED_IMAGE_MIME and ext not in allowed:
                continue
            if path.name.startswith((".", "~$")) or path.is_symlink() or not path.is_file():
                continue
            items.append({"file": str(path), "name": path.name, "label": label,
                          "version": str(file_mtime_ns(path)), "ext": ext[1:],
                          "type": "image" if ext in SUPPORTED_IMAGE_MIME else "document"})
    return sorted(items, key=lambda f: int(f["version"]), reverse=True)[:120]


def ui_html() -> str:
    html = UI_HTML_PATH.read_text("utf-8")
    for file in ("review.css", "review.js"):
        html = html.replace(f"/* {file} */", UI_HTML_PATH.with_name(file).read_text("utf-8"))
    if "/* host-sdk */" in html and SDK_PATH.is_file():
        html = html.replace("/* host-sdk */", SDK_PATH.read_text("utf-8"))
    return html


class PreviewHandler(BaseHTTPRequestHandler):
    """HTTP request handler serving UI assets and document read/save APIs."""

    token: str = os.environ.get("ANTIGRAVITY_SIDECAR_UI_TOKEN", "")

    def log_message(self, format: str, *args: Any) -> None:
        line = re.sub(r"\?[^ ]+", "?…", format % args)
        sys.stderr.write("[office-preview] " + line + "\n")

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
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("X-Content-Type-Options", "nosniff")
        if content_type.startswith("image/"):
            self.send_header("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; sandbox")
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, status: int, data: dict[str, Any]) -> None:
        # JS numbers lose precision on nanosecond timestamps and cause false 409s.
        if "mtimeNs" in data:
            data = {**data, "mtimeNs": str(data["mtimeNs"])}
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
            self._send_html(200, ui_html())
            return

        if parsed.path == "/api/chat-status":
            self._send_json(200, chat_watch.read_status())
            return

        if parsed.path in {"/api/image", "/api/layout", "/api/reviews", "/api/conversation-files"}:
            try:
                def param(name, default=""):
                    return (qs.get(name) or [default])[0]

                if parsed.path == "/api/conversation-files":
                    self._send_json(200, {"files": conversation_files(param("conversation"))})
                    return
                if parsed.path == "/api/reviews":
                    self._send_json(200, drafts(param("scope")))
                    return
                fp = normalize_file_path(param("file"))
                if not fp.is_file():
                    raise ValueError("找不到文件")
                if parsed.path == "/api/image":
                    mime = SUPPORTED_IMAGE_MIME.get(fp.suffix.lower())
                    if not mime or fp.stat().st_size > 100 * 1024**2:
                        raise ValueError("请选择 100 MB 以内的图片")
                    if param("version") != str(file_mtime_ns(fp)):
                        raise ConflictError("图片已更新，请刷新")
                    if param("thumbnail") and mime != "image/svg+xml":
                        from PIL import Image
                        with Image.open(fp) as image:
                            image.thumbnail((320, 210))
                            buffer = io.BytesIO()
                            image.convert("RGBA").save(buffer, "PNG")
                            self._send_bytes(200, "image/png", buffer.getvalue())
                    else:
                        self._send_bytes(200, mime, fp.read_bytes())
                    return
                result = page_preview(fp, param("version"), int(param("page", "0")), int(param("width", "0")))
                if isinstance(result, bytes):
                    self._send_bytes(200, "image/png", result)
                else:
                    self._send_json(200, result)
            except ConflictError as e:
                self._send_json(409, {"error": str(e)})
            except (ValueError, OSError) as e:
                self._send_json(400, {"error": str(e)})
            except Exception:
                self._send_json(500, {"error": "无法预览此文件，请切换到内容视图"})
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
        if parsed.path == "/api/reviews" and length > 4 * 1024**2:
            self._send_json(413, {"error": "标注超过 4 MB，请分批处理"})
            return
        body_raw = self.rfile.read(length).decode("utf-8") if length > 0 else "{}"

        # The host preload probes this on boot. No agent or project access is needed.
        if parsed.path == "/_sidecar/get-conversation-metadata":
            self._send_json(200, {})
            return

        if parsed.path == "/api/reviews":
            try:
                data = json.loads(body_raw)
                self._send_json(200, drafts(data.get("scope"), data))
            except ConflictError as e:
                self._send_json(409, {"error": str(e)})
            except (ValueError, OSError, AttributeError) as e:
                self._send_json(400, {"error": str(e)})
            return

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
    stop = chat_watch.start_monitor() if os.environ.get("ANTIGRAVITY_SIDECAR_WEB_PORT") else None
    try:
        server.serve_forever()
    finally:
        if stop is not None:
            stop.set()
        server.server_close()


if __name__ == "__main__":
    main()
