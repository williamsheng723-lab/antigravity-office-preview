# -*- coding: utf-8 -*-
"""Antigravity Universal Office & Document Preview + Editor Sidecar Server
Supports: .xlsx, .xlsm, .csv, .tsv, .docx, .pptx, .md, .txt
"""

from __future__ import annotations

import csv
import html
import json
import os
import subprocess
import sys
import traceback
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import openpyxl


def col_letter(n: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    res = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res.append(chr(65 + rem))
    return "".join(reversed(res))


def format_cell_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S") if (val.hour or val.minute or val.second) else val.strftime("%Y-%m-%d")
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.4f}".rstrip("0").rstrip(".")
    return str(val)


# ---------------------------------------------------------------------------
# 1. Excel / CSV / TSV
# ---------------------------------------------------------------------------
def parse_xlsx(file_path: Path, max_rows: int = 2000) -> dict[str, Any]:
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    sheets_data: list[dict[str, Any]] = []
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            rows_raw: list[list[str]] = []
            max_col = 0
            total_rows = 0
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                total_rows = r_idx
                if r_idx > max_rows:
                    continue
                str_row = [format_cell_value(c) for c in row]
                while str_row and str_row[-1] == "":
                    str_row.pop()
                if len(str_row) > max_col:
                    max_col = len(str_row)
                rows_raw.append(str_row)
            max_col = max(max_col, 1)
            for r in rows_raw:
                if len(r) < max_col:
                    r.extend([""] * (max_col - len(r)))
            col_headers = [col_letter(i) for i in range(1, max_col + 1)]
            sheets_data.append({
                "name": name,
                "totalRows": total_rows,
                "totalCols": max_col,
                "truncated": total_rows > max_rows,
                "colLetters": col_headers,
                "rows": rows_raw,
            })
    finally:
        wb.close()
    return {
        "kind": "spreadsheet",
        "editable": True,
        "sheets": sheets_data,
    }


def parse_delimited(file_path: Path, delimiter: str = ",", max_rows: int = 2000) -> dict[str, Any]:
    content = ""
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "latin-1"):
        try:
            content = file_path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    reader = csv.reader(content.splitlines(), delimiter=delimiter)
    rows_raw: list[list[str]] = []
    max_col = 0
    total_rows = 0
    for r_idx, row in enumerate(reader, start=1):
        total_rows = r_idx
        if r_idx <= max_rows:
            if len(row) > max_col:
                max_col = len(row)
            rows_raw.append(row)
    max_col = max(max_col, 1)
    for r in rows_raw:
        if len(r) < max_col:
            r.extend([""] * (max_col - len(r)))
    return {
        "kind": "spreadsheet",
        "editable": True,
        "sheets": [{
            "name": file_path.name,
            "totalRows": total_rows,
            "totalCols": max_col,
            "truncated": total_rows > max_rows,
            "colLetters": [col_letter(i) for i in range(1, max_col + 1)],
            "rows": rows_raw,
        }],
    }


def save_spreadsheet_edits(
    file_path: Path,
    edits: list[dict[str, Any]],
    added_rows: list[dict[str, Any]] | None = None,
    deleted_rows: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    ext = file_path.suffix.lower()
    added_rows = added_rows or []
    deleted_rows = deleted_rows or []

    if ext in (".xlsx", ".xlsm"):
        keep_vba = ext == ".xlsm"
        wb = openpyxl.load_workbook(file_path, keep_vba=keep_vba)
        try:
            for item in edits:
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                r = int(item["row"])
                c = int(item["col"])
                val = item.get("value", "")
                cell = ws.cell(row=r, column=c)
                if val == "":
                    cell.value = None
                else:
                    if isinstance(cell.value, (int, float)):
                        try:
                            cell.value = float(val) if "." in str(val) else int(val)
                        except ValueError:
                            cell.value = str(val)
                    else:
                        cell.value = str(val)

            for item in added_rows:
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                cells = item.get("cells", [])
                ws.append([None if v == "" else v for v in cells])

            for item in sorted(deleted_rows, key=lambda x: int(x["row"]), reverse=True):
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                ws.delete_rows(int(item["row"]), 1)

            wb.save(file_path)
        finally:
            wb.close()
        return {"saved": len(edits) + len(added_rows) + len(deleted_rows)}

    elif ext in (".csv", ".tsv"):
        delimiter = "\t" if ext == ".tsv" else ","
        parsed = parse_delimited(file_path, delimiter=delimiter, max_rows=100000)
        rows = parsed["sheets"][0]["rows"]
        for item in edits:
            r_idx = int(item["row"]) - 1
            c_idx = int(item["col"]) - 1
            while len(rows) <= r_idx:
                rows.append([""] * parsed["sheets"][0]["totalCols"])
            while len(rows[r_idx]) <= c_idx:
                rows[r_idx].append("")
            rows[r_idx][c_idx] = str(item.get("value", ""))
        for item in added_rows:
            rows.append([str(v) for v in item.get("cells", [])])
        for item in sorted(deleted_rows, key=lambda x: int(x["row"]), reverse=True):
            r_idx = int(item["row"]) - 1
            if 0 <= r_idx < len(rows):
                rows.pop(r_idx)
        with open(file_path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=delimiter)
            writer.writerows(rows)
        return {"saved": len(edits) + len(added_rows) + len(deleted_rows)}

    raise ValueError(f"暂不支持保存该表格格式: {ext}")


# ---------------------------------------------------------------------------
# 2. Word (.docx)
# ---------------------------------------------------------------------------
def _update_docx_paragraph_preserving_style(p: Any, new_text: str) -> None:
    if not p.runs:
        p.add_run(new_text)
        return
    p.runs[0].text = new_text
    for r in p.runs[1:]:
        r.text = ""


def parse_docx_file(file_path: Path) -> dict[str, Any]:
    import docx
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(str(file_path))
    blocks: list[dict[str, Any]] = []
    para_idx = 0
    table_idx = 0
    non_empty_paras = 0

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            cur_p_idx = para_idx
            para_idx += 1
            text = p.text
            if not text.strip():
                continue
            non_empty_paras += 1
            style_name = (p.style.name if p.style else "") or ""
            level = 0
            if "Heading 1" in style_name or "标题 1" in style_name or "Title" in style_name:
                level = 1
            elif "Heading 2" in style_name or "标题 2" in style_name:
                level = 2
            elif "Heading 3" in style_name or "标题 3" in style_name:
                level = 3
            runs_html: list[str] = []
            for r in p.runs:
                t = html.escape(r.text)
                if not t:
                    continue
                if r.bold:
                    t = f"<b>{t}</b>"
                if r.italic:
                    t = f"<i>{t}</i>"
                runs_html.append(t)
            blocks.append({
                "type": "paragraph",
                "paraIdx": cur_p_idx,
                "level": level,
                "styleName": style_name,
                "html": "".join(runs_html) if runs_html else html.escape(text),
                "text": text,
            })
        elif isinstance(child, CT_Tbl):
            t = Table(child, doc)
            cur_t_idx = table_idx
            table_idx += 1
            t_rows: list[list[str]] = []
            for row in t.rows:
                t_rows.append([cell.text.strip() for cell in row.cells])
            blocks.append({
                "type": "table",
                "tableIdx": cur_t_idx,
                "rows": t_rows,
            })
    return {
        "kind": "docx",
        "editable": True,
        "paraCount": non_empty_paras,
        "tableCount": table_idx,
        "blocks": blocks,
    }


def save_docx_edits(file_path: Path, edits: list[dict[str, Any]]) -> dict[str, Any]:
    import docx

    doc = docx.Document(str(file_path))
    for item in edits:
        target_type = item.get("targetType")
        val = str(item.get("value", ""))
        if target_type == "paragraph":
            p_idx = int(item["paraIdx"])
            if 0 <= p_idx < len(doc.paragraphs):
                _update_docx_paragraph_preserving_style(doc.paragraphs[p_idx], val)
        elif target_type == "tableCell":
            t_idx = int(item["tableIdx"])
            r_idx = int(item["rowIdx"])
            c_idx = int(item["colIdx"])
            if 0 <= t_idx < len(doc.tables):
                tbl = doc.tables[t_idx]
                if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                    cell = tbl.rows[r_idx].cells[c_idx]
                    if cell.paragraphs:
                        _update_docx_paragraph_preserving_style(cell.paragraphs[0], val)
                        for extra_p in cell.paragraphs[1:]:
                            for r in extra_p.runs:
                                r.text = ""
                    else:
                        cell.text = val
    doc.save(str(file_path))
    return {"saved": len(edits)}


# ---------------------------------------------------------------------------
# 3. PowerPoint (.pptx)
# ---------------------------------------------------------------------------
def _update_pptx_text_frame(tf: Any, new_text: str) -> None:
    lines = new_text.split("\n")
    if not tf.paragraphs:
        tf.text = new_text
        return
    # Preserve first paragraph's first run font properties if present
    first_p = tf.paragraphs[0]
    font_name = None
    font_size = None
    font_bold = None
    font_color_rgb = None
    if first_p.runs:
        r0 = first_p.runs[0]
        font_name = r0.font.name
        font_size = r0.font.size
        font_bold = r0.font.bold
        try:
            if r0.font.color and r0.font.color.type == 1:
                font_color_rgb = r0.font.color.rgb
        except Exception:
            pass

    tf.clear()
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = line
        if font_name:
            run.font.name = font_name
        if font_size:
            run.font.size = font_size
        if font_bold is not None:
            run.font.bold = font_bold
        if font_color_rgb is not None:
            run.font.color.rgb = font_color_rgb


def parse_pptx_file(file_path: Path) -> dict[str, Any]:
    import pptx

    prs = pptx.Presentation(str(file_path))
    slides_data: list[dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides):
        items: list[dict[str, Any]] = []
        title_shape = None
        try:
            title_shape = slide.shapes.title
        except Exception:
            pass
        for sh_idx, shape in enumerate(slide.shapes):
            is_title = (title_shape is not None and shape == title_shape)
            if getattr(shape, "has_table", False):
                tbl = shape.table
                rows: list[list[str]] = []
                for r in tbl.rows:
                    rows.append([c.text.strip() for c in r.cells])
                items.append({
                    "type": "table",
                    "shapeIdx": sh_idx,
                    "name": shape.name or f"表格 {sh_idx + 1}",
                    "rows": rows,
                })
            elif getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text
                if not txt.strip() and not is_title:
                    continue
                items.append({
                    "type": "text",
                    "shapeIdx": sh_idx,
                    "isTitle": is_title,
                    "name": "幻灯片标题" if is_title else (shape.name or f"文本框 {sh_idx + 1}"),
                    "text": txt,
                })
        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = slide.notes_slide.notes_text_frame.text or ""
        except Exception:
            pass
        slides_data.append({
            "slideIdx": s_idx,
            "slideNumber": s_idx + 1,
            "items": items,
            "notes": notes_text,
        })
    return {
        "kind": "pptx",
        "editable": True,
        "slideCount": len(slides_data),
        "slides": slides_data,
    }


def save_pptx_edits(file_path: Path, edits: list[dict[str, Any]]) -> dict[str, Any]:
    import pptx

    prs = pptx.Presentation(str(file_path))
    for item in edits:
        s_idx = int(item["slideIdx"])
        if not (0 <= s_idx < len(prs.slides)):
            continue
        slide = prs.slides[s_idx]
        target_type = item.get("targetType")
        val = str(item.get("value", ""))
        if target_type == "shapeText":
            sh_idx = int(item["shapeIdx"])
            if 0 <= sh_idx < len(slide.shapes):
                shape = slide.shapes[sh_idx]
                if getattr(shape, "has_text_frame", False):
                    _update_pptx_text_frame(shape.text_frame, val)
        elif target_type == "tableCell":
            sh_idx = int(item["shapeIdx"])
            r_idx = int(item["rowIdx"])
            c_idx = int(item["colIdx"])
            if 0 <= sh_idx < len(slide.shapes):
                shape = slide.shapes[sh_idx]
                if getattr(shape, "has_table", False):
                    tbl = shape.table
                    if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                        cell = tbl.rows[r_idx].cells[c_idx]
                        _update_pptx_text_frame(cell.text_frame, val)
        elif target_type == "notes":
            slide.notes_slide.notes_text_frame.text = val
    prs.save(str(file_path))
    return {"saved": len(edits)}


# ---------------------------------------------------------------------------
# 4. Markdown (.md) & Plain Text (.txt)
# ---------------------------------------------------------------------------
def parse_text_file(file_path: Path) -> dict[str, Any]:
    content = ""
    used_enc = "utf-8"
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "latin-1"):
        try:
            content = file_path.read_text(encoding=enc)
            used_enc = enc
            break
        except UnicodeDecodeError:
            continue
    ext = file_path.suffix.lower()
    is_md = ext in (".md", ".markdown")
    return {
        "kind": "markdown" if is_md else "text",
        "editable": True,
        "encoding": used_enc,
        "content": content,
        "lineCount": len(content.splitlines()),
    }


def save_text_file(file_path: Path, content: str, encoding: str = "utf-8") -> dict[str, Any]:
    enc = encoding if encoding in ("utf-8-sig", "utf-8", "gb18030", "gbk") else "utf-8"
    file_path.write_text(content, encoding=enc)
    return {"saved": 1}


def normalize_file_path(raw_path: str) -> Path:
    p = raw_path.strip()
    if p.startswith("file:///"):
        p = p[8:]
    elif p.startswith("file://"):
        p = p[7:]
    p = p.replace("/", os.sep)
    return Path(p)


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Office & Document Preview + Editor</title>
<style>
  :root {
    --bg: #131313;
    --panel: #1b1b1d;
    --panel-alt: #222226;
    --header-bg: #1f2430;
    --border: #2e2e34;
    --text: #ececf1;
    --muted: #9ca3af;
    --accent: #3b82f6;
    --accent-soft: rgba(59, 130, 246, 0.16);
    --row-hover: rgba(255, 255, 255, 0.04);
    --row-selected: rgba(59, 130, 246, 0.14);
    --bold-color: #60a5fa;
    --highlight-bg: rgba(250, 204, 21, 0.25);
    --dirty-bg: rgba(245, 158, 11, 0.14);
    --dirty-border: #f59e0b;
    --success: #10b981;
    --danger: #ef4444;
  }
  html[data-theme="light"] {
    --bg: #fafafa;
    --panel: #ffffff;
    --panel-alt: #f3f4f6;
    --header-bg: #eef2ff;
    --border: #e5e7eb;
    --text: #1f2937;
    --muted: #6b7280;
    --accent: #2563eb;
    --accent-soft: rgba(37, 99, 235, 0.12);
    --row-hover: rgba(0, 0, 0, 0.03);
    --row-selected: rgba(37, 99, 235, 0.10);
    --bold-color: #1d4ed8;
    --highlight-bg: rgba(250, 204, 21, 0.4);
    --dirty-bg: rgba(245, 158, 11, 0.16);
    --dirty-border: #d97706;
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0;
    width: 100%; height: 100%;
    background: var(--bg);
    color: var(--text);
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif;
    font-size: 13px;
    overflow: hidden;
  }
  .app {
    display: flex;
    flex-direction: column;
    width: 100%;
    height: 100%;
  }
  /* Top Toolbar */
  .toolbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 8px 12px;
    background: var(--panel);
    border-bottom: 1px solid var(--border);
    flex-shrink: 0;
    flex-wrap: wrap;
  }
  .file-info {
    display: flex;
    align-items: center;
    gap: 8px;
    min-width: 0;
  }
  .ext-badge {
    font-size: 11px;
    font-weight: 700;
    padding: 2px 6px;
    border-radius: 4px;
    background: #107c41;
    color: #fff;
    letter-spacing: 0.5px;
    flex-shrink: 0;
  }
  .ext-badge.docx { background: #185abd; }
  .ext-badge.pptx { background: #c43e1c; }
  .ext-badge.csv { background: #0d9488; }
  .ext-badge.md { background: #7c3aed; }
  .ext-badge.txt { background: #4b5563; }
  .file-title {
    font-weight: 600;
    font-size: 13px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .file-meta {
    font-size: 11px;
    color: var(--muted);
    white-space: nowrap;
    flex-shrink: 0;
  }
  .status-toast {
    font-size: 11.5px;
    padding: 2px 8px;
    border-radius: 4px;
    display: none;
  }
  .status-toast.ok {
    display: inline-block;
    background: rgba(16, 185, 129, 0.16);
    color: var(--success);
    border: 1px solid rgba(16, 185, 129, 0.35);
  }
  .status-toast.err {
    display: inline-block;
    background: rgba(239, 68, 68, 0.16);
    color: var(--danger);
    border: 1px solid rgba(239, 68, 68, 0.35);
  }
  .controls {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }
  .search-input {
    background: var(--bg);
    border: 1px solid var(--border);
    color: var(--text);
    border-radius: 6px;
    padding: 4px 8px;
    font-size: 12px;
    width: 150px;
    outline: none;
  }
  .search-input:focus {
    border-color: var(--accent);
  }
  .btn {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    background: var(--panel-alt);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 4px 8px;
    font-size: 12px;
    cursor: pointer;
    user-select: none;
    transition: all 0.15s;
    white-space: nowrap;
  }
  .btn:hover:not(:disabled) {
    border-color: var(--accent);
    background: var(--accent-soft);
  }
  .btn:disabled {
    opacity: 0.45;
    cursor: not-allowed;
  }
  .btn.active {
    background: var(--accent-soft);
    border-color: var(--accent);
    color: var(--accent);
    font-weight: 600;
  }
  .btn.primary-save {
    background: var(--accent);
    border-color: var(--accent);
    color: #fff;
    font-weight: 600;
  }
  .btn.primary-save:hover:not(:disabled) {
    filter: brightness(1.1);
  }
  .btn.danger {
    color: var(--danger);
  }
  /* Sub Bar (Sheet tabs / Mode tabs) */
  .sheet-bar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 4px 12px;
    background: var(--panel-alt);
    border-bottom: 1px solid var(--border);
    flex-shrink: 0;
    overflow-x: auto;
  }
  .sheet-tabs {
    display: flex;
    gap: 4px;
  }
  .sheet-tab {
    padding: 3px 10px;
    border-radius: 4px;
    font-size: 12px;
    cursor: pointer;
    color: var(--muted);
    border: 1px solid transparent;
    white-space: nowrap;
  }
  .sheet-tab.active {
    background: var(--panel);
    color: var(--text);
    border-color: var(--border);
    font-weight: 600;
  }
  .filter-stat {
    font-size: 11px;
    color: var(--muted);
    white-space: nowrap;
  }
  /* Main Area */
  .main-area {
    flex: 1;
    min-height: 0;
    overflow: auto;
    position: relative;
  }
  /* Spreadsheet Grid */
  table.grid {
    border-collapse: separate;
    border-spacing: 0;
    width: max-content;
    min-width: 100%;
    font-size: 12.5px;
  }
  table.grid th, table.grid td {
    border-right: 1px solid var(--border);
    border-bottom: 1px solid var(--border);
    padding: 6px 10px;
    vertical-align: top;
    text-align: left;
    position: relative;
  }
  table.grid thead th {
    position: sticky;
    top: 0;
    z-index: 20;
    background: var(--header-bg);
    color: var(--text);
    font-weight: 600;
    white-space: nowrap;
  }
  table.grid thead tr.col-letter-row th {
    top: 0;
    font-size: 11px;
    color: var(--muted);
    text-align: center;
    padding: 3px 6px;
    background: var(--panel-alt);
    z-index: 22;
  }
  table.grid thead tr.header-row th {
    top: 23px;
    z-index: 21;
  }
  .row-num {
    position: sticky;
    left: 0;
    z-index: 10;
    background: var(--panel-alt) !important;
    color: var(--muted);
    text-align: center !important;
    font-family: monospace;
    font-size: 11px;
    min-width: 42px;
    user-select: none;
  }
  table.grid thead .row-num {
    z-index: 30 !important;
  }
  table.grid tbody tr:hover td {
    background: var(--row-hover);
  }
  table.grid tbody tr.selected td {
    background: var(--row-selected);
  }
  .cell-selected {
    outline: 2px solid var(--accent) !important;
    outline-offset: -2px;
  }
  .cell-dirty {
    background: var(--dirty-bg) !important;
  }
  .cell-dirty::after {
    content: "";
    position: absolute;
    top: 0;
    right: 0;
    border-width: 0 7px 7px 0;
    border-style: solid;
    border-color: transparent var(--dirty-border) transparent transparent;
  }
  .cell-box {
    max-width: 260px;
    max-height: 88px;
    overflow: hidden;
    text-overflow: ellipsis;
    line-height: 1.5;
    word-break: break-word;
    cursor: pointer;
    min-height: 18px;
  }
  .cell-box.wide {
    max-width: 460px;
    max-height: 130px;
  }
  .cell-box b, .doc-container b, .ppt-card b, .md-preview b, .md-preview strong {
    color: var(--bold-color);
    font-weight: 600;
  }
  .inline-editor {
    width: 100%;
    min-width: 220px;
    min-height: 68px;
    background: var(--bg);
    color: var(--text);
    border: 2px solid var(--accent);
    border-radius: 4px;
    padding: 4px 6px;
    font-family: inherit;
    font-size: 12.5px;
    line-height: 1.45;
    resize: both;
    outline: none;
  }
  mark.hl {
    background: var(--highlight-bg);
    color: inherit;
    padding: 0 2px;
    border-radius: 2px;
  }
  /* Word (.docx) Editable Reader */
  .doc-container {
    max-width: 840px;
    margin: 16px auto;
    padding: 24px 32px;
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 10px;
    line-height: 1.75;
  }
  .doc-editable-block {
    padding: 4px 8px;
    margin: 4px -8px;
    border-radius: 6px;
    border: 1px solid transparent;
    cursor: pointer;
    position: relative;
    transition: background 0.12s, border-color 0.12s;
  }
  .doc-editable-block:hover {
    background: var(--row-hover);
    border-color: var(--border);
  }
  .doc-container h1.doc-editable-block { font-size: 18px; margin: 14px -8px 6px; font-weight: 700; }
  .doc-container h2.doc-editable-block { font-size: 15px; margin: 12px -8px 6px; font-weight: 600; }
  .doc-container h3.doc-editable-block { font-size: 14px; margin: 10px -8px 4px; font-weight: 600; }
  .doc-container p.doc-editable-block { text-align: justify; }
  .doc-container table {
    width: 100%;
    border-collapse: collapse;
    margin: 12px 0;
    font-size: 12.5px;
  }
  .doc-container th, .doc-container td {
    border: 1px solid var(--border);
    padding: 6px 8px;
    cursor: pointer;
    position: relative;
  }
  .doc-container tr:first-child td {
    background: var(--header-bg);
    font-weight: 600;
  }
  /* PPT (.pptx) Slide Deck Editor */
  .ppt-layout {
    display: grid;
    grid-template-columns: 180px 1fr;
    height: 100%;
    overflow: hidden;
  }
  @media (max-width: 640px) {
    .ppt-layout { grid-template-columns: 1fr; }
  }
  .ppt-sidebar {
    background: var(--panel-alt);
    border-right: 1px solid var(--border);
    overflow-y: auto;
    padding: 8px;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .ppt-thumb {
    padding: 8px 10px;
    border-radius: 6px;
    background: var(--panel);
    border: 1px solid var(--border);
    cursor: pointer;
    display: flex;
    flex-direction: column;
    gap: 4px;
  }
  .ppt-thumb.active {
    border-color: var(--accent);
    background: var(--accent-soft);
  }
  .ppt-thumb-num {
    font-size: 11px;
    font-weight: 700;
    color: var(--accent);
  }
  .ppt-thumb-title {
    font-size: 12px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .ppt-stage {
    overflow-y: auto;
    padding: 20px 28px;
  }
  .ppt-card {
    max-width: 820px;
    margin: 0 auto;
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 24px 28px;
    display: flex;
    flex-direction: column;
    gap: 14px;
    box-shadow: 0 6px 20px rgba(0, 0, 0, 0.2);
  }
  .ppt-shape-box {
    padding: 10px 12px;
    border: 1px dashed var(--border);
    border-radius: 8px;
    cursor: pointer;
    position: relative;
    transition: all 0.15s;
  }
  .ppt-shape-box:hover {
    border-color: var(--accent);
    background: var(--row-hover);
  }
  .ppt-shape-label {
    font-size: 10.5px;
    color: var(--muted);
    margin-bottom: 4px;
    text-transform: uppercase;
  }
  .ppt-shape-text {
    white-space: pre-wrap;
    line-height: 1.6;
    font-size: 13.5px;
  }
  .ppt-shape-text.is-title {
    font-size: 18px;
    font-weight: 700;
  }
  /* Markdown & Text Split Editor */
  .text-workspace {
    display: grid;
    grid-template-columns: 1fr 1fr;
    height: 100%;
    overflow: hidden;
  }
  .text-workspace.mode-edit { grid-template-columns: 1fr; }
  .text-workspace.mode-preview { grid-template-columns: 1fr; }
  .code-pane {
    height: 100%;
    display: flex;
    flex-direction: column;
    border-right: 1px solid var(--border);
  }
  .full-textarea {
    flex: 1;
    width: 100%;
    background: var(--bg);
    color: var(--text);
    border: none;
    padding: 16px 20px;
    font-family: "JetBrains Mono", Consolas, "Microsoft YaHei", monospace;
    font-size: 13.5px;
    line-height: 1.7;
    resize: none;
    outline: none;
  }
  .md-preview {
    height: 100%;
    overflow-y: auto;
    padding: 20px 28px;
    line-height: 1.75;
    background: var(--panel);
  }
  .md-preview h1, .md-preview h2, .md-preview h3 {
    border-bottom: 1px solid var(--border);
    padding-bottom: 6px;
    margin-top: 18px;
  }
  .md-preview code {
    background: var(--panel-alt);
    padding: 2px 5px;
    border-radius: 4px;
    font-family: Consolas, monospace;
    font-size: 12px;
  }
  .md-preview pre {
    background: var(--bg);
    border: 1px solid var(--border);
    padding: 12px;
    border-radius: 6px;
    overflow-x: auto;
  }
  .md-preview blockquote {
    margin: 10px 0;
    padding: 6px 14px;
    border-left: 3px solid var(--accent);
    background: var(--accent-soft);
  }
  /* Bottom Inspector & Editor Drawer */
  .inspector {
    border-top: 2px solid var(--accent);
    background: var(--panel);
    padding: 10px 14px;
    flex-shrink: 0;
    height: 235px;
    min-height: 150px;
    max-height: 55%;
    display: none;
    flex-direction: column;
    gap: 8px;
  }
  .inspector.open {
    display: flex;
  }
  .inspector-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    font-size: 12px;
    color: var(--muted);
    flex-wrap: wrap;
  }
  .inspector-title {
    font-weight: 600;
    color: var(--text);
  }
  .inspector-split {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    flex: 1;
    min-height: 0;
  }
  @media (max-width: 720px) {
    .inspector-split { grid-template-columns: 1fr; }
  }
  .inspector-pane {
    display: flex;
    flex-direction: column;
    min-height: 0;
    gap: 4px;
  }
  .pane-label {
    font-size: 11px;
    color: var(--muted);
    display: flex;
    justify-content: space-between;
  }
  .inspector-textarea {
    flex: 1;
    width: 100%;
    resize: none;
    background: var(--bg);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 8px 10px;
    font-family: inherit;
    font-size: 13px;
    line-height: 1.6;
    outline: none;
  }
  .inspector-textarea:focus {
    border-color: var(--accent);
  }
  .inspector-body {
    flex: 1;
    overflow-y: auto;
    line-height: 1.65;
    font-size: 13px;
    white-space: pre-wrap;
    word-break: break-word;
    padding: 8px 10px;
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 6px;
  }
  .inspector-body b {
    color: var(--bold-color);
  }
  .empty-state {
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    height: 100%;
    color: var(--muted);
    gap: 8px;
    padding: 24px;
    text-align: center;
  }
</style>
</head>
<body>
<div class="app">
  <div class="toolbar">
    <div class="file-info">
      <span id="extBadge" class="ext-badge">XLSX</span>
      <span id="fileTitle" class="file-title">加载中...</span>
      <span id="fileMeta" class="file-meta"></span>
      <span id="statusToast" class="status-toast"></span>
    </div>
    <div class="controls">
      <input id="searchInput" class="search-input" type="text" placeholder="搜索内容 / 关键词..." />
      <button id="saveBtn" class="btn primary-save" disabled title="保存所有修改写回原文件 (Ctrl+S)">💾 保存修改</button>
      <button id="discardBtn" class="btn danger" style="display:none;" title="放弃所有未保存的修改">↩ 放弃</button>
      <button id="addRowBtn" class="btn" style="display:none;" title="在表格末尾新增一行">➕ 新增行</button>
      <button id="toggleRichBtn" class="btn active" title="将 <b> 标签和换行渲染为富文本">富文本渲染</button>
      <button id="toggleHeaderBtn" class="btn active" style="display:none;" title="将第 1 行作为冻结表头">首行表头</button>
      <button id="refreshBtn" class="btn" title="重新从磁盘读取最新文件">🔄 刷新</button>
      <button id="openExternalBtn" class="btn" title="使用系统默认 Excel / Word / PPT 打开">📂 本地打开</button>
      <button id="revealBtn" class="btn" title="在资源管理器中定位文件">📁 文件夹</button>
    </div>
  </div>
  <div id="sheetBar" class="sheet-bar" style="display:none;">
    <div id="sheetTabs" class="sheet-tabs"></div>
    <div id="filterStat" class="filter-stat"></div>
  </div>
  <div id="mainArea" class="main-area">
    <div class="empty-state">正在读取文件数据...</div>
  </div>
  <div id="inspector" class="inspector">
    <div class="inspector-header">
      <div>
        <span id="inspectorTitle" class="inspector-title">编辑与详情</span>
        <span id="inspectorCount" style="margin-left:10px;"></span>
      </div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button id="wrapBoldBtn" class="btn" title="给选中文字加上或取消 <b>...</b> 加粗标签 (Ctrl+B)"><b>B</b> 加粗选中</button>
        <button id="clearBoldBtn" class="btn" title="清除当前块内所有 <b> 标签">清除加粗</button>
        <button id="revertCellBtn" class="btn" title="还原此项到修改前的值">↩ 还原此项</button>
        <button id="deleteRowBtn" class="btn danger" style="display:none;" title="删除当前选中行">🗑 删除整行</button>
        <button id="copyCellBtn" class="btn">复制</button>
        <button id="closeInspectorBtn" class="btn">收起 ✕</button>
      </div>
    </div>
    <div class="inspector-split">
      <div class="inspector-pane">
        <div class="pane-label">
          <span>✏️ 直接修改内容（支持 Ctrl+B 加粗选中词，Ctrl+S 保存到原文件）</span>
        </div>
        <textarea id="inspectorTextarea" class="inspector-textarea" placeholder="在此输入或修改内容..."></textarea>
      </div>
      <div class="inspector-pane">
        <div class="pane-label">
          <span>👁️ 实时富文本预览</span>
        </div>
        <div id="inspectorBody" class="inspector-body"></div>
      </div>
    </div>
  </div>
</div>

<script>
(() => {
  const params = new URLSearchParams(window.location.search);
  const fileParam = params.get("file") || "";
  const tokenParam = params.get("token") || "";

  window.addEventListener("message", (event) => {
    const data = event.data;
    if (data && data.type === "theme-change" && data.payload) {
      const t = (data.payload.themeType || data.payload.theme || "").toLowerCase();
      document.documentElement.setAttribute("data-theme", t.includes("light") ? "light" : "dark");
    }
  });

  let payload = null;
  let origData = null; // Deep clone of original payload for revert
  let currentSheetIdx = 0;
  let currentSlideIdx = 0;
  let mdMode = "split"; // "split" | "edit" | "preview"
  let richRender = true;
  let firstRowHeader = true;
  let searchQuery = "";

  // Generic active target for bottom inspector:
  // { kind, key, title, getValue(), setValue(v), getOrigValue(), domEl }
  let activeTarget = null;

  // Dirty maps per file kind
  const dirtyMap = new Map();
  const addedRows = [];
  const deletedRows = [];
  let textDirty = false;

  const extBadge = document.getElementById("extBadge");
  const fileTitle = document.getElementById("fileTitle");
  const fileMeta = document.getElementById("fileMeta");
  const statusToast = document.getElementById("statusToast");
  const saveBtn = document.getElementById("saveBtn");
  const discardBtn = document.getElementById("discardBtn");
  const addRowBtn = document.getElementById("addRowBtn");
  const toggleRichBtn = document.getElementById("toggleRichBtn");
  const toggleHeaderBtn = document.getElementById("toggleHeaderBtn");
  const deleteRowBtn = document.getElementById("deleteRowBtn");
  const sheetBar = document.getElementById("sheetBar");
  const sheetTabs = document.getElementById("sheetTabs");
  const filterStat = document.getElementById("filterStat");
  const mainArea = document.getElementById("mainArea");
  const inspector = document.getElementById("inspector");
  const inspectorTitle = document.getElementById("inspectorTitle");
  const inspectorCount = document.getElementById("inspectorCount");
  const inspectorTextarea = document.getElementById("inspectorTextarea");
  const inspectorBody = document.getElementById("inspectorBody");

  function showToast(msg, isErr = false) {
    statusToast.textContent = msg;
    statusToast.className = "status-toast " + (isErr ? "err" : "ok");
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => {
      statusToast.className = "status-toast";
    }, 4000);
  }

  function apiHeaders() {
    const h = { "Content-Type": "application/json" };
    if (tokenParam) h["X-Sidecar-Token"] = tokenParam;
    return h;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function formatCellHtml(rawText) {
    if (!rawText) return "";
    let s = escapeHtml(rawText);
    if (richRender) {
      s = s.replace(/&lt;b&gt;([\s\S]*?)&lt;\/b&gt;/gi, "<b>$1</b>")
           .replace(/&lt;strong&gt;([\s\S]*?)&lt;\/strong&gt;/gi, "<b>$1</b>")
           .replace(/&lt;br\s*\/?&gt;/gi, "<br/>")
           .replace(/\n/g, "<br/>");
    }
    if (searchQuery) {
      const escapedQ = escapeHtml(searchQuery).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const re = new RegExp(`(${escapedQ})`, "gi");
      s = s.replace(/(<[^>]+>)|([^<]+)/g, (m, tag, txt) => tag ? tag : txt.replace(re, '<mark class="hl">$1</mark>'));
    }
    return s;
  }

  function renderSimpleMarkdown(mdText) {
    let lines = String(mdText ?? "").split(/\r?\n/);
    let out = [];
    let inCode = false;
    for (let line of lines) {
      if (line.trim().startsWith("```")) {
        inCode = !inCode;
        out.push(inCode ? "<pre><code>" : "</code></pre>");
        continue;
      }
      if (inCode) {
        out.push(escapeHtml(line) + "\n");
        continue;
      }
      let inline = escapeHtml(line)
        .replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
        .replace(/&lt;b&gt;([\s\S]*?)&lt;\/b&gt;/gi, "<b>$1</b>")
        .replace(/`([^`]+)`/g, "<code>$1</code>");
      if (searchQuery) {
        const escapedQ = escapeHtml(searchQuery).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const re = new RegExp(`(${escapedQ})`, "gi");
        inline = inline.replace(/(<[^>]+>)|([^<]+)/g, (m, tag, txt) => tag ? tag : txt.replace(re, '<mark class="hl">$1</mark>'));
      }
      if (line.startsWith("# ")) out.push(`<h1>${inline.slice(2)}</h1>`);
      else if (line.startsWith("## ")) out.push(`<h2>${inline.slice(3)}</h2>`);
      else if (line.startsWith("### ")) out.push(`<h3>${inline.slice(4)}</h3>`);
      else if (line.startsWith("> ")) out.push(`<blockquote>${inline.slice(2)}</blockquote>`);
      else if (line.trim() === "") out.push("<br/>");
      else out.push(`<p style="margin:4px 0;">${inline}</p>`);
    }
    if (inCode) out.push("</code></pre>");
    return out.join("");
  }

  function totalDirtyCount() {
    if (!payload) return 0;
    if (payload.kind === "markdown" || payload.kind === "text") {
      return textDirty ? 1 : 0;
    }
    return dirtyMap.size + addedRows.length + deletedRows.length;
  }

  function updateDirtyUI() {
    const count = totalDirtyCount();
    if (count > 0) {
      saveBtn.disabled = false;
      saveBtn.textContent = `💾 保存修改 (${count})`;
      discardBtn.style.display = "inline-flex";
    } else {
      saveBtn.disabled = true;
      saveBtn.textContent = "💾 保存修改";
      discardBtn.style.display = "none";
    }
  }

  function updateInspectorStats(rawVal) {
    const pureText = String(rawVal ?? "").replace(/<[^>]+>/g, "").replace(/\n/g, "");
    inspectorCount.textContent = `纯文字: ${pureText.length} 字 | 含标签总长: ${String(rawVal ?? "").length} 字符`;
    inspectorBody.innerHTML = formatCellHtml(rawVal);
  }

  function openTargetInInspector(target) {
    activeTarget = target;
    mainArea.querySelectorAll(".cell-selected").forEach(el => el.classList.remove("cell-selected"));
    if (target.domEl) target.domEl.classList.add("cell-selected");
    deleteRowBtn.style.display = target.kind === "spreadsheet" ? "inline-flex" : "none";
    inspectorTitle.textContent = target.title;
    const val = target.getValue();
    inspectorTextarea.value = val;
    updateInspectorStats(val);
    inspector.classList.add("open");
  }

  // -------------------------------------------------------------------------
  // Render 1: Spreadsheet (.xlsx / .csv / .tsv)
  // -------------------------------------------------------------------------
  function renderSpreadsheet() {
    sheetBar.style.display = "flex";
    addRowBtn.style.display = "inline-flex";
    toggleHeaderBtn.style.display = "inline-flex";
    toggleRichBtn.style.display = "inline-flex";

    const sheet = payload.sheets[currentSheetIdx] || payload.sheets[0];
    sheetTabs.innerHTML = "";
    payload.sheets.forEach((s, idx) => {
      const tab = document.createElement("div");
      tab.className = "sheet-tab" + (idx === currentSheetIdx ? " active" : "");
      tab.textContent = `${s.name} (${s.rows.length}×${s.totalCols})`;
      tab.onclick = () => { currentSheetIdx = idx; renderSpreadsheet(); };
      sheetTabs.appendChild(tab);
    });

    const rows = sheet.rows || [];
    const colLetters = sheet.colLetters || [];
    const headerRow = (firstRowHeader && rows.length > 0) ? rows[0] : null;
    const dataStartIdx = headerRow ? 1 : 0;

    const wideCols = new Set();
    for (let c = 0; c < colLetters.length; c++) {
      for (let r = dataStartIdx; r < Math.min(rows.length, 30); r++) {
        if ((rows[r][c] || "").length > 60) {
          wideCols.add(c);
          break;
        }
      }
    }

    const q = searchQuery.trim().toLowerCase();
    const matchedRows = [];
    for (let r = dataStartIdx; r < rows.length; r++) {
      if (!q || rows[r].some(cell => String(cell).toLowerCase().includes(q))) {
        matchedRows.push({ origRowNum: r + 1, cells: rows[r] });
      }
    }

    filterStat.textContent = q
      ? `筛选出 ${matchedRows.length} / ${rows.length - dataStartIdx} 行`
      : `共 ${rows.length} 行 · ${sheet.totalCols} 列（单击底部编辑 / 双击行内编辑 / Ctrl+S 保存）`;

    let htmlParts = ['<table class="grid"><thead>'];
    htmlParts.push('<tr class="col-letter-row"><th class="row-num">#</th>');
    colLetters.forEach((letter) => htmlParts.push(`<th>${letter}</th>`));
    htmlParts.push("</tr>");

    if (headerRow) {
      htmlParts.push('<tr class="header-row"><th class="row-num">1</th>');
      headerRow.forEach((h, cIdx) => {
        htmlParts.push(`<th data-r="1" data-c="${cIdx}">${escapeHtml(h) || colLetters[cIdx]}</th>`);
      });
      htmlParts.push("</tr>");
    }
    htmlParts.push("</thead><tbody>");

    matchedRows.forEach(({ origRowNum, cells }) => {
      htmlParts.push(`<tr data-row="${origRowNum}"><td class="row-num">${origRowNum}</td>`);
      cells.forEach((val, cIdx) => {
        const cls = wideCols.has(cIdx) ? "cell-box wide" : "cell-box";
        const k = `cell::${sheet.name}::${origRowNum}::${cIdx}`;
        const isDirty = dirtyMap.has(k);
        htmlParts.push(`<td data-r="${origRowNum}" data-c="${cIdx}" class="${isDirty ? "cell-dirty" : ""}"><div class="${cls}">${formatCellHtml(val)}</div></td>`);
      });
      htmlParts.push("</tr>");
    });
    htmlParts.push("</tbody></table>");
    mainArea.innerHTML = htmlParts.join("");

    mainArea.querySelectorAll("tbody td[data-c]").forEach((td) => {
      const rNum = parseInt(td.getAttribute("data-r"), 10);
      const cIdx = parseInt(td.getAttribute("data-c"), 10);
      const colName = headerRow ? (headerRow[cIdx] || colLetters[cIdx]) : colLetters[cIdx];
      const k = `cell::${sheet.name}::${rNum}::${cIdx}`;
      const makeTarget = () => ({
        kind: "spreadsheet",
        key: k,
        sheetIdx: currentSheetIdx,
        rowNum: rNum,
        colIdx: cIdx,
        domEl: td,
        title: `第 ${rNum} 行 · ${colLetters[cIdx]} 列【${colName}】`,
        getValue: () => sheet.rows[rNum - 1]?.[cIdx] ?? "",
        getOrigValue: () => origData.sheets[currentSheetIdx]?.rows[rNum - 1]?.[cIdx] ?? "",
        setValue: (newVal) => {
          sheet.rows[rNum - 1][cIdx] = newVal;
          const origVal = origData.sheets[currentSheetIdx]?.rows[rNum - 1]?.[cIdx];
          if (origVal !== undefined && newVal === origVal) dirtyMap.delete(k);
          else dirtyMap.set(k, { sheet: sheet.name, row: rNum, col: cIdx + 1, value: newVal });
          td.classList.toggle("cell-dirty", dirtyMap.has(k));
          const box = td.querySelector(".cell-box");
          if (box) box.innerHTML = formatCellHtml(newVal);
          updateDirtyUI();
          updateInspectorStats(newVal);
        }
      });

      td.addEventListener("click", () => {
        if (td.querySelector(".inline-editor")) return;
        mainArea.querySelectorAll("tbody tr.selected").forEach(tr => tr.classList.remove("selected"));
        td.parentElement.classList.add("selected");
        openTargetInInspector(makeTarget());
      });
      td.addEventListener("dblclick", () => {
        const t = makeTarget();
        openTargetInInspector(t);
        startInlineBoxEdit(td, t);
      });
    });
  }

  function startInlineBoxEdit(containerEl, target) {
    if (containerEl.querySelector(".inline-editor")) return;
    const contentEl = containerEl.querySelector(".cell-box") || containerEl;
    const currentVal = target.getValue();
    if (contentEl !== containerEl) contentEl.style.display = "none";

    const editor = document.createElement("textarea");
    editor.className = "inline-editor";
    editor.value = currentVal;
    containerEl.appendChild(editor);
    editor.focus();
    editor.setSelectionRange(editor.value.length, editor.value.length);

    const commit = () => {
      if (!editor.isConnected) return;
      const nextVal = editor.value;
      editor.remove();
      if (contentEl !== containerEl) contentEl.style.display = "";
      target.setValue(nextVal);
      if (activeTarget && activeTarget.key === target.key) {
        inspectorTextarea.value = nextVal;
      }
    };
    const cancel = () => {
      if (!editor.isConnected) return;
      editor.remove();
      if (contentEl !== containerEl) contentEl.style.display = "";
    };
    editor.addEventListener("blur", commit);
    editor.addEventListener("keydown", (e) => {
      if (e.key === "Escape") { e.preventDefault(); cancel(); }
      else if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); commit(); }
    });
  }

  // -------------------------------------------------------------------------
  // Render 2: Word (.docx) Editable Reader
  // -------------------------------------------------------------------------
  function renderDocx() {
    sheetBar.style.display = "flex";
    addRowBtn.style.display = "none";
    toggleHeaderBtn.style.display = "none";
    toggleRichBtn.style.display = "inline-flex";
    sheetTabs.innerHTML = `<div class="sheet-tab active">Word 文档 (${payload.paraCount} 段落 · ${payload.tableCount} 表格)</div>`;
    filterStat.textContent = "单击任意段落或表格单元格即可在底部编辑并按 Ctrl+S 保存写回原 .docx";

    const blocks = payload.blocks || [];
    const q = searchQuery.trim().toLowerCase();
    let htmlParts = ['<div class="doc-container">'];
    blocks.forEach((b, bIdx) => {
      if (b.type === "paragraph") {
        if (q && !b.text.toLowerCase().includes(q)) return;
        const k = `docx-p::${b.paraIdx}`;
        const dirtyCls = dirtyMap.has(k) ? " cell-dirty" : "";
        const tag = b.level === 1 ? "h1" : b.level === 2 ? "h2" : b.level === 3 ? "h3" : "p";
        htmlParts.push(`<${tag} class="doc-editable-block${dirtyCls}" data-bidx="${bIdx}" title="点击编辑此段落">${formatCellHtml(b.text)}</${tag}>`);
      } else if (b.type === "table") {
        htmlParts.push("<table>");
        (b.rows || []).forEach((r, rIdx) => {
          htmlParts.push("<tr>" + r.map((c, cIdx) => {
            const k = `docx-t::${b.tableIdx}::${rIdx}::${cIdx}`;
            const dirtyCls = dirtyMap.has(k) ? " cell-dirty" : "";
            return `<td class="${dirtyCls}" data-bidx="${bIdx}" data-r="${rIdx}" data-c="${cIdx}" title="点击编辑此表格单元格">${formatCellHtml(c)}</td>`;
          }).join("") + "</tr>");
        });
        htmlParts.push("</table>");
      }
    });
    htmlParts.push("</div>");
    mainArea.innerHTML = htmlParts.join("");

    // Bind paragraph clicks
    mainArea.querySelectorAll(".doc-editable-block").forEach((el) => {
      const bIdx = parseInt(el.getAttribute("data-bidx"), 10);
      const block = payload.blocks[bIdx];
      const origBlock = origData.blocks[bIdx];
      const k = `docx-p::${block.paraIdx}`;
      el.addEventListener("click", () => {
        openTargetInInspector({
          kind: "docx",
          key: k,
          domEl: el,
          title: `Word 段落 #${block.paraIdx + 1} (${block.styleName || "正文"})`,
          getValue: () => block.text,
          getOrigValue: () => origBlock.text,
          setValue: (newVal) => {
            block.text = newVal;
            if (newVal === origBlock.text) dirtyMap.delete(k);
            else dirtyMap.set(k, { targetType: "paragraph", paraIdx: block.paraIdx, value: newVal });
            el.classList.toggle("cell-dirty", dirtyMap.has(k));
            el.innerHTML = formatCellHtml(newVal);
            updateDirtyUI();
            updateInspectorStats(newVal);
          }
        });
      });
    });

    // Bind table cell clicks
    mainArea.querySelectorAll(".doc-container td[data-bidx]").forEach((td) => {
      const bIdx = parseInt(td.getAttribute("data-bidx"), 10);
      const rIdx = parseInt(td.getAttribute("data-r"), 10);
      const cIdx = parseInt(td.getAttribute("data-c"), 10);
      const block = payload.blocks[bIdx];
      const origBlock = origData.blocks[bIdx];
      const k = `docx-t::${block.tableIdx}::${rIdx}::${cIdx}`;
      td.addEventListener("click", () => {
        openTargetInInspector({
          kind: "docx",
          key: k,
          domEl: td,
          title: `Word 表格 #${block.tableIdx + 1} · 第 ${rIdx + 1} 行 第 ${cIdx + 1} 列`,
          getValue: () => block.rows[rIdx][cIdx],
          getOrigValue: () => origBlock.rows[rIdx][cIdx],
          setValue: (newVal) => {
            block.rows[rIdx][cIdx] = newVal;
            if (newVal === origBlock.rows[rIdx][cIdx]) dirtyMap.delete(k);
            else dirtyMap.set(k, { targetType: "tableCell", tableIdx: block.tableIdx, rowIdx: rIdx, colIdx: cIdx, value: newVal });
            td.classList.toggle("cell-dirty", dirtyMap.has(k));
            td.innerHTML = formatCellHtml(newVal);
            updateDirtyUI();
            updateInspectorStats(newVal);
          }
        });
      });
    });
  }

  // -------------------------------------------------------------------------
  // Render 3: PowerPoint (.pptx) Editable Slide Deck
  // -------------------------------------------------------------------------
  function renderPptx() {
    sheetBar.style.display = "flex";
    addRowBtn.style.display = "none";
    toggleHeaderBtn.style.display = "none";
    toggleRichBtn.style.display = "inline-flex";
    sheetTabs.innerHTML = `<div class="sheet-tab active">PPT 演示文稿 (共 ${payload.slideCount} 页幻灯片)</div>`;
    filterStat.textContent = "左侧切换幻灯片，点击任意文本框、表格或备注即可在底部编辑并按 Ctrl+S 保存写回原 .pptx";

    const slides = payload.slides || [];
    if (!slides.length) {
      mainArea.innerHTML = `<div class="empty-state">PPT 中没有幻灯片</div>`;
      return;
    }
    const slide = slides[currentSlideIdx] || slides[0];
    const origSlide = origData.slides[currentSlideIdx] || origData.slides[0];

    let sidebarHtml = slides.map((s, idx) => {
      const firstTitle = (s.items.find(i => i.isTitle) || s.items[0] || {}).text || "(无标题幻灯片)";
      return `<div class="ppt-thumb ${idx === currentSlideIdx ? "active" : ""}" data-sidx="${idx}">
        <span class="ppt-thumb-num">Slide ${s.slideNumber}</span>
        <span class="ppt-thumb-title">${escapeHtml(firstTitle)}</span>
      </div>`;
    }).join("");

    let stageItemsHtml = slide.items.map((item, iIdx) => {
      if (item.type === "text") {
        const k = `pptx-sh::${slide.slideIdx}::${item.shapeIdx}`;
        const dirtyCls = dirtyMap.has(k) ? " cell-dirty" : "";
        return `<div class="ppt-shape-box${dirtyCls}" data-iidx="${iIdx}">
          <div class="ppt-shape-label">${escapeHtml(item.name)}</div>
          <div class="ppt-shape-text ${item.isTitle ? "is-title" : ""}">${formatCellHtml(item.text)}</div>
        </div>`;
      } else if (item.type === "table") {
        let rowsHtml = (item.rows || []).map((r, rIdx) =>
          "<tr>" + r.map((c, cIdx) => {
            const k = `pptx-tbl::${slide.slideIdx}::${item.shapeIdx}::${rIdx}::${cIdx}`;
            const dirtyCls = dirtyMap.has(k) ? " cell-dirty" : "";
            return `<td class="${dirtyCls}" data-iidx="${iIdx}" data-r="${rIdx}" data-c="${cIdx}">${formatCellHtml(c)}</td>`;
          }).join("") + "</tr>"
        ).join("");
        return `<div class="ppt-shape-box">
          <div class="ppt-shape-label">${escapeHtml(item.name)} (表格)</div>
          <table class="grid" style="min-width:100%;">${rowsHtml}</table>
        </div>`;
      }
      return "";
    }).join("");

    const notesKey = `pptx-notes::${slide.slideIdx}`;
    const notesDirtyCls = dirtyMap.has(notesKey) ? " cell-dirty" : "";
    stageItemsHtml += `<div class="ppt-shape-box${notesDirtyCls}" id="pptNotesBox">
      <div class="ppt-shape-label">演讲者备注 (Speaker Notes)</div>
      <div class="ppt-shape-text" style="color:var(--muted);">${formatCellHtml(slide.notes || "(点击添加演讲者备注...)")}</div>
    </div>`;

    mainArea.innerHTML = `<div class="ppt-layout">
      <div class="ppt-sidebar">${sidebarHtml}</div>
      <div class="ppt-stage"><div class="ppt-card">${stageItemsHtml}</div></div>
    </div>`;

    mainArea.querySelectorAll(".ppt-thumb").forEach((el) => {
      el.addEventListener("click", () => {
        currentSlideIdx = parseInt(el.getAttribute("data-sidx"), 10);
        renderPptx();
      });
    });

    mainArea.querySelectorAll(".ppt-shape-box[data-iidx]").forEach((box) => {
      const iIdx = parseInt(box.getAttribute("data-iidx"), 10);
      const item = slide.items[iIdx];
      const origItem = origSlide.items[iIdx];
      const k = `pptx-sh::${slide.slideIdx}::${item.shapeIdx}`;
      box.addEventListener("click", () => {
        openTargetInInspector({
          kind: "pptx",
          key: k,
          domEl: box,
          title: `第 ${slide.slideNumber} 页 · ${item.name}`,
          getValue: () => item.text,
          getOrigValue: () => origItem.text,
          setValue: (newVal) => {
            item.text = newVal;
            if (newVal === origItem.text) dirtyMap.delete(k);
            else dirtyMap.set(k, { targetType: "shapeText", slideIdx: slide.slideIdx, shapeIdx: item.shapeIdx, value: newVal });
            box.classList.toggle("cell-dirty", dirtyMap.has(k));
            box.querySelector(".ppt-shape-text").innerHTML = formatCellHtml(newVal);
            updateDirtyUI();
            updateInspectorStats(newVal);
          }
        });
      });
    });

    mainArea.querySelectorAll(".ppt-card td[data-iidx]").forEach((td) => {
      const iIdx = parseInt(td.getAttribute("data-iidx"), 10);
      const rIdx = parseInt(td.getAttribute("data-r"), 10);
      const cIdx = parseInt(td.getAttribute("data-c"), 10);
      const item = slide.items[iIdx];
      const origItem = origSlide.items[iIdx];
      const k = `pptx-tbl::${slide.slideIdx}::${item.shapeIdx}::${rIdx}::${cIdx}`;
      td.addEventListener("click", (e) => {
        e.stopPropagation();
        openTargetInInspector({
          kind: "pptx",
          key: k,
          domEl: td,
          title: `第 ${slide.slideNumber} 页表格 · 第 ${rIdx + 1} 行 第 ${cIdx + 1} 列`,
          getValue: () => item.rows[rIdx][cIdx],
          getOrigValue: () => origItem.rows[rIdx][cIdx],
          setValue: (newVal) => {
            item.rows[rIdx][cIdx] = newVal;
            if (newVal === origItem.rows[rIdx][cIdx]) dirtyMap.delete(k);
            else dirtyMap.set(k, { targetType: "tableCell", slideIdx: slide.slideIdx, shapeIdx: item.shapeIdx, rowIdx: rIdx, colIdx: cIdx, value: newVal });
            td.classList.toggle("cell-dirty", dirtyMap.has(k));
            td.innerHTML = formatCellHtml(newVal);
            updateDirtyUI();
            updateInspectorStats(newVal);
          }
        });
      });
    });

    const notesBox = document.getElementById("pptNotesBox");
    if (notesBox) {
      notesBox.addEventListener("click", () => {
        openTargetInInspector({
          kind: "pptx",
          key: notesKey,
          domEl: notesBox,
          title: `第 ${slide.slideNumber} 页 · 演讲者备注`,
          getValue: () => slide.notes || "",
          getOrigValue: () => origSlide.notes || "",
          setValue: (newVal) => {
            slide.notes = newVal;
            if (newVal === (origSlide.notes || "")) dirtyMap.delete(notesKey);
            else dirtyMap.set(notesKey, { targetType: "notes", slideIdx: slide.slideIdx, value: newVal });
            notesBox.classList.toggle("cell-dirty", dirtyMap.has(notesKey));
            notesBox.querySelector(".ppt-shape-text").innerHTML = formatCellHtml(newVal || "(点击添加演讲者备注...)");
            updateDirtyUI();
            updateInspectorStats(newVal);
          }
        });
      });
    }
  }

  // -------------------------------------------------------------------------
  // Render 4: Markdown (.md) & Plain Text (.txt) Split Live Editor
  // -------------------------------------------------------------------------
  function renderTextOrMarkdown() {
    inspector.classList.remove("open");
    addRowBtn.style.display = "none";
    toggleHeaderBtn.style.display = "none";
    toggleRichBtn.style.display = "none";
    sheetBar.style.display = "flex";

    const isMd = payload.kind === "markdown";
    const modes = isMd
      ? [
          { id: "split", label: "分屏实时编辑" },
          { id: "edit", label: "仅源码编辑" },
          { id: "preview", label: "仅渲染预览" }
        ]
      : [{ id: "edit", label: "文本直接编辑" }];

    if (!isMd) mdMode = "edit";
    sheetTabs.innerHTML = "";
    modes.forEach(m => {
      const tab = document.createElement("div");
      tab.className = "sheet-tab" + (mdMode === m.id ? " active" : "");
      tab.textContent = m.label;
      tab.onclick = () => { mdMode = m.id; renderTextOrMarkdown(); };
      sheetTabs.appendChild(tab);
    });

    const updateStatText = (txt) => {
      const pureLen = txt.replace(/\s+/g, "").length;
      const lines = txt.split(/\r?\n/).length;
      filterStat.textContent = `共 ${lines} 行 · 非空字符 ${pureLen} 字 · 总长 ${txt.length} 字符（直接编辑按 Ctrl+S 保存）`;
    };
    updateStatText(payload.content || "");

    const wsCls = `text-workspace mode-${mdMode}`;
    let html = `<div class="${wsCls}">`;
    if (mdMode !== "preview") {
      html += `<div class="code-pane"><textarea id="fullTextEditor" class="full-textarea" spellcheck="false"></textarea></div>`;
    }
    if (isMd && mdMode !== "edit") {
      html += `<div id="mdLivePreview" class="md-preview">${renderSimpleMarkdown(payload.content || "")}</div>`;
    }
    html += `</div>`;
    mainArea.innerHTML = html;

    const fullEditor = document.getElementById("fullTextEditor");
    const mdLive = document.getElementById("mdLivePreview");
    if (fullEditor) {
      fullEditor.value = payload.content || "";
      fullEditor.addEventListener("input", () => {
        payload.content = fullEditor.value;
        textDirty = payload.content !== origData.content;
        updateDirtyUI();
        updateStatText(payload.content);
        if (mdLive) mdLive.innerHTML = renderSimpleMarkdown(payload.content);
      });
    }
  }

  // -------------------------------------------------------------------------
  // Inspector Events & Global Save
  // -------------------------------------------------------------------------
  inspectorTextarea.addEventListener("input", () => {
    if (!activeTarget) return;
    activeTarget.setValue(inspectorTextarea.value);
  });

  function toggleBoldSelection() {
    if (!activeTarget) return;
    const start = inspectorTextarea.selectionStart;
    const end = inspectorTextarea.selectionEnd;
    const val = inspectorTextarea.value;
    if (start === end) return;
    const selected = val.slice(start, end);
    let replacement;
    if (selected.startsWith("<b>") && selected.endsWith("</b>")) {
      replacement = selected.slice(3, -4);
    } else if (val.slice(Math.max(0, start - 3), start) === "<b>" && val.slice(end, end + 4) === "</b>") {
      inspectorTextarea.value = val.slice(0, start - 3) + selected + val.slice(end + 4);
      inspectorTextarea.focus();
      inspectorTextarea.setSelectionRange(start - 3, end - 3);
      activeTarget.setValue(inspectorTextarea.value);
      return;
    } else {
      replacement = `<b>${selected}</b>`;
    }
    inspectorTextarea.value = val.slice(0, start) + replacement + val.slice(end);
    inspectorTextarea.focus();
    inspectorTextarea.setSelectionRange(start, start + replacement.length);
    activeTarget.setValue(inspectorTextarea.value);
  }

  document.getElementById("wrapBoldBtn").addEventListener("click", toggleBoldSelection);

  document.getElementById("clearBoldBtn").addEventListener("click", () => {
    if (!activeTarget) return;
    inspectorTextarea.value = inspectorTextarea.value.replace(/<\/?b>/gi, "");
    activeTarget.setValue(inspectorTextarea.value);
  });

  document.getElementById("revertCellBtn").addEventListener("click", () => {
    if (!activeTarget) return;
    const origVal = activeTarget.getOrigValue() ?? "";
    inspectorTextarea.value = origVal;
    activeTarget.setValue(origVal);
  });

  addRowBtn.addEventListener("click", () => {
    if (!payload || payload.kind !== "spreadsheet") return;
    const sheet = payload.sheets[currentSheetIdx];
    const newRow = new Array(sheet.totalCols).fill("");
    sheet.rows.push(newRow);
    const newRowNum = sheet.rows.length;
    addedRows.push({ sheet: sheet.name, row: newRowNum, cells: newRow });
    updateDirtyUI();
    renderSpreadsheet();
    const firstTd = mainArea.querySelector(`td[data-r="${newRowNum}"][data-c="0"]`);
    if (firstTd) {
      firstTd.scrollIntoView({ behavior: "smooth", block: "center" });
      firstTd.click();
    }
  });

  deleteRowBtn.addEventListener("click", () => {
    if (!activeTarget || activeTarget.kind !== "spreadsheet") return;
    const sheet = payload.sheets[activeTarget.sheetIdx];
    const rNum = activeTarget.rowNum;
    if (firstRowHeader && rNum === 1) {
      showToast("不能删除冻结表头行", true);
      return;
    }
    sheet.rows.splice(rNum - 1, 1);
    deletedRows.push({ sheet: sheet.name, row: rNum });
    inspector.classList.remove("open");
    activeTarget = null;
    updateDirtyUI();
    renderSpreadsheet();
    showToast(`已标记删除第 ${rNum} 行（按保存生效）`);
  });

  async function saveAllChanges() {
    if (totalDirtyCount() === 0 || !fileParam) return;
    saveBtn.disabled = true;
    saveBtn.textContent = "正在保存...";
    try {
      let bodyPayload = { file: fileParam, kind: payload.kind };
      if (payload.kind === "spreadsheet") {
        addedRows.forEach(item => {
          const s = payload.sheets.find(sh => sh.name === item.sheet);
          if (s && s.rows[item.row - 1]) item.cells = s.rows[item.row - 1];
        });
        bodyPayload.edits = Array.from(dirtyMap.values());
        bodyPayload.addedRows = addedRows;
        bodyPayload.deletedRows = deletedRows;
      } else if (payload.kind === "docx" || payload.kind === "pptx") {
        bodyPayload.edits = Array.from(dirtyMap.values());
      } else if (payload.kind === "markdown" || payload.kind === "text") {
        bodyPayload.content = payload.content;
        bodyPayload.encoding = payload.encoding || "utf-8";
      }

      const res = await fetch(`/api/save?token=${encodeURIComponent(tokenParam)}`, {
        method: "POST",
        headers: apiHeaders(),
        body: JSON.stringify(bodyPayload)
      });
      const data = await res.json();
      if (!res.ok || data.error) {
        throw new Error(data.error || `HTTP ${res.status}`);
      }
      dirtyMap.clear();
      addedRows.length = 0;
      deletedRows.length = 0;
      textDirty = false;
      origData = JSON.parse(JSON.stringify(payload));
      updateDirtyUI();
      renderAll();
      showToast(`✓ 已成功保存写回原文件`);
    } catch (err) {
      updateDirtyUI();
      showToast(`保存失败: ${err.message}`, true);
    }
  }

  saveBtn.addEventListener("click", saveAllChanges);

  discardBtn.addEventListener("click", () => {
    if (!payload) return;
    payload = JSON.parse(JSON.stringify(origData));
    dirtyMap.clear();
    addedRows.length = 0;
    deletedRows.length = 0;
    textDirty = false;
    inspector.classList.remove("open");
    activeTarget = null;
    updateDirtyUI();
    renderAll();
    showToast("已放弃未保存的修改");
  });

  window.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      e.preventDefault();
      if (totalDirtyCount() > 0) saveAllChanges();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "b" && document.activeElement === inspectorTextarea) {
      e.preventDefault();
      toggleBoldSelection();
    }
  });

  function renderAll() {
    if (!payload) return;
    if (payload.kind === "spreadsheet") renderSpreadsheet();
    else if (payload.kind === "docx") renderDocx();
    else if (payload.kind === "pptx") renderPptx();
    else if (payload.kind === "markdown" || payload.kind === "text") renderTextOrMarkdown();
  }

  async function loadFile() {
    if (!fileParam) {
      fileTitle.textContent = "未指定文件";
      mainArea.innerHTML = `<div class="empty-state">在聊天框或右侧文件列表点击任意 .xlsx / .csv / .docx / .pptx / .md / .txt 文件即可在此处可视化预览与直接编辑</div>`;
      return;
    }
    try {
      const res = await fetch(`/api/data?file=${encodeURIComponent(fileParam)}&token=${encodeURIComponent(tokenParam)}`, {
        headers: apiHeaders()
      });
      const data = await res.json();
      if (!res.ok || data.error) {
        throw new Error(data.error || `HTTP ${res.status}`);
      }
      payload = data;
      origData = JSON.parse(JSON.stringify(data));
      dirtyMap.clear();
      addedRows.length = 0;
      deletedRows.length = 0;
      textDirty = false;
      updateDirtyUI();

      const ext = (data.ext || "").replace(".", "").toUpperCase();
      extBadge.textContent = ext || "FILE";
      const badgeMap = { DOCX: "docx", PPTX: "pptx", CSV: "csv", TSV: "csv", MD: "md", MARKDOWN: "md", TXT: "txt" };
      extBadge.className = "ext-badge " + (badgeMap[ext] || "");
      fileTitle.textContent = data.fileName || fileParam;
      fileTitle.title = data.filePath || fileParam;
      fileMeta.textContent = `${data.fileSizeStr} · 更新于 ${data.mtimeStr}`;
      renderAll();
    } catch (err) {
      mainArea.innerHTML = `<div class="empty-state">读取文件失败: ${escapeHtml(err.message)}</div>`;
    }
  }

  document.getElementById("searchInput").addEventListener("input", (e) => {
    searchQuery = e.target.value || "";
    renderAll();
  });
  toggleRichBtn.addEventListener("click", (e) => {
    richRender = !richRender;
    e.currentTarget.classList.toggle("active", richRender);
    renderAll();
    if (inspector.classList.contains("open")) {
      inspectorBody.innerHTML = formatCellHtml(inspectorTextarea.value);
    }
  });
  toggleHeaderBtn.addEventListener("click", (e) => {
    firstRowHeader = !firstRowHeader;
    e.currentTarget.classList.toggle("active", firstRowHeader);
    renderAll();
  });
  document.getElementById("refreshBtn").addEventListener("click", () => loadFile());
  document.getElementById("closeInspectorBtn").addEventListener("click", () => inspector.classList.remove("open"));
  document.getElementById("copyCellBtn").addEventListener("click", async (e) => {
    const btn = e.currentTarget;
    try {
      await navigator.clipboard.writeText(inspectorTextarea.value);
      btn.textContent = "已复制 ✓";
      setTimeout(() => { btn.textContent = "复制"; }, 1200);
    } catch {}
  });
  document.getElementById("openExternalBtn").addEventListener("click", async () => {
    if (!fileParam) return;
    await fetch(`/api/action?token=${encodeURIComponent(tokenParam)}`, {
      method: "POST",
      headers: apiHeaders(),
      body: JSON.stringify({ action: "open", file: fileParam })
    });
  });
  document.getElementById("revealBtn").addEventListener("click", async () => {
    if (!fileParam) return;
    await fetch(`/api/action?token=${encodeURIComponent(tokenParam)}`, {
      method: "POST",
      headers: apiHeaders(),
      body: JSON.stringify({ action: "reveal", file: fileParam })
    });
  });

  loadFile();
})();
</script>
</body>
</html>
"""


class PreviewHandler(BaseHTTPRequestHandler):
    token: str = os.environ.get("ANTIGRAVITY_SIDECAR_UI_TOKEN", "")

    def log_message(self, format: str, *args: Any) -> None:
        sys.stderr.write("[office-preview] " + (format % args) + "\n")

    def _send_json(self, status: int, data: dict[str, Any]) -> None:
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, status: int, content: str) -> None:
        body = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        qs = parse_qs(parsed.query)
        if parsed.path in ("/", "/index.html"):
            self._send_html(200, HTML_PAGE)
            return
        if parsed.path == "/api/data":
            raw_file = (qs.get("file") or [""])[0]
            if not raw_file:
                self._send_json(400, {"error": "Missing file parameter"})
                return
            try:
                fp = normalize_file_path(raw_file)
                if not fp.exists():
                    self._send_json(404, {"error": f"文件不存在: {fp}"})
                    return
                stat = fp.stat()
                size_kb = stat.st_size / 1024.0
                size_str = f"{size_kb:.1f} KB" if size_kb < 1024 else f"{size_kb / 1024.0:.2f} MB"
                mtime_str = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
                ext = fp.suffix.lower()
                if ext in (".xlsx", ".xlsm"):
                    result = parse_xlsx(fp)
                elif ext == ".csv":
                    result = parse_delimited(fp, delimiter=",")
                elif ext == ".tsv":
                    result = parse_delimited(fp, delimiter="\t")
                elif ext == ".docx":
                    result = parse_docx_file(fp)
                elif ext == ".pptx":
                    result = parse_pptx_file(fp)
                elif ext in (".md", ".markdown", ".txt", ".log"):
                    result = parse_text_file(fp)
                else:
                    self._send_json(400, {"error": f"暂不支持该文件扩展名: {ext}"})
                    return
                result.update({
                    "fileName": fp.name,
                    "filePath": str(fp),
                    "ext": ext,
                    "fileSizeStr": size_str,
                    "mtimeStr": mtime_str,
                })
                self._send_json(200, result)
            except Exception as e:
                traceback.print_exc()
                self._send_json(500, {"error": str(e)})
            return
        self._send_json(404, {"error": "Not found"})

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        length = int(self.headers.get("Content-Length", "0"))
        body_raw = self.rfile.read(length).decode("utf-8") if length > 0 else "{}"

        if parsed.path == "/api/save":
            try:
                data = json.loads(body_raw)
                fp = normalize_file_path(data.get("file", ""))
                if not fp.exists():
                    self._send_json(404, {"error": f"文件不存在: {fp}"})
                    return
                kind = data.get("kind", "")
                if kind == "spreadsheet":
                    res = save_spreadsheet_edits(
                        fp,
                        data.get("edits") or [],
                        data.get("addedRows") or [],
                        data.get("deletedRows") or [],
                    )
                elif kind == "docx":
                    res = save_docx_edits(fp, data.get("edits") or [])
                elif kind == "pptx":
                    res = save_pptx_edits(fp, data.get("edits") or [])
                elif kind in ("markdown", "text"):
                    res = save_text_file(fp, data.get("content", ""), data.get("encoding", "utf-8"))
                else:
                    raise ValueError(f"未知文件类型: {kind}")
                self._send_json(200, {"ok": True, **res})
            except PermissionError:
                self._send_json(
                    423,
                    {"error": "该文件正被本地 Office/WPS 占用锁定，请先关闭外部软件中的窗口后再按 Ctrl+S 保存"},
                )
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
    port = int(os.environ.get("ANTIGRAVITY_SIDECAR_WEB_PORT", "8765"))
    server = ThreadingHTTPServer(("127.0.0.1", port), PreviewHandler)
    print(f"[office-preview] Listening on http://127.0.0.1:{port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
