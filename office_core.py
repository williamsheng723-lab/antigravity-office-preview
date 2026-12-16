# -*- coding: utf-8 -*-
"""Core document parsing, serialization, and security helpers for office-preview."""

from __future__ import annotations

import base64
from copy import deepcopy
import csv
from datetime import datetime
import hmac
import html
import os
from pathlib import Path
import re
from typing import Any, Iterator
from urllib.parse import unquote

import openpyxl

SUPPORTED_TEXT_EXTS = {".md", ".markdown", ".txt", ".log"}
SUPPORTED_IMAGE_MIME = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".svg": "image/svg+xml",
    ".bmp": "image/bmp",
    ".avif": "image/avif",
    ".ico": "image/x-icon",
}
EMBEDDABLE_IMAGE_MIMES = set(SUPPORTED_IMAGE_MIME.values())
MAX_INLINE_IMAGE_BYTES = 5 * 1024 * 1024
MAX_RW_XLSX_BYTES = 15 * 1024 * 1024
MAX_FORMULA_XLSX_BYTES = 8 * 1024 * 1024

_NUMERIC_RE = re.compile(r"^-?(?:0|[1-9]\d*)(?:\.\d+)?$")
_BOLD_SPLIT_RE = re.compile(r"(<b>[\s\S]*?</b>)", re.IGNORECASE)


class ConflictError(RuntimeError):
    """Raised when the file on disk was modified after the client loaded it."""


class AuthError(PermissionError):
    """Raised when the request token does not match the sidecar UI token."""


def normalize_file_path(raw_path: str) -> Path:
    """Normalize local paths and file:// URIs into a Path object."""
    p = raw_path.strip()
    if p.startswith("file:///"):
        p = unquote(p[8:])
    elif p.startswith("file://"):
        p = unquote(p[7:])
    if len(p) >= 3 and p[0] == "/" and p[2] == ":" and p[1].isalpha():
        p = p[1:]
    return Path(p.replace("/", os.sep))


def is_token_authorized(expected_token: str, query_token: str, header_token: str) -> bool:
    """Validate request token when ANTIGRAVITY_SIDECAR_UI_TOKEN is configured."""
    if not expected_token:
        return True
    candidate = header_token or query_token
    if not candidate:
        return False
    return hmac.compare_digest(expected_token, candidate)


def file_mtime_ns(file_path: Path) -> int:
    """Return file nanosecond mtime as an integer."""
    return int(file_path.stat().st_mtime_ns)


def format_mtime(ts: float) -> str:
    """Format POSIX timestamp to local readable datetime."""
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


def format_file_size(num_bytes: int) -> str:
    """Format byte size into KB or MB display string."""
    size_kb = num_bytes / 1024.0
    if size_kb < 1024:
        return f"{size_kb:.1f} KB"
    return f"{size_kb / 1024.0:.2f} MB"


def verify_expected_mtime(
    file_path: Path,
    expected_mtime_ns: int | None,
    force: bool = False,
) -> None:
    """Prevent silent overwrite if file changed on disk since load."""
    if force or expected_mtime_ns is None:
        return
    current = file_mtime_ns(file_path)
    if current != int(expected_mtime_ns):
        raise ConflictError(
            "磁盘上的文件已被外部程序或 Agent 更新，请先刷新或选择「强制覆盖保存」。"
        )


def resolve_local_image(doc_path: Path, raw_src: str) -> Path | None:
    """Resolve a safe local image path referenced by a Markdown document."""
    src = unquote(raw_src.strip()).split("?", 1)[0].split("#", 1)[0]
    if not src or re.match(r"^(?:https?|data|blob|javascript):", src, re.IGNORECASE):
        return None
    candidate = normalize_file_path(src) if (src.startswith("file://") or Path(src).is_absolute()) else (doc_path.parent / src)
    try:
        resolved = candidate.resolve()
    except OSError:
        return None
    if resolved.suffix.lower() not in SUPPORTED_IMAGE_MIME or not resolved.is_file():
        return None
    return resolved


# ---------------------------------------------------------------------------
# 1. Excel / CSV / TSV
# ---------------------------------------------------------------------------
def col_letter(n: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    res: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res.append(chr(65 + rem))
    return "".join(reversed(res))


def format_cell_value(val: Any) -> str:
    """Format a Python cell value for grid display."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S") if (val.hour or val.minute or val.second) else val.strftime("%Y-%m-%d")
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.6f}".rstrip("0").rstrip(".")
    return str(val)


def _coerce_spreadsheet_value(val: Any, orig_val: Any = None) -> Any:
    """Coerce edited cell input without corrupting formulas or leading-zero codes."""
    if val is None or val == "":
        return None
    s = str(val)
    if s.startswith("="):
        return s
    if isinstance(orig_val, bool):
        low = s.strip().lower()
        if low == "true":
            return True
        if low == "false":
            return False
    stripped = s.strip()
    if _NUMERIC_RE.match(stripped):
        return float(stripped) if "." in stripped else int(stripped)
    return s


def _parse_xlsx_sheet_rw(
    ws_val: Any,
    ws_fml: Any | None,
    max_rows: int,
) -> dict[str, Any]:
    rows_raw: list[list[str]] = []
    formulas: dict[str, str] = {}
    max_col = 0
    total_rows = ws_val.max_row or 0

    for r_idx, row in enumerate(ws_val.iter_rows(values_only=True), start=1):
        if r_idx > max_rows:
            break
        str_row: list[str] = []
        for c_idx, cell_val in enumerate(row, start=1):
            fml_val = None
            if ws_fml is not None:
                raw_fml = ws_fml.cell(row=r_idx, column=c_idx).value
                if isinstance(raw_fml, str) and raw_fml.startswith("="):
                    fml_val = raw_fml
                    formulas[f"{r_idx}:{c_idx}"] = raw_fml
            if cell_val is None and fml_val is not None:
                str_row.append(fml_val)
            else:
                str_row.append(format_cell_value(cell_val))
        while str_row and str_row[-1] == "":
            str_row.pop()
        if len(str_row) > max_col:
            max_col = len(str_row)
        rows_raw.append(str_row)

    merges: list[dict[str, int]] = []
    for rng in ws_val.merged_cells.ranges:
        if rng.min_row <= max_rows:
            merges.append({
                "sr": int(rng.min_row),
                "sc": int(rng.min_col),
                "er": int(min(rng.max_row, max_rows)),
                "ec": int(rng.max_col),
            })
            max_col = max(max_col, int(rng.max_col))

    max_col = max(max_col, 1)
    for r in rows_raw:
        if len(r) < max_col:
            r.extend([""] * (max_col - len(r)))

    return {
        "name": ws_val.title,
        "totalRows": max(total_rows, len(rows_raw)),
        "totalCols": max_col,
        "truncated": total_rows > max_rows,
        "maxRowsLoaded": max_rows,
        "colLetters": [col_letter(i) for i in range(1, max_col + 1)],
        "rows": rows_raw,
        "merges": merges,
        "formulas": formulas,
    }


def _parse_xlsx_sheet_ro(ws: Any, max_rows: int) -> dict[str, Any]:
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
    return {
        "name": ws.title,
        "totalRows": total_rows,
        "totalCols": max_col,
        "truncated": total_rows > max_rows,
        "maxRowsLoaded": max_rows,
        "colLetters": [col_letter(i) for i in range(1, max_col + 1)],
        "rows": rows_raw,
        "merges": [],
        "formulas": {},
    }


def parse_xlsx(file_path: Path, max_rows: int = 2000) -> dict[str, Any]:
    """Parse .xlsx/.xlsm workbooks including merged cell ranges and formula fallback."""
    fsize = file_path.stat().st_size
    if fsize <= MAX_RW_XLSX_BYTES:
        wb_val = openpyxl.load_workbook(file_path, data_only=True, read_only=False)
        wb_fml = (
            openpyxl.load_workbook(file_path, data_only=False, read_only=False)
            if fsize <= MAX_FORMULA_XLSX_BYTES
            else None
        )
        sheets_data: list[dict[str, Any]] = []
        try:
            for name in wb_val.sheetnames:
                ws_fml = wb_fml[name] if (wb_fml is not None and name in wb_fml.sheetnames) else None
                sheets_data.append(_parse_xlsx_sheet_rw(wb_val[name], ws_fml, max_rows))
        finally:
            wb_val.close()
            if wb_fml is not None:
                wb_fml.close()
    else:
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        sheets_data = []
        try:
            for name in wb.sheetnames:
                sheets_data.append(_parse_xlsx_sheet_ro(wb[name], max_rows))
        finally:
            wb.close()
    return {
        "kind": "spreadsheet",
        "editable": True,
        "sheets": sheets_data,
    }


def parse_delimited(file_path: Path, delimiter: str = ",", max_rows: int = 2000) -> dict[str, Any]:
    """Parse CSV or TSV files with multi-encoding fallback."""
    content = ""
    used_enc = "utf-8-sig"
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "latin-1"):
        try:
            content = file_path.read_text(encoding=enc)
            used_enc = enc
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
        "encoding": used_enc,
        "sheets": [{
            "name": file_path.name,
            "totalRows": total_rows,
            "totalCols": max_col,
            "truncated": total_rows > max_rows,
            "maxRowsLoaded": max_rows,
            "colLetters": [col_letter(i) for i in range(1, max_col + 1)],
            "rows": rows_raw,
            "merges": [],
            "formulas": {},
        }],
    }


def save_spreadsheet_edits(
    file_path: Path,
    edits: list[dict[str, Any]],
    added_rows: list[dict[str, Any]] | None = None,
    deleted_rows: list[dict[str, Any]] | None = None,
    expected_mtime_ns: int | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Persist spreadsheet deletes, cell edits (post-delete coordinates), and appended rows."""
    verify_expected_mtime(file_path, expected_mtime_ns, force=force)
    ext = file_path.suffix.lower()
    added_rows = added_rows or []
    deleted_rows = deleted_rows or []

    if ext in (".xlsx", ".xlsm"):
        keep_vba = ext == ".xlsm"
        wb = openpyxl.load_workbook(file_path, keep_vba=keep_vba)
        try:
            for item in sorted(deleted_rows, key=lambda x: int(x["row"]), reverse=True):
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                ws.delete_rows(int(item["row"]), 1)

            for item in edits:
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                r = int(item["row"])
                c = int(item["col"])
                cell = ws.cell(row=r, column=c)
                cell.value = _coerce_spreadsheet_value(item.get("value", ""), cell.value)

            for item in added_rows:
                sheet_name = item.get("sheet")
                ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
                cells = item.get("cells", [])
                ws.append([_coerce_spreadsheet_value(v) for v in cells])

            wb.save(file_path)
        finally:
            wb.close()
        return {
            "saved": len(edits) + len(added_rows) + len(deleted_rows),
            "mtimeNs": file_mtime_ns(file_path),
            "mtimeStr": format_mtime(file_path.stat().st_mtime),
        }

    if ext in (".csv", ".tsv"):
        delimiter = "\t" if ext == ".tsv" else ","
        parsed = parse_delimited(file_path, delimiter=delimiter, max_rows=200000)
        rows = parsed["sheets"][0]["rows"]
        for item in sorted(deleted_rows, key=lambda x: int(x["row"]), reverse=True):
            r_idx = int(item["row"]) - 1
            if 0 <= r_idx < len(rows):
                rows.pop(r_idx)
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
        enc = parsed.get("encoding", "utf-8-sig")
        write_enc = enc if enc in ("utf-8-sig", "utf-8", "gb18030", "gbk") else "utf-8-sig"
        with open(file_path, "w", encoding=write_enc, newline="") as f:
            writer = csv.writer(f, delimiter=delimiter)
            writer.writerows(rows)
        return {
            "saved": len(edits) + len(added_rows) + len(deleted_rows),
            "mtimeNs": file_mtime_ns(file_path),
            "mtimeStr": format_mtime(file_path.stat().st_mtime),
        }

    raise ValueError(f"暂不支持保存该表格格式: {ext}")


# ---------------------------------------------------------------------------
# 2. Word (.docx)
# ---------------------------------------------------------------------------
def _iter_docx_para_runs(p: Any) -> Iterator[Any]:
    """Yield Run objects in reading order, including runs nested inside hyperlinks."""
    from docx.oxml.ns import qn
    from docx.text.run import Run

    for child in p._p:
        if child.tag == qn("w:r"):
            yield Run(child, p)
        elif child.tag == qn("w:hyperlink"):
            for sub in child:
                if sub.tag == qn("w:r"):
                    yield Run(sub, p)


def _extract_docx_runs_rich(p: Any) -> tuple[str, str]:
    """Return (editable_text_with_bold_tags, escaped_rich_html) merging adjacent bold spans."""
    edit_chunks: list[tuple[bool, str]] = []
    html_parts: list[str] = []
    for r in _iter_docx_para_runs(p):
        t = r.text
        if not t:
            continue
        is_bold = bool(r.bold)
        if edit_chunks and edit_chunks[-1][0] == is_bold:
            edit_chunks[-1] = (is_bold, edit_chunks[-1][1] + t)
        else:
            edit_chunks.append((is_bold, t))

        esc = html.escape(t)
        if is_bold:
            esc = f"<b>{esc}</b>"
        if r.italic:
            esc = f"<i>{esc}</i>"
        html_parts.append(esc)

    edit_parts = [f"<b>{txt}</b>" if is_b else txt for is_b, txt in edit_chunks]
    return "".join(edit_parts), "".join(html_parts)


def _extract_docx_images(doc: Any, p: Any) -> list[dict[str, Any]]:
    """Extract inline/anchored images contained inside a Word paragraph."""
    from docx.oxml.ns import qn

    images: list[dict[str, Any]] = []
    blips = p._element.xpath(".//*[local-name()='blip']")
    for blip in blips:
        rid = blip.get(qn("r:embed"))
        if not rid:
            continue
        part = doc.part.related_parts.get(rid)
        if part is None:
            continue
        ctype = getattr(part, "content_type", "") or ""
        blob = getattr(part, "blob", b"")
        if not blob or len(blob) > MAX_INLINE_IMAGE_BYTES or ctype not in EMBEDDABLE_IMAGE_MIMES:
            continue
        b64 = base64.b64encode(blob).decode("ascii")
        width_px: int | None = None
        drawing = blip.xpath("ancestor::*[local-name()='drawing'][1]")
        if drawing:
            extents = drawing[0].xpath(".//*[local-name()='extent']")
            if extents:
                cx = extents[0].get("cx")
                if cx and cx.isdigit():
                    width_px = max(40, min(900, round(int(cx) / 9525)))
        images.append({
            "type": "image",
            "src": f"data:{ctype};base64,{b64}",
            "widthPx": width_px,
            "alt": Path(str(getattr(part, "partname", "image"))).name,
        })
    return images


def _extract_docx_table(t: Any) -> dict[str, Any]:
    """Extract a Word table preserving merged cell spans (colspan/rowspan)."""
    grid_tcs = [[c._tc for c in row.cells] for row in t.rows]
    n_rows = len(grid_tcs)
    n_cols = max((len(r) for r in grid_tcs), default=0)

    seen_tcs: set[int] = set()
    rows_cells: list[list[dict[str, Any]]] = []
    plain_rows: list[list[str]] = []

    for r_idx in range(n_rows):
        row_out: list[dict[str, Any]] = []
        plain_out: list[str] = []
        for c_idx in range(len(grid_tcs[r_idx])):
            tc = grid_tcs[r_idx][c_idx]
            tc_id = id(tc)
            cell_text = t.rows[r_idx].cells[c_idx].text.strip()
            plain_out.append(cell_text)
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)

            colspan = 1
            while c_idx + colspan < len(grid_tcs[r_idx]) and grid_tcs[r_idx][c_idx + colspan] is tc:
                colspan += 1
            rowspan = 1
            while (
                r_idx + rowspan < n_rows
                and c_idx < len(grid_tcs[r_idx + rowspan])
                and grid_tcs[r_idx + rowspan][c_idx] is tc
            ):
                rowspan += 1

            row_out.append({
                "r": r_idx,
                "c": c_idx,
                "rowspan": rowspan,
                "colspan": colspan,
                "text": cell_text,
            })
        rows_cells.append(row_out)
        plain_rows.append(plain_out)

    return {
        "rows": plain_rows,
        "mergedRows": rows_cells,
        "rowCount": n_rows,
        "colCount": n_cols,
    }


def _clone_rpr_with_bold(base_rpr: Any | None, is_bold: bool) -> Any | None:
    """Clone an OOXML w:rPr element with bold toggled cleanly."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    rpr = deepcopy(base_rpr) if base_rpr is not None else OxmlElement("w:rPr")
    for tag in ("w:b", "w:bCs"):
        existing = rpr.find(qn(tag))
        if existing is not None:
            rpr.remove(existing)
    if is_bold:
        rpr.insert(0, OxmlElement("w:b"))
        rpr.insert(1, OxmlElement("w:bCs"))
    elif len(rpr) == 0:
        return None
    return rpr


def _write_docx_paragraph_with_bold(p: Any, new_text: str) -> None:
    """Update a Word paragraph supporting <b>...</b> tags while preserving base font styling."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    base_rpr = None
    for r in p.runs:
        rpr = r._r.rPr
        if rpr is not None:
            # Prefer a non-bold run as baseline template when available
            if not r.bold:
                base_rpr = deepcopy(rpr)
                break
            if base_rpr is None:
                base_rpr = deepcopy(rpr)

    segments: list[tuple[bool, str]] = []
    if re.search(r"<b>[\s\S]*?</b>", new_text, re.IGNORECASE):
        for part in _BOLD_SPLIT_RE.split(new_text):
            if not part:
                continue
            if part.lower().startswith("<b>") and part.lower().endswith("</b>"):
                inner = part[3:-4]
                if inner:
                    segments.append((True, inner))
            else:
                segments.append((False, part))
    else:
        segments.append((False, new_text))

    if not segments:
        segments.append((False, ""))

    p_elem = p._p
    for child in list(p_elem):
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            p_elem.remove(child)

    for is_bold, text in segments:
        r_elem = OxmlElement("w:r")
        rpr = _clone_rpr_with_bold(base_rpr, is_bold)
        if rpr is not None:
            r_elem.append(rpr)
        t_elem = OxmlElement("w:t")
        if text.startswith(" ") or text.endswith(" ") or "\n" in text:
            t_elem.set(qn("xml:space"), "preserve")
        t_elem.text = text
        r_elem.append(t_elem)
        p_elem.append(r_elem)


def parse_docx_file(file_path: Path) -> dict[str, Any]:
    """Parse Word (.docx) paragraphs, rich bold runs, headings outline, merged tables, and images."""
    import docx
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(str(file_path))
    blocks: list[dict[str, Any]] = []
    outline: list[dict[str, Any]] = []
    para_idx = 0
    table_idx = 0
    non_empty_paras = 0
    image_count = 0

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            cur_p_idx = para_idx
            para_idx += 1

            images = _extract_docx_images(doc, p)
            for img in images:
                image_count += 1
                blocks.append(img)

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
            elif "Heading 4" in style_name or "标题 4" in style_name:
                level = 4

            edit_text, rich_html = _extract_docx_runs_rich(p)
            if level > 0:
                outline.append({
                    "paraIdx": cur_p_idx,
                    "level": level,
                    "text": text.strip(),
                })
            blocks.append({
                "type": "paragraph",
                "paraIdx": cur_p_idx,
                "level": level,
                "styleName": style_name,
                "html": rich_html or html.escape(text),
                "text": edit_text or text,
                "plainText": text,
            })
        elif isinstance(child, CT_Tbl):
            t = Table(child, doc)
            cur_t_idx = table_idx
            table_idx += 1
            tbl_data = _extract_docx_table(t)
            blocks.append({
                "type": "table",
                "tableIdx": cur_t_idx,
                **tbl_data,
            })

    return {
        "kind": "docx",
        "editable": True,
        "paraCount": non_empty_paras,
        "tableCount": table_idx,
        "imageCount": image_count,
        "outline": outline,
        "blocks": blocks,
    }


def save_docx_edits(
    file_path: Path,
    edits: list[dict[str, Any]],
    expected_mtime_ns: int | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Save Word paragraph (preserving <b> runs and font style) and table cell edits."""
    import docx

    verify_expected_mtime(file_path, expected_mtime_ns, force=force)
    doc = docx.Document(str(file_path))
    for item in edits:
        target_type = item.get("targetType")
        val = str(item.get("value", ""))
        if target_type == "paragraph":
            p_idx = int(item["paraIdx"])
            if 0 <= p_idx < len(doc.paragraphs):
                _write_docx_paragraph_with_bold(doc.paragraphs[p_idx], val)
        elif target_type == "tableCell":
            t_idx = int(item["tableIdx"])
            r_idx = int(item["rowIdx"])
            c_idx = int(item["colIdx"])
            if 0 <= t_idx < len(doc.tables):
                tbl = doc.tables[t_idx]
                if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                    cell = tbl.rows[r_idx].cells[c_idx]
                    lines = val.split("\n")
                    if cell.paragraphs:
                        _write_docx_paragraph_with_bold(cell.paragraphs[0], lines[0])
                        for idx, extra_p in enumerate(cell.paragraphs[1:], start=1):
                            if idx < len(lines):
                                _write_docx_paragraph_with_bold(extra_p, lines[idx])
                            else:
                                _write_docx_paragraph_with_bold(extra_p, "")
                        for extra_line in lines[len(cell.paragraphs):]:
                            new_p = cell.add_paragraph()
                            _write_docx_paragraph_with_bold(new_p, extra_line)
                    else:
                        cell.text = val
    doc.save(str(file_path))
    return {
        "saved": len(edits),
        "mtimeNs": file_mtime_ns(file_path),
        "mtimeStr": format_mtime(file_path.stat().st_mtime),
    }


# ---------------------------------------------------------------------------
# 3. PowerPoint (.pptx)
# ---------------------------------------------------------------------------
def _iter_pptx_shapes(shapes: Any, prefix: tuple[int, ...] = ()) -> Iterator[tuple[str, Any]]:
    """Yield (dot_separated_shape_path, shape), descending into GroupShapes."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for idx, shape in enumerate(shapes):
        cur_path = prefix + (idx,)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_pptx_shapes(shape.shapes, cur_path)
        else:
            yield ".".join(str(i) for i in cur_path), shape


def _resolve_pptx_shape(slide: Any, shape_path: str) -> Any | None:
    """Resolve a dot-separated shape path (or legacy integer shapeIdx) to a shape."""
    parts = [int(p) for p in str(shape_path).split(".") if p.strip().isdigit()]
    if not parts:
        return None
    container = slide.shapes
    current = None
    for idx in parts:
        if idx < 0 or idx >= len(container):
            return None
        current = container[idx]
        if hasattr(current, "shapes"):
            container = current.shapes
    return current


def _capture_pptx_para_style(p: Any) -> dict[str, Any]:
    style: dict[str, Any] = {
        "level": p.level,
        "alignment": p.alignment,
        "font_name": None,
        "font_size": None,
        "font_bold": None,
        "font_italic": None,
        "font_color_rgb": None,
    }
    if p.runs:
        r0 = p.runs[0]
        style["font_name"] = r0.font.name
        style["font_size"] = r0.font.size
        style["font_bold"] = r0.font.bold
        style["font_italic"] = r0.font.italic
        try:
            if r0.font.color and r0.font.color.type == 1:
                style["font_color_rgb"] = r0.font.color.rgb
        except Exception:
            pass
    return style


def _update_pptx_text_frame(tf: Any, new_text: str) -> None:
    """Update text frame preserving per-paragraph font styles."""
    lines = new_text.split("\n")
    if not tf.paragraphs:
        tf.text = new_text
        return
    saved_styles = [_capture_pptx_para_style(p) for p in tf.paragraphs]
    tf.clear()
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        st = saved_styles[min(idx, len(saved_styles) - 1)]
        if st["level"] is not None:
            p.level = st["level"]
        if st["alignment"] is not None:
            p.alignment = st["alignment"]
        run = p.add_run()
        run.text = line
        if st["font_name"]:
            run.font.name = st["font_name"]
        if st["font_size"]:
            run.font.size = st["font_size"]
        if st["font_bold"] is not None:
            run.font.bold = st["font_bold"]
        if st["font_italic"] is not None:
            run.font.italic = st["font_italic"]
        if st["font_color_rgb"] is not None:
            run.font.color.rgb = st["font_color_rgb"]


def parse_pptx_file(file_path: Path) -> dict[str, Any]:
    """Parse PowerPoint (.pptx) slides including grouped shapes, tables, images, and notes."""
    import pptx
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = pptx.Presentation(str(file_path))
    slides_data: list[dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides):
        items: list[dict[str, Any]] = []
        title_shape = None
        try:
            title_shape = slide.shapes.title
        except Exception:
            pass
        for sh_path, shape in _iter_pptx_shapes(slide.shapes):
            is_title = title_shape is not None and shape == title_shape
            if getattr(shape, "has_table", False):
                tbl = shape.table
                rows = [[c.text.strip() for c in r.cells] for r in tbl.rows]
                items.append({
                    "type": "table",
                    "shapePath": sh_path,
                    "name": shape.name or f"表格 {sh_path}",
                    "rows": rows,
                })
            elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    img = shape.image
                    if img.content_type in EMBEDDABLE_IMAGE_MIMES and len(img.blob) <= MAX_INLINE_IMAGE_BYTES:
                        b64 = base64.b64encode(img.blob).decode("ascii")
                        items.append({
                            "type": "image",
                            "shapePath": sh_path,
                            "name": shape.name or f"图片 {sh_path}",
                            "src": f"data:{img.content_type};base64,{b64}",
                        })
                except Exception:
                    pass
            elif getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text
                if not txt.strip() and not is_title:
                    continue
                items.append({
                    "type": "text",
                    "shapePath": sh_path,
                    "isTitle": is_title,
                    "name": "幻灯片标题" if is_title else (shape.name or f"文本框 {sh_path}"),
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


def save_pptx_edits(
    file_path: Path,
    edits: list[dict[str, Any]],
    expected_mtime_ns: int | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Save PowerPoint text box, grouped shape, table cell, and speaker notes edits."""
    import pptx

    verify_expected_mtime(file_path, expected_mtime_ns, force=force)
    prs = pptx.Presentation(str(file_path))
    for item in edits:
        s_idx = int(item["slideIdx"])
        if not (0 <= s_idx < len(prs.slides)):
            continue
        slide = prs.slides[s_idx]
        target_type = item.get("targetType")
        val = str(item.get("value", ""))
        shape_ref = item.get("shapePath", item.get("shapeIdx", ""))
        if target_type == "shapeText":
            shape = _resolve_pptx_shape(slide, str(shape_ref))
            if shape is not None and getattr(shape, "has_text_frame", False):
                _update_pptx_text_frame(shape.text_frame, val)
        elif target_type == "tableCell":
            shape = _resolve_pptx_shape(slide, str(shape_ref))
            r_idx = int(item["rowIdx"])
            c_idx = int(item["colIdx"])
            if shape is not None and getattr(shape, "has_table", False):
                tbl = shape.table
                if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                    _update_pptx_text_frame(tbl.rows[r_idx].cells[c_idx].text_frame, val)
        elif target_type == "notes":
            slide.notes_slide.notes_text_frame.text = val
    prs.save(str(file_path))
    return {
        "saved": len(edits),
        "mtimeNs": file_mtime_ns(file_path),
        "mtimeStr": format_mtime(file_path.stat().st_mtime),
    }


# ---------------------------------------------------------------------------
# 4. Markdown (.md) & Plain Text (.txt)
# ---------------------------------------------------------------------------
def parse_text_file(file_path: Path) -> dict[str, Any]:
    """Read Markdown or plain text file preserving original encoding."""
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


def save_text_file(
    file_path: Path,
    content: str,
    encoding: str = "utf-8",
    expected_mtime_ns: int | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Write Markdown or plain text file with mtime conflict guard."""
    verify_expected_mtime(file_path, expected_mtime_ns, force=force)
    enc = encoding if encoding in ("utf-8-sig", "utf-8", "gb18030", "gbk") else "utf-8"
    file_path.write_text(content, encoding=enc)
    return {
        "saved": 1,
        "mtimeNs": file_mtime_ns(file_path),
        "mtimeStr": format_mtime(file_path.stat().st_mtime),
    }


# ---------------------------------------------------------------------------
# 5. Unified Dispatcher
# ---------------------------------------------------------------------------
def parse_document(file_path: Path, max_rows: int = 2000) -> dict[str, Any]:
    """Parse any supported document and attach common file metadata."""
    stat = file_path.stat()
    ext = file_path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        result = parse_xlsx(file_path, max_rows=max_rows)
    elif ext == ".csv":
        result = parse_delimited(file_path, delimiter=",", max_rows=max_rows)
    elif ext == ".tsv":
        result = parse_delimited(file_path, delimiter="\t", max_rows=max_rows)
    elif ext == ".docx":
        result = parse_docx_file(file_path)
    elif ext == ".pptx":
        result = parse_pptx_file(file_path)
    elif ext in SUPPORTED_IMAGE_MIME:
        result = {"kind": "image", "editable": False}
    elif ext in SUPPORTED_TEXT_EXTS:
        result = parse_text_file(file_path)
    else:
        raise ValueError(f"暂不支持该文件扩展名: {ext}")

    result.update({
        "fileName": file_path.name,
        "filePath": str(file_path),
        "ext": ext,
        "fileSizeStr": format_file_size(stat.st_size),
        "mtimeNs": int(stat.st_mtime_ns),
        "mtimeStr": format_mtime(stat.st_mtime),
    })
    return result


def save_document(file_path: Path, payload: dict[str, Any]) -> dict[str, Any]:
    """Save edits back to disk based on document kind with mtime conflict check."""
    kind = payload.get("kind", "")
    if file_path.suffix.lower() in SUPPORTED_IMAGE_MIME:
        raise ValueError("图片标注只保存在草稿中")
    expected_mtime = payload.get("mtimeNs")
    force = bool(payload.get("force", False))
    if kind == "spreadsheet":
        return save_spreadsheet_edits(
            file_path,
            payload.get("edits") or [],
            payload.get("addedRows") or [],
            payload.get("deletedRows") or [],
            expected_mtime_ns=expected_mtime,
            force=force,
        )
    if kind == "docx":
        return save_docx_edits(
            file_path,
            payload.get("edits") or [],
            expected_mtime_ns=expected_mtime,
            force=force,
        )
    if kind == "pptx":
        return save_pptx_edits(
            file_path,
            payload.get("edits") or [],
            expected_mtime_ns=expected_mtime,
            force=force,
        )
    if kind in ("markdown", "text"):
        return save_text_file(
            file_path,
            payload.get("content", ""),
            payload.get("encoding", "utf-8"),
            expected_mtime_ns=expected_mtime,
            force=force,
        )
    raise ValueError(f"未知文件类型: {kind}")
