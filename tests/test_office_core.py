# -*- coding: utf-8 -*-
"""Automated test suite for office_core and PreviewHandler HTTP endpoints."""

from __future__ import annotations

import io
import json
from http.server import ThreadingHTTPServer
from pathlib import Path
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

import docx
from docx.shared import Pt
import openpyxl
from PIL import Image
import pptx
from pptx.util import Inches, Pt as PptPt
import pytest

from office_core import (
    ConflictError,
    is_token_authorized,
    normalize_file_path,
    parse_document,
    resolve_local_image,
    save_document,
)
from server import PreviewHandler


def _make_png_bytes() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (2, 2), (255, 0, 0)).save(buf, format="PNG")
    return buf.getvalue()


PNG_1X1 = _make_png_bytes()


def test_security_and_path_helpers(tmp_path: Path) -> None:
    assert normalize_file_path("file:///C:/Users/Test/%E6%96%87%E6%A1%A3.docx") == Path(
        r"C:\Users\Test\文档.docx"
    )
    assert is_token_authorized("", "", "") is True
    assert is_token_authorized("secret123", "", "") is False
    assert is_token_authorized("secret123", "secret123", "") is True
    assert is_token_authorized("secret123", "", "secret123") is True
    assert is_token_authorized("secret123", "wrong", "") is False

    doc = tmp_path / "report.md"
    doc.write_text("# hi", encoding="utf-8")
    img = tmp_path / "chart.png"
    img.write_bytes(PNG_1X1)
    secret = tmp_path / "secret.py"
    secret.write_text("x = 1", encoding="utf-8")

    assert resolve_local_image(doc, "chart.png") == img.resolve()
    assert resolve_local_image(doc, "https://example.com/a.png") is None
    assert resolve_local_image(doc, "secret.py") is None


def test_xlsx_merges_formulas_codes_and_row_delete_edits(tmp_path: Path) -> None:
    fp = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.merge_cells("A1:B1")
    ws["A1"] = "汇总表"
    ws["A2"] = "000652"
    ws["B2"] = 100
    ws["A3"] = "删除行"
    ws["B3"] = 200
    ws["A4"] = "保留编辑行"
    ws["B4"] = "=B2*2"
    wb.save(fp)
    wb.close()

    parsed = parse_document(fp)
    sheet = parsed["sheets"][0]
    assert sheet["merges"] == [{"sr": 1, "sc": 1, "er": 1, "ec": 2}]
    assert sheet["formulas"]["4:2"] == "=B2*2"
    assert sheet["rows"][3][1] == "=B2*2"

    # Delete original row 3, then edit surviving row 3 (originally row 4), and add a row
    save_document(
        fp,
        {
            "kind": "spreadsheet",
            "mtimeNs": parsed["mtimeNs"],
            "deletedRows": [{"sheet": "Data", "row": 3}],
            "edits": [
                {"sheet": "Data", "row": 2, "col": 1, "value": "000652"},
                {"sheet": "Data", "row": 3, "col": 2, "value": "350.5"},
            ],
            "addedRows": [{"sheet": "Data", "cells": ["002028", "42"]}],
        },
    )

    wb2 = openpyxl.load_workbook(fp, data_only=False)
    ws2 = wb2["Data"]
    assert ws2["A2"].value == "000652"
    assert isinstance(ws2["A2"].value, str)
    assert ws2["A3"].value == "保留编辑行"
    assert ws2["B3"].value == 350.5
    assert ws2["A4"].value == "002028"
    assert isinstance(ws2["A4"].value, str)
    assert ws2["B4"].value == 42
    wb2.close()


def test_docx_rich_bold_images_outline_and_merged_tables(tmp_path: Path) -> None:
    img_path = tmp_path / "plot.png"
    img_path.write_bytes(PNG_1X1)

    fp = tmp_path / "report.docx"
    doc = docx.Document()
    doc.add_heading("第一章 行业概览", level=1)

    p = doc.add_paragraph()
    r1 = p.add_run("核心结论：")
    r1.font.name = "楷体"
    r1.font.size = Pt(12)
    r1.bold = False
    r2 = p.add_run("流动性明显改善")
    r2.font.name = "楷体"
    r2.font.size = Pt(12)
    r2.bold = True

    pic_p = doc.add_paragraph()
    pic_p.add_run().add_picture(str(img_path), width=docx.shared.Inches(2))

    tbl = doc.add_table(rows=3, cols=2)
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    tbl.cell(0, 0).text = "合并表头"
    tbl.cell(1, 0).merge(tbl.cell(2, 0))
    tbl.cell(1, 0).text = "纵向合并"
    tbl.cell(1, 1).text = "数值1"
    tbl.cell(2, 1).text = "数值2"
    doc.save(fp)

    parsed = parse_document(fp)
    assert parsed["imageCount"] == 1
    assert len(parsed["outline"]) == 1
    assert parsed["outline"][0]["text"] == "第一章 行业概览"

    para_block = [b for b in parsed["blocks"] if b["type"] == "paragraph" and "核心结论" in b["text"]][0]
    assert para_block["text"] == "核心结论：<b>流动性明显改善</b>"
    assert "<b>流动性明显改善</b>" in para_block["html"]

    tbl_block = [b for b in parsed["blocks"] if b["type"] == "table"][0]
    assert tbl_block["mergedRows"][0][0]["colspan"] == 2
    assert tbl_block["mergedRows"][1][0]["rowspan"] == 2
    assert len(tbl_block["mergedRows"][2]) == 1  # Vertically covered col 0 omitted

    save_document(
        fp,
        {
            "kind": "docx",
            "mtimeNs": parsed["mtimeNs"],
            "edits": [
                {
                    "targetType": "paragraph",
                    "paraIdx": para_block["paraIdx"],
                    "value": "更新结论：<b>现金流承压</b>需观察",
                },
                {
                    "targetType": "tableCell",
                    "tableIdx": 0,
                    "rowIdx": 1,
                    "colIdx": 1,
                    "value": "<b>99.5</b>",
                },
            ],
        },
    )

    doc2 = docx.Document(fp)
    edited_p = doc2.paragraphs[para_block["paraIdx"]]
    assert [(r.text, bool(r.bold), r.font.size) for r in edited_p.runs] == [
        ("更新结论：", False, Pt(12)),
        ("现金流承压", True, Pt(12)),
        ("需观察", False, Pt(12)),
    ]
    assert doc2.tables[0].cell(1, 1).paragraphs[0].runs[0].bold is True
    assert doc2.tables[0].cell(1, 1).text == "99.5"


def test_pptx_group_shape_images_and_per_para_styles(tmp_path: Path) -> None:
    img_path = tmp_path / "slide_img.png"
    img_path.write_bytes(PNG_1X1)

    fp = tmp_path / "deck.pptx"
    prs = pptx.Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    grp = slide.shapes.add_group_shape()
    tb = grp.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(2))
    p0 = tb.text_frame.paragraphs[0]
    r0 = p0.add_run()
    r0.text = "标题行"
    r0.font.size = PptPt(24)
    r0.font.bold = True

    p1 = tb.text_frame.add_paragraph()
    r1 = p1.add_run()
    r1.text = "正文行"
    r1.font.size = PptPt(12)
    r1.font.bold = False

    slide.shapes.add_picture(str(img_path), Inches(1), Inches(3))
    prs.save(fp)

    parsed = parse_document(fp)
    items = parsed["slides"][0]["items"]
    text_item = [it for it in items if it["type"] == "text"][0]
    assert "." in text_item["shapePath"]
    assert any(it["type"] == "image" for it in items)

    save_document(
        fp,
        {
            "kind": "pptx",
            "mtimeNs": parsed["mtimeNs"],
            "edits": [
                {
                    "targetType": "shapeText",
                    "slideIdx": 0,
                    "shapePath": text_item["shapePath"],
                    "value": "新标题\n新正文",
                }
            ],
        },
    )

    prs2 = pptx.Presentation(fp)
    grp2 = prs2.slides[0].shapes[0]
    tb2 = grp2.shapes[0]
    assert tb2.text_frame.paragraphs[0].runs[0].font.size == PptPt(24)
    assert tb2.text_frame.paragraphs[0].runs[0].font.bold is True
    assert tb2.text_frame.paragraphs[1].runs[0].font.size == PptPt(12)
    assert tb2.text_frame.paragraphs[1].runs[0].font.bold is False


def test_mtime_conflict_and_http_handler(tmp_path: Path) -> None:
    md = tmp_path / "notes.md"
    md.write_text("# Initial", encoding="utf-8")
    img = tmp_path / "fig.png"
    img.write_bytes(PNG_1X1)

    parsed = parse_document(md)
    time.sleep(0.02)
    md.write_text("# External Edit", encoding="utf-8")

    with pytest.raises(ConflictError):
        save_document(
            md,
            {"kind": "markdown", "mtimeNs": parsed["mtimeNs"], "content": "# Mine"},
        )

    save_document(
        md,
        {"kind": "markdown", "mtimeNs": parsed["mtimeNs"], "content": "# Forced", "force": True},
    )
    assert md.read_text(encoding="utf-8") == "# Forced"

    # End-to-end HTTP server test with token enforcement
    PreviewHandler.token = "tok-xyz"
    srv = ThreadingHTTPServer(("127.0.0.1", 0), PreviewHandler)
    port = srv.server_port
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()
    try:
        with pytest.raises(urllib.error.HTTPError) as exc_info:
            urllib.request.urlopen(f"http://127.0.0.1:{port}/api/data?file={urllib.parse.quote(str(md))}")
        assert exc_info.value.code == 401

        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/data?file={urllib.parse.quote(str(md))}&token=tok-xyz"
        )
        with urllib.request.urlopen(req) as resp:
            assert resp.status == 200
            data = json.loads(resp.read().decode("utf-8"))
            assert data["content"] == "# Forced"

        asset_req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/local-asset?file={urllib.parse.quote(str(md))}&src=fig.png&token=tok-xyz"
        )
        with urllib.request.urlopen(asset_req) as resp:
            assert resp.status == 200
            assert resp.read() == PNG_1X1

        # HTTP POST /api/save: 409 on stale mtimeNs, 200 on current mtimeNs
        stale_body = json.dumps({"file": str(md), "kind": "markdown", "mtimeNs": 1, "content": "# Stale"}).encode("utf-8")
        stale_req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/save",
            data=stale_body,
            headers={"Content-Type": "application/json", "X-Sidecar-Token": "tok-xyz"},
            method="POST",
        )
        with pytest.raises(urllib.error.HTTPError) as conflict_exc:
            urllib.request.urlopen(stale_req)
        assert conflict_exc.value.code == 409

        ok_body = json.dumps(
            {"file": str(md), "kind": "markdown", "mtimeNs": data["mtimeNs"], "content": "# Saved via HTTP"}
        ).encode("utf-8")
        ok_req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/save",
            data=ok_body,
            headers={"Content-Type": "application/json", "X-Sidecar-Token": "tok-xyz"},
            method="POST",
        )
        with urllib.request.urlopen(ok_req) as save_resp:
            assert save_resp.status == 200
            assert json.loads(save_resp.read().decode("utf-8"))["ok"] is True
        assert md.read_text(encoding="utf-8") == "# Saved via HTTP"
    finally:
        srv.shutdown()
        srv.server_close()
        PreviewHandler.token = ""
