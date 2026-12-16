"""Local, read-only print preview. Keep at most two rendered documents in RAM."""
from __future__ import annotations

from functools import lru_cache
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from xml.etree import ElementTree

from office_core import ConflictError

_lock = threading.Lock()  # serialize Office export and PDF rasterization


def _check_package(src: Path) -> None:
    if src.suffix.lower() not in {".pptx", ".docx"} or not src.is_file():
        raise ValueError("原貌预览仅支持本地 Word 和 PPT 文件")
    if str(src.absolute()).startswith("\\\\") or Path(str(src) + ":Zone.Identifier").exists():
        raise ValueError("网络来源文件请用内容视图查看")
    if src.stat().st_size > 100 * 1024**2:
        raise ValueError("原貌预览上限为 100 MB")
    with zipfile.ZipFile(src) as package:
        if sum(i.file_size for i in package.infolist()) > 512 * 1024**2:
            raise ValueError("文件展开后过大，请使用内容视图")
        for name in package.namelist():
            part = name.lower()
            if part.endswith("vbaproject.bin") or "/activex/" in part:
                raise ValueError("含宏或 ActiveX 的文件请使用内容视图")
            if part.endswith(".rels"):
                for rel in ElementTree.fromstring(package.read(name)):
                    if rel.get("TargetMode") == "External" and not rel.get("Type", "").endswith("/hyperlink"):
                        raise ValueError("含外部资源的文件请使用内容视图")


def _export(src: Path, target: Path) -> None:
    import win32com.client

    word = src.suffix.lower() == ".docx"
    app = win32com.client.DispatchEx("Word.Application" if word else "PowerPoint.Application")
    document = None
    try:
        if word:
            app.DisplayAlerts = 0
            app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            document = app.Documents.Open(str(src), ReadOnly=True, AddToRecentFiles=False,
                                          Visible=False, ConfirmConversions=False, NoEncodingDialog=True)
            document.ExportAsFixedFormat(str(target), 17, OpenAfterExport=False)
        else:
            # PowerPoint can be shared with the desktop. Never quit it or change user preferences.
            document = app.Presentations.Open(str(src), ReadOnly=True, Untitled=True, WithWindow=False)
            document.SaveAs(str(target), 32)  # ppSaveAsPDF
    finally:
        try:
            if document is not None:
                if word:
                    document.Close(False)
                else:
                    document.Close()
        finally:
            if word:
                app.Quit(False)


@lru_cache(maxsize=2)
def _pdf(src: Path, version: str) -> bytes:
    _check_package(src)
    with tempfile.TemporaryDirectory(prefix="office-preview-") as directory:
        local = Path(directory) / ("source" + src.suffix.lower())
        target = local.with_suffix(".pdf")
        shutil.copyfile(src, local)
        if str(src.stat().st_mtime_ns) != version:
            raise ConflictError("文档已更新，请刷新后重试")
        # Isolate COM and bound the request time in case Office shows a modal dialog.
        try:
            subprocess.run([sys.executable, "-X", "utf8", __file__, str(local), str(target)],
                           check=True, timeout=60, capture_output=True,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except (subprocess.CalledProcessError, subprocess.TimeoutExpired) as error:
            raise ValueError("本机 Office 未完成转换，请检查 Office 是否可用，或切换到内容视图") from error
        if target.stat().st_size > 120 * 1024**2:
            raise ValueError("预览体积过大，请使用内容视图")
        return target.read_bytes()


def page_preview(src: Path, version: str, page: int, width: int) -> dict | bytes:
    try:
        import pymupdf
    except ImportError as exc:
        raise ValueError("原貌视图需要本机 PyMuPDF，请使用内容视图") from exc
    if str(src.stat().st_mtime_ns) != version:
        raise ConflictError("文档已更新，请先刷新")
    with _lock, pymupdf.open(stream=_pdf(src, version), filetype="pdf") as pdf:
        if not page:
            return {"pages": [{"width": p.rect.width, "height": p.rect.height} for p in pdf]}
        if not 1 <= page <= len(pdf):
            raise ValueError("页码超出范围")
        p = pdf[page - 1]
        if width == 0:
            return {"lines": [
                [round(x0 / p.rect.width, 5), round(y0 / p.rect.height, 5),
                 round((x1 - x0) / p.rect.width, 5), round((y1 - y0) / p.rect.height, 5),
                 text.strip()[:500]]
                for x0, y0, x1, y1, text, *_ in p.get_text("blocks") if text.strip()
            ]}
        scale = min(max(640, min(width, 3000)) / p.rect.width, 4200 / p.rect.height)
        return p.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False).tobytes("png")


if __name__ == "__main__":
    _export(Path(sys.argv[1]), Path(sys.argv[2]))
