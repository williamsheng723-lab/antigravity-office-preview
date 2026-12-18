"""Install or undo only the office-preview click adapter in local Obsidian Prism."""
from __future__ import annotations

import argparse
from contextlib import contextmanager
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile

ROOT = Path(__file__).resolve().parent
PRISM = Path.home() / ".gemini/config/plugins/obsidian-prism"
BACKUPS = Path.home() / ".gemini/antigravity/sidecar_data/office-preview/data/backups"
BEGIN = "/* office-preview:chat-start */"
END = "/* office-preview:chat-end */"
ENTRY = "function onDocClickCapture(ev) {"
HOOK = "if (isDead() || !t?.closest) return;"
CALL = "if (officePreviewClick(ev, readReactFiber)) return;"
CLEANUP = "win?.removeEventListener?.('message', officeEditState); /* office-preview:off */"


def adapt(source: str, script: str, remove: bool) -> str:
    newline = "\r\n" if "\r\n" in source else "\n"
    source = source.replace(newline + CLEANUP, "", 1)
    if BEGIN in source or END in source or CALL in source:
        if any(source.count(token) != 1 for token in (BEGIN, END, CALL)):
            raise ValueError("检测到手动修改的适配代码，保留原样")
        source = re.sub(re.escape(BEGIN) + r".*?" + re.escape(END + newline), "", source, count=1, flags=re.S)
        source = source.replace(newline + CALL, "", 1)
        if any(token in source for token in (BEGIN, END, CALL)):
            raise ValueError("无法安全分离旧版适配代码")
    if remove:
        return source
    if source.count(ENTRY) != 1 or "function readReactFiber(el)" not in source:
        raise ValueError("此版 Prism 缺少兼容的点击入口，保留原样")
    head, tail = source.split(ENTRY)
    if tail[:240].count(HOOK) != 1:
        raise ValueError("Prism 点击事件结构已变化，保留原样")
    if tail.count("function destroy() {") != 1 or "function querySidecarIframes()" not in source:
        raise ValueError("Prism 生命周期已变化，保留原样")
    tail = tail.replace("function destroy() {", "function destroy() {" + newline + CLEANUP, 1)
    block = newline.join((BEGIN, newline.join(script.strip().splitlines()), END, ""))
    return head + block + ENTRY + tail.replace(HOOK, HOOK + newline + CALL, 1)


@contextmanager
def integration_lock():
    """Serialize the local install/remove commands and the running sidecar."""
    directory = BACKUPS.parent
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / "chat-preview.lock").open("a+b") as handle:
        handle.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield  # Closing the handle releases the lock even on errors.


def auto_flag() -> Path:
    return BACKUPS.parent / "chat-preview.enabled"


def auto_enabled() -> bool:
    flag = auto_flag()
    return flag.is_file() and not flag.is_symlink() and flag.read_bytes() == b"enabled\n"


def atomic_write(target: Path, content: bytes, original: bytes | None = None) -> None:
    with tempfile.NamedTemporaryFile(dir=target.parent, delete=False, suffix=".tmp") as tmp:
        tmp.write(content)
    temp = Path(tmp.name)
    try:
        if original is not None:
            shutil.copymode(target, temp)
            if target.is_symlink() or target.read_bytes() != original:
                raise RuntimeError("Prism 在安装过程中发生变化，请重试")
        os.replace(temp, target)
    finally:
        temp.unlink(missing_ok=True)


def apply_adapter(action: str, *, automatic: bool = False, verify=None) -> bool:
    """Return whether the workbench file differs (status) or was replaced."""
    target = PRISM / "host-workbench-enhancer.js"
    if (not target.is_file() or target.is_symlink() or PRISM.is_symlink()
            or target.resolve() != PRISM.parent.resolve() / PRISM.name / target.name):
        raise ValueError("未找到本机 Obsidian Prism 工作台模块")
    plugin = json.loads((PRISM / "plugin.json").read_text("utf-8-sig"))
    if not isinstance(plugin, dict) or plugin.get("name") != "obsidian-prism":
        raise ValueError("插件名称不匹配")
    before = target.read_bytes()
    script = (ROOT / "chat-open.js").read_text("utf-8")
    source = before.decode("utf-8")
    after = adapt(source, script, action == "remove").encode("utf-8")
    if action == "status":
        return before != after
    if before == after:
        return False
    if automatic and any(mark in source for mark in (BEGIN, END, CALL, CLEANUP, "officePreviewClick")):
        raise ValueError("适配代码有局部改动，保留现状")
    if not script.strip() or "function officePreviewClick(" not in script:
        raise ValueError("聊天适配文件不完整")
    node = shutil.which("node")
    if not node and os.name == "nt" and os.environ.get("ProgramFiles"):
        # The desktop sidecar can inherit a shorter PATH than the installer.
        node = str(Path(os.environ["ProgramFiles"]) / "nodejs/node.exe")
    if not node or not Path(node).is_file():
        raise FileNotFoundError("需要 Node.js 校验聊天适配")
    subprocess.run([node, "--check", "-"], input=after, check=True,
                   capture_output=True, timeout=10,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if action == "install":
        BACKUPS.mkdir(parents=True, exist_ok=True)
        backup = BACKUPS / ("prism-" + sha256(before).hexdigest()[:16] + ".js.bak")
        if not backup.exists():
            backup.write_bytes(before)
        if backup.read_bytes() != before:
            raise ValueError("原文件备份核对未通过")
    if verify is not None:
        verify()
    atomic_write(target, after, before)
    if target.read_bytes() != after:
        raise RuntimeError("写入后文件已发生变化")
    return True


def configure(action: str) -> None:
    if action == "status":
        print("更新后自动检查已开启" if auto_enabled() else "更新后自动检查已关闭")
        print("未启用或需要更新" if apply_adapter("status") else "已启用")
        return
    with integration_lock():
        if action in ("remove", "auto-off"):
            auto_flag().unlink(missing_ok=True)
            print("更新后自动检查已关闭")
            if action == "auto-off" or not (PRISM / "host-workbench-enhancer.js").exists():
                return
        changed = apply_adapter(action)
        if action == "install":
            if not auto_enabled():
                atomic_write(auto_flag(), b"enabled\n")
            print("聊天直达已安装，更新后自动检查已开启")
        else:
            print("已移除聊天点击适配" if changed else "无需修改")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["install", "remove", "status", "auto-off"])
    configure(parser.parse_args().action)
