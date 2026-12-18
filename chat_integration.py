"""Install or undo only the office-preview click adapter in local Obsidian Prism."""
from __future__ import annotations

import argparse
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


def configure(action: str) -> None:
    target = PRISM / "host-workbench-enhancer.js"
    if not target.is_file() or target.is_symlink() or PRISM.is_symlink():
        raise ValueError("未找到本机 Obsidian Prism 工作台模块")
    plugin = json.loads((PRISM / "plugin.json").read_text("utf-8-sig"))
    if plugin["name"] != "obsidian-prism":
        raise ValueError("插件名称不匹配")
    before = target.read_bytes()
    script = (ROOT / "chat-open.js").read_text("utf-8")
    after = adapt(before.decode("utf-8"), script, action == "remove").encode("utf-8")
    if action == "status":
        print("已启用" if before == after else "未启用或需要更新")
        return
    if before == after:
        print("无需修改")
        return
    subprocess.run(["node", "--check", "-"], input=after, check=True)
    if action == "install":
        BACKUPS.mkdir(parents=True, exist_ok=True)
        backup = BACKUPS / ("prism-" + sha256(before).hexdigest()[:16] + ".js.bak")
        if not backup.exists():
            backup.write_bytes(before)
        if backup.read_bytes() != before:
            raise ValueError("原文件备份核对未通过")
    with tempfile.NamedTemporaryFile(dir=PRISM, delete=False, suffix=".tmp") as tmp:
        tmp.write(after)
    temp = Path(tmp.name)
    try:
        shutil.copymode(target, temp)
        if target.read_bytes() != before:
            raise RuntimeError("Prism 在安装过程中发生变化，请重试")
        os.replace(temp, target)
    finally:
        temp.unlink(missing_ok=True)
    print("已更新 Prism 聊天点击处理" if action == "install" else "已移除聊天点击适配")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["install", "remove", "status"])
    configure(parser.parse_args().action)
