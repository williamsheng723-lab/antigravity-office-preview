"""Maintain the opt-in local chat adapter within the lifetime of office-preview."""
from __future__ import annotations

from datetime import datetime
import json
import os
from pathlib import Path
import subprocess
import threading
import time

import chat_integration as chat


APP = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData/Local")) / "Programs/antigravity/Antigravity.exe"
POLL_SECONDS = 10
SETTLE_SECONDS = 4


def _status_file() -> Path:
    return chat.BACKUPS.parent / "chat-preview-status.json"


def read_status() -> dict:
    try:
        if not chat.auto_enabled():
            return {"state": "off", "message": "更新后自动检查已关闭"}
        data = json.loads(_status_file().read_text("utf-8"))
        if isinstance(data, dict) and isinstance(data.get("message"), str):
            return data
    except (OSError, ValueError):
        pass
    return {"state": "waiting", "message": "等待检查聊天直达"}


def _version() -> str:
    try:
        import win32api
        info = win32api.GetFileVersionInfo(str(APP), "\\")
        ms, ls = info["FileVersionMS"], info["FileVersionLS"]
        return f"{ms >> 16}.{ms & 65535}.{ls >> 16}"
    except Exception:
        return ""  # The file signature below works without Windows version resources.


def _signature(path: Path):
    try:
        st = path.stat()
        return (st.st_ino, st.st_size, st.st_mtime_ns, st.st_ctime_ns)
    except FileNotFoundError:
        return None


def _snapshot() -> tuple:
    p = chat.PRISM
    return tuple(_signature(file) for file in (
        APP, APP.parent / "resources/app.asar", p / "plugin.json", p / "package.json",
        p / "host-workbench-enhancer.js", p / "config.json", p.parent.parent / "config.json",
        chat.ROOT / "chat-open.js", chat.auto_flag(),
    ))


def _json(path: Path) -> dict:
    data = json.loads(path.read_text("utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("配置正在更新")
    return data


def _disabled() -> bool:
    # Never toggle settings, install a missing plugin or re-enable a disabled one.
    config = chat.PRISM.parent.parent / "config.json"
    if config.is_file():
        settings = _json(config)
        for section, name in (("plugins", "obsidian-prism"), ("sidecars", "office-preview")):
            item = settings.get(section, {}).get(name, {})
            if item is False or (isinstance(item, dict) and item.get("enabled") is False):
                return True
    prism_config = chat.PRISM / "config.json"
    return prism_config.is_file() and _json(prism_config).get("workbenchEnhancer") in ("off", False)


def _request_reload() -> bool:
    """Prism's packaged daemon monitors package.json mtime as part of its core signature."""
    p = chat.PRISM
    package = p / "package.json"
    monitor = p / "src/daemon/update-storage-subsystem.mjs"
    if ((p / ".git").exists() or package.is_symlink() or not monitor.is_file()
            or not package.is_file() or _json(package).get("name") != "obsidian-prism"):
        return False
    code = monitor.read_text("utf-8")
    if not all(s in code for s in ("computeCoreEsmSignature", "record('package.json'", "st.mtimeMs",
                                    "checkDiskCoreDriftAndRestart")):
        return False
    os.utime(package, ns=(package.stat().st_atime_ns, time.time_ns()))
    return True


class ChatWatch:
    """Check on startup and after stable file changes. No process or task survives the sidecar."""

    def __init__(self):
        self.observed = None
        self.due = 0.0
        self.failures = 0
        self.last_restored = ""
        self.previous = None

    def _report(self, state: str, message: str, version: str = "") -> None:
        if not self.last_restored:
            self.last_restored = read_status().get("lastRestoredAt", "")
        now = datetime.now().astimezone().isoformat(timespec="seconds")
        if state == "restored":
            self.last_restored = now
        data = dict(state=state, message=message, checkedAt=now, lastRestoredAt=self.last_restored,
                    antigravity=_version(), prism=version)
        if state not in ("ready", "restored") and self.previous == (state, message, version):
            return
        chat.atomic_write(_status_file(), json.dumps(data, ensure_ascii=False).encode("utf-8"))
        self.previous = (state, message, version)
        print(f"[office-preview] chat-preview {state}: {message}", flush=True)

    def _check(self, snapshot: tuple) -> None:
        if _disabled():
            self._report("paused", "插件或工作台增强已停用，暂停恢复")
            return
        p = chat.PRISM
        if not all((p / name).is_file() for name in ("plugin.json", "package.json", "host-workbench-enhancer.js")):
            self._report("waiting", "等待 Prism 安装或更新完成")
            return
        plugin = _json(p / "plugin.json")
        version = str(plugin.get("version", ""))
        info = _json(p / "package.json")
        if info.get("name") != "obsidian-prism" or not version or version != info.get("version"):
            self._report("waiting", "Prism 版本尚未同步，暂不写入", version)
            return

        def verify():
            if not chat.auto_enabled() or _snapshot() != snapshot:
                raise RuntimeError("文件仍在更新")

        try:
            verify()
            changed = chat.apply_adapter("install", automatic=True, verify=verify)
        except (ValueError, subprocess.CalledProcessError):
            self._report("incompatible", "Prism 接口、语法或适配内容不匹配，已保留原文件", version)
            return
        if not changed:
            self._report("ready", "聊天直达适配完整", version)
            return
        try:
            requested = _request_reload()
        except (OSError, ValueError):
            requested = False
        self._report("restored", "已恢复聊天直达，等待 Prism 自动重载" if requested
                     else "已恢复聊天直达，下次加载 Prism 时生效", version)

    def tick(self, now: float) -> None:
        if not chat.auto_enabled():
            self.observed = None
            self.previous = None
            return
        current = _snapshot()
        if current != self.observed:
            self.observed = current
            self.due = now + SETTLE_SECONDS
            self.failures = 0
            return
        if now < self.due:
            return
        with chat.integration_lock():
            if not chat.auto_enabled() or current != _snapshot():
                return
            try:
                self._check(current)
                self.due = float("inf")
            except (OSError, RuntimeError, subprocess.TimeoutExpired, ValueError, TypeError, AttributeError):
                self.failures = min(self.failures + 1, 5)
                self.due = now + min(300, POLL_SECONDS * 2 ** (self.failures - 1))
                self._report("retry", "暂时无法检查或写入，稍后自动重试")

    def run(self, stop: threading.Event) -> None:
        while not stop.is_set():
            try:
                self.tick(time.monotonic())
            except Exception as exc:
                # A busy installer, locked state file or unavailable folder must not stop previews.
                print(f"[office-preview] chat-preview retry: {type(exc).__name__}", flush=True)
            stop.wait(min(POLL_SECONDS, max(SETTLE_SECONDS, self.due - time.monotonic()))
                      if self.observed else POLL_SECONDS)


def start_monitor() -> threading.Event:
    stop = threading.Event()
    threading.Thread(target=ChatWatch().run, args=(stop,), daemon=True, name="chat-preview-check").start()
    return stop
