"""Update and recovery scenarios, isolated from the actual Prism installation."""
import json
import os
import time

import pytest

import chat_integration as chat
import chat_watch as watch


WORKBENCH = """function readReactFiber(el) {return el.fiber;}
function querySidecarIframes() {return [];}
function onDocClickCapture(ev) {
const t = ev.target;
if (isDead() || !t?.closest) return;
}
function destroy() {
}
"""
MODULE = "host-workbench-enhancer.js"


def release(prism, version, code=WORKBENCH):
    meta = json.dumps({"name": "obsidian-prism", "version": version})
    (prism / "plugin.json").write_text(meta, "utf-8")
    (prism / "package.json").write_text(meta, "utf-8")
    (prism / MODULE).write_bytes(code.encode())


@pytest.fixture
def prism(tmp_path, monkeypatch):
    plugin = tmp_path / "config/plugins/obsidian-prism"
    plugin.mkdir(parents=True)
    monkeypatch.setattr(chat, "PRISM", plugin)
    monkeypatch.setattr(chat, "BACKUPS", tmp_path / "local/backups")
    monkeypatch.setattr(watch, "APP", tmp_path / "Antigravity.exe")
    watch.APP.write_bytes(b"release A")
    monkeypatch.setattr(watch, "_version", lambda: watch.APP.read_text())
    release(plugin, "1.0")
    return plugin


def settle(task, t):
    task.tick(t)
    task.tick(t + watch.SETTLE_SECONDS)


def test_disabled_by_default_and_remove_survives_restart(prism):
    task = watch.ChatWatch()
    settle(task, 0)
    assert not chat.auto_enabled()
    assert (prism / MODULE).read_bytes() == WORKBENCH.encode()
    chat.configure("install")
    assert chat.auto_enabled()
    settle(task, 10)
    assert watch.read_status()["state"] == "ready"
    chat.configure("auto-off")
    assert chat.BEGIN in (prism / MODULE).read_text()
    release(prism, "1.1")
    settle(task, 20)
    assert (prism / MODULE).read_bytes() == WORKBENCH.encode()
    chat.configure("install")
    chat.configure("remove")
    settle(watch.ChatWatch(), 30)
    assert watch.read_status()["state"] == "off"
    assert (prism / MODULE).read_bytes() == WORKBENCH.encode()


def test_app_upgrade_checks_healthy_copy_without_rewriting(prism, monkeypatch):
    chat.configure("install")
    before = watch._signature(prism / MODULE)
    monkeypatch.setattr(watch, "_request_reload", lambda: pytest.fail("unexpected reload"))
    task = watch.ChatWatch()
    settle(task, 0)
    assert watch.read_status()["antigravity"] == "release A"
    initial = watch._signature(watch._status_file())
    task.tick(75)
    assert watch._signature(watch._status_file()) == initial
    watch.APP.write_bytes(b"release B with update")
    settle(task, 100)
    assert watch.read_status()["antigravity"] == "release B with update"
    assert watch._signature(prism / MODULE) == before


def test_repair_runs_once_only_after_a_stable_upgrade(prism, monkeypatch):
    chat.configure("install")
    calls = []
    monkeypatch.setattr(watch, "_request_reload", lambda: calls.append(True) or True)
    task = watch.ChatWatch()
    settle(task, 0)
    release(prism, "1.1", "// half-updated\n")
    task.tick(10)
    original = "// new upstream toolbar\r\n" + WORKBENCH.replace("\n", "\r\n")
    (prism / MODULE).write_bytes(original.encode())
    task.tick(14)
    assert (prism / MODULE).read_bytes() == original.encode()
    task.tick(18)
    assert watch.read_status()["state"] == "restored"
    assert watch.read_status()["prism"] == "1.1"
    updated = (prism / MODULE).read_bytes()
    assert updated.count(chat.BEGIN.encode()) == 1
    assert chat.adapt(updated.decode(), "", True) == original
    assert any(p.read_bytes() == original.encode() for p in chat.BACKUPS.iterdir())
    settle(task, 24)
    settle(watch.ChatWatch(), 35)
    assert watch.read_status()["lastRestoredAt"]
    assert (prism / MODULE).read_bytes() == updated
    assert len(calls) == 1
    # Identical plugin version reinstalled over the local changes.
    (prism / MODULE).write_bytes(original.encode())
    settle(task, 50)
    assert (prism / MODULE).read_bytes() == updated
    assert len(calls) == 2


@pytest.mark.parametrize("replacement", [
    "function incompatible() {}",
    WORKBENCH + "\n/* office-preview:chat-start */",
    WORKBENCH.replace("return []", "return ["),
    WORKBENCH + "\nfunction officePreviewClick(e) {return false;}",
])
def test_unsupported_partial_or_invalid_source_is_never_replaced(prism, replacement):
    chat.configure("install")
    release(prism, "2.0", replacement)
    settle(watch.ChatWatch(), 0)
    assert watch.read_status()["state"] == "incompatible"
    assert (prism / MODULE).read_bytes() == replacement.encode()


def test_disabled_plugin_and_incomplete_update_wait_for_recovery(prism):
    chat.configure("install")
    task = watch.ChatWatch()
    (prism / MODULE).unlink()
    settle(task, 0)
    assert not (prism / MODULE).exists()
    config = prism.parent.parent / "config.json"
    config.write_text('{"plugins":{"obsidian-prism":{"enabled":false}}}')
    release(prism, "1.2")
    settle(task, 10)
    assert watch.read_status()["state"] == "paused"
    config.write_text("{}")
    (prism / "config.json").write_text('{"workbenchEnhancer":"off"}')
    settle(task, 20)
    assert watch.read_status()["state"] == "paused"
    (prism / "config.json").write_text("{}")
    (prism / "package.json").unlink()
    settle(task, 25)
    assert watch.read_status()["state"] == "waiting"
    assert (prism / MODULE).read_bytes() == WORKBENCH.encode()
    (prism / "package.json").write_text('{"name":"obsidian-prism","version":"1.3"}')
    settle(task, 30)
    assert watch.read_status()["state"] == "waiting"
    assert (prism / MODULE).read_bytes() == WORKBENCH.encode()
    release(prism, "1.3")
    settle(task, 40)
    assert watch.read_status()["state"] == "restored"


def test_update_during_syntax_check_and_transient_failure(prism, monkeypatch):
    chat.configure("install")
    task = watch.ChatWatch()
    release(prism, "1.1")
    new = "// newer release\n" + WORKBENCH
    original_run = chat.subprocess.run
    def concurrent_write(*args, **kw):
        (prism / MODULE).write_bytes(new.encode())
        return original_run(*args, **kw)
    with monkeypatch.context() as m:
        m.setattr(chat.subprocess, "run", concurrent_write)
        settle(task, 0)
        assert (prism / MODULE).read_bytes() == new.encode()
    def locked(*args, **kw):
        raise PermissionError("busy")
    with monkeypatch.context() as m:
        m.setattr(chat.subprocess, "run", locked)
        settle(task, 10)
        assert watch.read_status()["state"] == "retry"
        assert (prism / MODULE).read_bytes() == new.encode()
    task.tick(80)
    assert watch.read_status()["state"] == "restored"
    assert (prism / MODULE).read_bytes().startswith(b"// newer release")


def test_missing_node_retries_without_modifying_prism(prism, monkeypatch):
    chat.configure("install")
    release(prism, "1.2")
    task = watch.ChatWatch()
    with monkeypatch.context() as m:
        m.setattr(chat.shutil, "which", lambda name: None)
        m.setenv("ProgramFiles", str(prism.parent))
        settle(task, 0)
        assert watch.read_status()["state"] == "retry"
        assert (prism / MODULE).read_bytes() == WORKBENCH.encode()
    task.tick(20)
    assert watch.read_status()["state"] == "restored"


def test_reload_signature_preserves_package_bytes(prism):
    chat.configure("install")
    release(prism, "1.2")
    module = prism / "src/daemon/update-storage-subsystem.mjs"
    module.parent.mkdir(parents=True)
    module.write_text("computeCoreEsmSignature record('package.json' st.mtimeMs checkDiskCoreDriftAndRestart")
    package = prism / "package.json"
    original = package.read_bytes()
    os.utime(package, (100, 100))
    settle(watch.ChatWatch(), 0)
    assert package.stat().st_mtime > 100
    assert package.read_bytes() == original
    assert watch.read_status()["state"] == "restored"
    (prism / ".git").mkdir()
    assert not watch._request_reload()


def test_running_monitor_rechecks_and_stops(prism, monkeypatch):
    chat.configure("install")
    monkeypatch.setattr(watch, "POLL_SECONDS", .06)
    monkeypatch.setattr(watch, "SETTLE_SECONDS", .04)
    stop = watch.start_monitor()
    def wait_for(state):
        deadline = time.monotonic() + 6
        while True:
            data = watch.read_status()
            if data["state"] == state or (state == "restored" and data.get("lastRestoredAt")):
                return
            if time.monotonic() > deadline:
                pytest.fail("status never reached " + state)
            time.sleep(.02)
    try:
        wait_for("ready")
        release(prism, "1.4")
        wait_for("restored")
        assert chat.BEGIN in (prism / MODULE).read_text()
    finally:
        stop.set()
    time.sleep(.2)
    release(prism, "1.5")
    time.sleep(.2)
    assert chat.BEGIN not in (prism / MODULE).read_text()
