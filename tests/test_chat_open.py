"""Check the opt-in Prism adapter without loading a user's desktop or real files."""
import json
from pathlib import Path
import subprocess

import pytest

import chat_integration
from chat_integration import ROOT, adapt


ADAPTER = (ROOT / "chat-open.js").read_text("utf-8")
BASE = """function readReactFiber(el) {return el.fiber;}
function querySidecarIframes() {return document.querySelectorAll('iframe');}
function isDead() {return false;}
function onDocClickCapture(ev) {
const t = ev.target;
if (isDead() || !t?.closest) return;
}
function destroy() {
}
"""


@pytest.mark.parametrize("newline", ["\r\n", "\n"])
def test_prism_install_is_bounded(newline):
    original = BASE.replace("\n", newline)
    updated = adapt(original, ADAPTER, False)
    assert updated == adapt(updated, ADAPTER, False)
    assert original == adapt(updated, ADAPTER, True)
    assert original == adapt(original, ADAPTER, True)
    with pytest.raises(ValueError):
        adapt("unrecognized version", ADAPTER, False)
    subprocess.run(["node", "--check", "-"], input=updated.encode(), check=True)


def test_prism_backup_reinstall_and_remove(tmp_path, monkeypatch):
    plugin = tmp_path / "obsidian-prism"
    plugin.mkdir()
    (plugin / "plugin.json").write_text('{"name":"obsidian-prism"}', encoding="utf-8")
    target = plugin / "host-workbench-enhancer.js"
    original = BASE.replace("\n", "\r\n").encode("utf-8")
    target.write_bytes(original)
    backups = tmp_path / "backups"
    monkeypatch.setattr(chat_integration, "PRISM", plugin)
    monkeypatch.setattr(chat_integration, "BACKUPS", backups)
    chat_integration.configure("install")
    installed = target.read_bytes()
    assert installed != original
    chat_integration.configure("install")
    assert target.read_bytes() == installed
    assert [f.read_bytes() for f in backups.iterdir()] == [original]
    extra = b"\r\n// unrelated local change\r\n"
    target.write_bytes(installed + extra)
    chat_integration.configure("remove")
    assert target.read_bytes() == original + extra
    chat_integration.configure("remove")
    assert target.read_bytes() == original + extra


def test_click_uses_the_right_file_and_preserves_native_actions(tmp_path):
    playwright = pytest.importorskip("playwright.sync_api")
    from docx import Document
    from pptx import Presentation
    from PIL import Image
    from office_core import parse_document
    word = tmp_path / "甲 & 乙 #1.docx"
    deck = tmp_path / "例子 + 1.PPTX"
    picture = tmp_path / "图 1.png"
    Document().save(word)
    Presentation().save(deck)
    Image.new("RGB", (50, 50), "white").save(picture)
    supported = json.loads((ROOT / "sidecar.example.json").read_text("utf-8"))["ui_config"]["views"][0]["file_extensions"]
    assert all(p.suffix.lower() in supported for p in (picture, word, deck))

    with playwright.sync_playwright() as api:
        browser = api.chromium.launch(channel="chrome")
        page = browser.new_page()
        page.set_default_timeout(4000)
        page.set_content("""
        <main data-testid="conversation-view" data-cascade-id="demo">
          <div data-testid="autoscroll-viewport">
            <button id="image"><img width=24 height=24 alt="upload"></button>
            <button id="word" data-testid="user-message-document-chip">Word</button>
            <div data-testid="artifact-card" id="ppt">Slide <button id="menu">Menu</button></div>
            <div data-markdown-root><a id="link">link</a></div>
            <button id="other"><img width=24 height=24 alt="asset"></button>
          </div>
        </main>
        <iframe></iframe>
        <button id="outside"><img width=24 height=24 alt="elsewhere"></button>
        """)
        errors = []
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.add_script_tag(content="const win=window;\n"+adapt(BASE, ADAPTER, False)+"""
          window.links=[];window.native=0;window.active=true;
          window.addEventListener('click',onDocClickCapture,true);
          document.addEventListener('click',event=>{event.preventDefault();window.native++;});
          document.querySelector('[data-markdown-root]').fiber = {memoizedProps:{
            cascadeId:'demo',
            resolveSidecarLink: name=>window.active && name.startsWith('office-preview/?') ?
              {variant:'aux-pane'} : undefined,
            onSidecarLinkClick: name=>window.links.push(name)
          }};
        """)
        def bind(selector, props):
            page.locator(selector).evaluate("(el,p)=>el.fiber={memoizedProps:p}", props)

        bind("#image img", {"mediaItem": {"uri": picture.as_uri(), "mimeType":"image/png"}})
        bind("#word", {"mediaItem": {"uri": word.as_uri()}})
        bind("#ppt", {"sourceUri": str(deck)})
        # These handlers use Windows drive paths in the desktop app.
        if not word.drive:
            pytest.skip("Windows host only")
        for i, (selector, path, kind) in enumerate([
            ("#image img", picture, "image"), ("#word", word, "docx"), ("#ppt", deck, "pptx")
        ], 1):
            page.click(selector)
            assert page.evaluate("links.length") == i
            resolved = page.evaluate("new URL('sidecar://'+links.at(-1)).searchParams.get('file')")
            assert Path(resolved) == path
            assert parse_document(Path(resolved))["kind"] == kind
        assert page.evaluate("window.native") == 0
        page.locator("#link").evaluate("(el,u)=>el.href=u",word.as_uri())
        page.click("#link")
        page.click("#image img", modifiers=["Alt"])
        page.click("#word", modifiers=["Shift"])
        page.click("#menu")
        bind("#outside img", {"mediaItem":{"uri":picture.as_uri()}})
        page.click("#outside img")
        for value in ["https://example.org/a.png", "file://share/path/a.png", "file:///C:/file.pdf",
                      "file:///C:/plan.md", "file:///C:/foo.mp4", "file:///C:/foo.py",
                      "C:/Users/test/.gemini/antigravity/brain/other/.user_uploaded/a.png"]:
            bind("#other img", {"mediaItem":{"uri":value}})
            page.click("#other img")
        page.evaluate("window.active=false")
        page.click("#image img")
        assert page.evaluate("links.length") == 4
        assert page.evaluate("window.native") == 12
        page.evaluate("window.active=true")
        page.frames[1].evaluate("parent.postMessage({type:'office-preview-edit-state',dirty:true},'*')")
        page.wait_for_function("officeEdits.has(document.querySelector('iframe').contentWindow)")
        page.click("#word")
        assert page.evaluate("links.length") == 4
        page.frames[1].evaluate("parent.postMessage({type:'office-preview-edit-state',dirty:false},'*')")
        page.wait_for_function("!officeEdits.has(document.querySelector('iframe').contentWindow)")
        page.click("#word")
        assert page.evaluate("links.length") == 5
        assert not errors
        browser.close()
