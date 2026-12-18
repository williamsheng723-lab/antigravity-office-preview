"""Regression coverage for the review sidecar. All files are temporary."""
import json
import threading
import urllib.error
import urllib.parse
import urllib.request

import pytest
from PIL import Image

import office_core
import review_store
import server


@pytest.fixture
def endpoint(tmp_path, monkeypatch):
    class Handler(server.PreviewHandler):
        token = "test-token"

        def do_GET(self):
            if self.path == "/frame":
                self._send_html(200, """<style>body{margin:0}iframe{width:100%;height:100%;border:0}</style>
                  <iframe></iframe><script>window.events=[];window.onmessage=e=>events.push(e.data);</script>""")
            else:
                super().do_GET()

    monkeypatch.setattr(review_store, "DRAFT_ROOT", tmp_path / "drafts")
    monkeypatch.setattr(server.chat_watch.chat, "BACKUPS", tmp_path / "data/backups")
    monkeypatch.setattr(server, "BRAIN", tmp_path / "brain")
    httpd = server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    try:
        yield "http://127.0.0.1:%s" % httpd.server_port
    finally:
        httpd.shutdown()
        httpd.server_close()


def request(endpoint, path, data=None, token="test-token", **params):
    url = endpoint + path + "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, data=json.dumps(data).encode() if data else None,
                                 headers={"X-Sidecar-Token": token})
    with urllib.request.urlopen(req, timeout=8) as res:
        return json.load(res) if "json" in res.headers["Content-Type"] else res.read()


def test_chat_status_is_read_only_and_requires_token(endpoint):
    with pytest.raises(urllib.error.HTTPError) as unauth:
        request(endpoint, "/api/chat-status", token="")
    assert unauth.value.code == 401
    assert request(endpoint, "/api/chat-status")["state"] == "off"
    assert not server.chat_watch.chat.auto_flag().exists()
    with pytest.raises(urllib.error.HTTPError) as unsupported:
        request(endpoint, "/api/chat-status", {"enabled": True})
    assert unsupported.value.code in (404, 405)
    assert not server.chat_watch.chat.auto_flag().exists()


def test_local_images_and_gallery(endpoint, tmp_path):
    uploads = server.BRAIN / "case-A" / ".user_uploaded"
    uploads.mkdir(parents=True)
    img = uploads / "区域 1.png"
    Image.new("RGB", (710, 240), "white").save(img)
    (uploads / "other.ini").write_text("ignore")
    (uploads.parent / "scratch").mkdir()
    (uploads.parent / "scratch" / "one.md").write_text("# Doc")
    (server.BRAIN / "case-B").mkdir()
    (server.BRAIN / "case-B" / "other.md").write_text("# Other")
    index = request(endpoint, "/api/conversation-files", conversation="case-A")
    assert {f["name"] for f in index["files"]} == {img.name, "one.md"}
    assert request(endpoint, "/api/conversation-files", conversation="../case-A")["files"] == []
    meta = request(endpoint, "/api/data", file=img)
    assert meta["kind"] == "image" and not meta["editable"]
    assert meta["mtimeNs"] == str(img.stat().st_mtime_ns)
    original = img.read_bytes()
    assert request(endpoint, "/api/image", file=img, version=meta["mtimeNs"]) == original
    assert request(endpoint, "/api/image", file=img, version=meta["mtimeNs"], thumbnail=1).startswith(b"\x89PNG")
    with pytest.raises(urllib.error.HTTPError) as conflict:
        request(endpoint, "/api/image", file=img, version="1")
    assert conflict.value.code == 409
    with pytest.raises(ValueError):
        office_core.save_document(img, {"kind": "text", "content": "blocked"})
    assert img.read_bytes() == original
    for path in ("/api/image", "/api/reviews", "/api/layout", "/api/conversation-files"):
        with pytest.raises(urllib.error.HTTPError) as unauth:
            request(endpoint, path, token="")
        assert unauth.value.code == 401


def test_stale_tab_cannot_replace_newer_drafts(endpoint, tmp_path):
    note = {"id": "op-1", "file": "a.docx", "label": "第 2 页", "text": "说明"}
    update = {"scope": "chat:a", "revision": "", "notes": [note, {**note, "id": "op-2", "file": "b.jpg"}]}
    saved = request(endpoint, "/api/reviews", update)
    assert request(endpoint, "/api/reviews", scope="chat:a") == saved
    assert request(endpoint, "/api/reviews", scope="chat:b")["notes"] == []
    with pytest.raises(urllib.error.HTTPError) as conflict:
        request(endpoint, "/api/reviews", {**update, "notes": []})
    assert conflict.value.code == 409
    assert len(request(endpoint, "/api/reviews", scope="chat:a")["notes"]) == 2
    with pytest.raises(urllib.error.HTTPError) as invalid:
        request(endpoint, "/api/reviews", {**update, "revision": saved["revision"], "notes": [note, note]})
    assert invalid.value.code == 400
    assert request(endpoint, "/api/reviews", {**update, "revision": saved["revision"], "notes": []})["notes"] == []


def test_layout_version_and_page_checks(tmp_path, monkeypatch):
    import layout
    pymupdf = pytest.importorskip("pymupdf")
    src = tmp_path / "sample.docx"
    src.write_bytes(b"placeholder")
    version = str(src.stat().st_mtime_ns)
    with pymupdf.open() as doc:
        doc.new_page().insert_text((80, 80), "Hello")
        doc.new_page()
        pdf = doc.tobytes()
    monkeypatch.setattr(layout, "_pdf", lambda *_: pdf)
    assert len(layout.page_preview(src, version, 0, 0)["pages"]) == 2
    assert layout.page_preview(src, version, 1, 0)["lines"][0][-1] == "Hello"
    assert layout.page_preview(src, version, 2, 1000).startswith(b"\x89PNG")
    with pytest.raises(ValueError):
        layout.page_preview(src, version, 3, 1000)
    with pytest.raises(office_core.ConflictError):
        layout.page_preview(src, "0", 1, 1000)


@pytest.mark.skipif(not server.SDK_PATH.is_file(), reason="requires local Antigravity sidecar_sdk")
def test_ui_stages_only_on_explicit_click(tmp_path, endpoint):
    import docx
    import pptx
    playwright = pytest.importorskip("playwright.sync_api")
    uploads = server.BRAIN / "project" / ".user_uploaded"
    uploads.mkdir(parents=True)
    img = uploads / "test image.png"
    Image.new("RGB", (720, 480), "#ffffff").save(img)
    doc = docx.Document()
    doc.add_heading("标注测试", 1)
    doc.add_paragraph("原始段落")
    word = tmp_path / "example.docx"
    doc.save(word)
    slides = pptx.Presentation()
    for title in ("One", "Two"):
        slides.slides.add_slide(slides.slide_layouts[0]).shapes.title.text = title
    deck = tmp_path / "example.pptx"
    slides.save(deck)
    originals = {f: f.read_bytes() for f in (word, img, deck)}
    with playwright.sync_playwright() as pw:
        browser = pw.chromium.launch(channel="chrome")
        p = browser.new_page(viewport={"width": 360, "height": 660})
        p.set_default_timeout(5000)
        errors, requests = [], []
        p.on("pageerror", lambda e: errors.append(str(e)))
        p.on("request", lambda req: requests.append(req.url))
        p.goto(endpoint + "/frame")

        def load(path="", conversation="project", direct=False):
            params = {"token": "test-token", "file": str(path), "conversationId": conversation}
            if direct:
                params["fromChat"] = "1"
            url = endpoint + "/?" + urllib.parse.urlencode(params)
            with p.expect_event("framenavigated", predicate=lambda f: f.url == url):
                p.evaluate("src=>document.querySelector('iframe').src=src", url)
            return p.frames[1]

        def count(value):
            playwright.expect(f.locator("#noteCount")).to_have_text(str(value))

        def keep(text):
            f.fill("#noteText", text)
            f.press("#noteText", "Control+Enter")
            playwright.expect(f.locator("#composer")).to_be_hidden()

        f = load()
        playwright.expect(f.locator(".gallery .chat-health")).to_have_count(0)
        f.click(".tile")
        playwright.expect(f.locator("#sheet img")).to_be_visible()
        watch = server.chat_watch
        watch.chat.auto_flag().parent.mkdir(exist_ok=True)
        watch.chat.auto_flag().write_bytes(b"enabled\n")
        watch.ChatWatch()._report("ready", "聊天直达适配完整", "1.0.8")
        f.click("#moreBtn")
        playwright.expect(f.locator("#chatHealth")).to_have_text("聊天直达适配完整 · 自动检查已开启")
        assert "Prism 1.0.8" in f.locator("#chatHealth").get_attribute("title")
        f.click("#moreBtn")
        rect = f.locator("#sheet").bounding_box()
        p.mouse.move(rect["x"]+20, rect["y"]+30)
        p.mouse.down()
        p.mouse.move(rect["x"]+110, rect["y"]+80, steps=5)
        p.mouse.up()
        f.fill("#noteText", "中文")
        f.press("#noteText", "Enter")
        assert f.input_value("#noteText") == "中文\n"
        f.dispatch_event("#noteText", "keydown", {"key": "Enter", "ctrlKey": True, "isComposing": True})
        playwright.expect(f.locator("#composer")).to_be_visible()
        keep("框选意见")
        count(1)
        f.click("#sheet", position={"x": 175, "y": 118})
        keep("点选意见")
        count(2)
        f.click("#zoomIn")
        assert f.locator(".region").count() == 2
        f.click("#showTray")
        assert f.locator("#noteList canvas").count() == 2
        f.click("#galleryBtn")
        count(2)
        playwright.expect(f.locator(".gallery .chat-health")).to_have_text("聊天直达适配完整 · 自动检查已开启")
        f.click("#showTray")
        f.locator(".location").first.click()
        playwright.expect(f.locator("#sheet .region")).to_have_count(2)
        f = load(word, direct=True)
        count(2)
        playwright.expect(f.locator("#galleryBtn")).to_be_visible()
        f.locator(".doc-editable-block").nth(1).select_text()
        f.click("#selectionNote")
        p.wait_for_function("events.filter(e=>e.type==='office-preview-edit-state').at(-1)?.dirty===true")
        keep("替换")
        p.wait_for_function("events.filter(e=>e.type==='office-preview-edit-state').at(-1)?.dirty===false")
        f.click("#showTray")
        f.locator("button[title=编辑]").nth(2).click()
        keep("替换为新说法")
        f.locator("button[title=删除]").first.click()
        count(2)
        f.click("#undoDelete")
        count(3)
        f = load(deck, direct=True)
        count(3)
        f.click("#nextPage")
        f.locator(".ppt-shape-box").first.click()
        f.click("#newNote")
        keep("改标题")
        count(4)
        f.click("#showTray")
        assert not p.evaluate("events.some(e=>e.type==='add-artifact-comment')")
        f.click("#addBatch")
        count(0)
        p.wait_for_function("events.filter(e=>e.type==='add-artifact-comment').length===4")
        events = p.evaluate("events.filter(e=>e.type==='add-artifact-comment').map(e=>e.payload)")
        assert all(e["selection"]["content"] and e["uri"].startswith("file:///") for e in events)
        assert "至 (" in events[0]["comment"] and events[2]["selection"]["content"] == "原始段落"
        assert "第 2 页" in events[3]["comment"] and f.is_disabled("#addBatch")
        f.locator("button[title*=恢复暂存]").first.click()
        count(1)
        p.evaluate("""id=>document.querySelector("iframe").contentWindow.postMessage(
            {type:"artifact-comment-removed",payload:{id}},"*")""", events[1]["id"])
        playwright.expect(f.locator("article")).to_have_count(3)
        f = load(word, "other", direct=True)
        count(0)
        assert not any("send-message" in url or "new-conversation" in url or "/api/save" in url for url in requests)
        assert not errors
        assert all(f.read_bytes() == original for f, original in originals.items())
        # An intentional content edit should still round-trip without a spurious 409.
        f.locator(".doc-editable-block").nth(1).click()
        f.fill("#inspectorTextarea", "有意保存的修改")
        p.wait_for_function("events.filter(e=>e.type==='office-preview-edit-state').at(-1)?.dirty===true")
        with p.expect_response(lambda res: "/api/save" in res.url) as response:
            f.click("#saveBtn")
        assert response.value.status == 200
        p.wait_for_function("events.filter(e=>e.type==='office-preview-edit-state').at(-1)?.dirty===false")
        assert docx.Document(word).paragraphs[1].text == "有意保存的修改"
        browser.close()
