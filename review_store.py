"""Conversation-local, optimistic draft storage. Never writes into source documents."""
from __future__ import annotations

from hashlib import sha256
import json
import os
from pathlib import Path
import threading
import uuid

from office_core import ConflictError

DRAFT_ROOT = Path.home() / ".gemini/antigravity/sidecar_data/office-preview/data/reviews"
_lock = threading.Lock()


def drafts(scope: str, update: dict | None = None) -> dict:
    if not isinstance(scope, str) or not scope.strip() or len(scope) > 4096:
        raise ValueError("缺少标注所属会话或文件")
    path = DRAFT_ROOT / (sha256(scope.encode()).hexdigest() + ".json")
    with _lock:
        state = json.loads(path.read_text("utf-8")) if path.exists() else {"revision": "", "notes": []}
        if update is None:
            return state
        if state["revision"] != update.get("revision"):
            raise ConflictError("其他标签页已更新标注，请核对列表后重试")
        notes = update.get("notes")
        if not isinstance(notes, list) or len(notes) > 500:
            raise ValueError("一次最多暂存 500 条标注")
        for note in notes:
            if not isinstance(note, dict) or any(
                not isinstance(note.get(k), str) or not note[k].strip()
                for k in ("id", "file", "label", "text")
            ):
                raise ValueError("标注内容不完整")
        if len({n["id"] for n in notes}) != len(notes):
            raise ValueError("标注编号重复")
        state = {"revision": uuid.uuid4().hex, "notes": notes}
        DRAFT_ROOT.mkdir(parents=True, exist_ok=True)
        temp = path.with_suffix(".tmp")
        try:
            temp.write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
            os.replace(temp, path)
        finally:
            temp.unlink(missing_ok=True)
        return state
