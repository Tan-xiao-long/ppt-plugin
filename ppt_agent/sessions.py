"""会话历史：每个会话存成 JSON，支持新建/列出/恢复/删除。"""
from __future__ import annotations

import json
import os
import time
import uuid
from typing import Any

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HIST = os.path.join(BASE, "history")
os.makedirs(HIST, exist_ok=True)


def _path(sid: str) -> str:
    safe = "".join(c for c in sid if c.isalnum() or c in "-_")
    return os.path.join(HIST, f"{safe}.json")


def new_id() -> str:
    return time.strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:4]


def save(session: dict[str, Any]) -> None:
    session["updated"] = time.time()
    tmp = _path(session["id"]) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(session, fh, ensure_ascii=False)
    os.replace(tmp, _path(session["id"]))


def load(sid: str) -> dict[str, Any] | None:
    p = _path(sid)
    if not os.path.exists(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:  # noqa: BLE001
        return None


def list_all(limit: int = 50) -> list[dict[str, Any]]:
    items = []
    for name in os.listdir(HIST):
        if not name.endswith(".json"):
            continue
        try:
            with open(os.path.join(HIST, name), "r", encoding="utf-8") as fh:
                data = json.load(fh)
            items.append({"id": data.get("id"), "title": data.get("title", "未命名"),
                          "updated": data.get("updated", 0),
                          "turns": data.get("turns", 0),
                          "preview": data.get("preview", "")[:80]})
        except Exception:  # noqa: BLE001
            continue
    items.sort(key=lambda x: x.get("updated", 0), reverse=True)
    return items[:limit]


def remove(sid: str) -> bool:
    p = _path(sid)
    if os.path.exists(p):
        os.remove(p)
        return True
    return False
