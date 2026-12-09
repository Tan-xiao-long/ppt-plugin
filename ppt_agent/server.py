"""本地服务：给侧边栏提供 /api/chat（SSE 流式）与页面预览。

启动：python -m ppt_agent.server   或   run.bat
"""
from __future__ import annotations

import asyncio
import base64
import json
import os
import sys
import tempfile
import threading
import time
import uuid
from typing import Any, AsyncIterator

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from pydantic import BaseModel

from . import render, sessions, styles
from .com import PowerPoint
from .llm import Agent, Config
from .tools import Ctx, run_tool

BASE = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.join(BASE, "web")
CONFIG_PATH = os.path.join(os.path.dirname(BASE), "config.json")
UPLOAD_DIR = os.path.join(tempfile.gettempdir(), "ppt_agent_uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = FastAPI(title="PPT Agent", version="0.1.0")

_last_hit = time.time()


@app.middleware("http")
async def _touch(request: Any, call_next: Any) -> Any:
    global _last_hit
    _last_hit = time.time()
    return await call_next(request)


@app.post("/api/shutdown")
async def shutdown() -> dict[str, Any]:
    """加载项关窗时调用：立即退出，不留后台进程。"""
    loop = asyncio.get_event_loop()
    loop.call_later(0.2, lambda: os._exit(0))
    return {"ok": True}


def _start_idle_watchdog(seconds: int) -> None:
    def _loop() -> None:
        while True:
            time.sleep(15)
            if time.time() - _last_hit > seconds and not _lock.locked():
                os._exit(0)

    threading.Thread(target=_loop, name="idle-watchdog", daemon=True).start()

_ppt: PowerPoint | None = None
_agent: Agent | None = None
_lock = asyncio.Lock()


def get_ppt() -> PowerPoint:
    global _ppt
    if _ppt is None:
        _ppt = PowerPoint()
    return _ppt


def get_agent() -> Agent:
    global _agent
    if _agent is None:
        _agent = Agent(get_ppt(), Config.load(CONFIG_PATH))
    return _agent


def sse(event: dict[str, Any]) -> str:
    return f"data: {json.dumps(event, ensure_ascii=False, default=str)}\n\n"


class ChatIn(BaseModel):
    text: str = ""
    images: list[str] = []


class UploadIn(BaseModel):
    name: str
    data: str


class SettingsIn(BaseModel):
    base_url: str | None = None
    api_key: str | None = None
    model: str | None = None
    vision: bool | None = None
    max_tool_rounds: int | None = None


@app.get("/", response_class=HTMLResponse)
async def index() -> str:
    with open(os.path.join(WEB, "index.html"), "r", encoding="utf-8") as fh:
        return fh.read()


@app.get("/api/config")
async def get_config() -> dict[str, Any]:
    return get_agent().cfg.public()


@app.post("/api/config")
async def set_config(body: SettingsIn) -> dict[str, Any]:
    data: dict[str, Any] = {}
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    for key in ("base_url", "api_key", "model", "vision", "max_tool_rounds"):
        value = getattr(body, key)
        if value is not None:
            data[key] = value
    with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    try:  # 留一份备份，防止误覆盖
        import shutil
        shutil.copy2(CONFIG_PATH, CONFIG_PATH + ".bak")
    except Exception:  # noqa: BLE001
        pass
    agent = get_agent()
    agent.cfg = Config(data)
    return agent.cfg.public()


@app.get("/api/state")
async def state() -> dict[str, Any]:
    ppt = get_ppt()
    info = await asyncio.to_thread(run_tool, Ctx(ppt), "get_deck_info", {})
    return info


@app.get("/api/health")
async def health() -> dict[str, Any]:
    ppt = get_ppt()
    return await asyncio.to_thread(ppt.ping)


@app.post("/api/reconnect")
async def reconnect() -> dict[str, Any]:
    ppt = get_ppt()
    try:
        return await asyncio.to_thread(ppt.reconnect)
    except Exception as exc:  # noqa: BLE001
        return {"connected": False, "error": str(exc)}


@app.get("/api/styles")
async def list_styles() -> dict[str, Any]:
    return {"styles": [{"id": k, "name": v["name"], "description": v["description"]}
                       for k, v in styles.STYLES.items()],
            "layouts": styles.LAYOUTS}


@app.post("/api/reset")
async def reset() -> dict[str, Any]:
    global _agent
    _agent = Agent(get_ppt(), Config.load(CONFIG_PATH))
    return {"ok": True, "id": _agent.session_id}


@app.get("/api/sessions")
async def list_sessions() -> dict[str, Any]:
    return {"sessions": sessions.list_all(), "current": get_agent().session_id}


@app.post("/api/sessions/new")
async def new_session() -> dict[str, Any]:
    global _agent
    _agent = Agent(get_ppt(), Config.load(CONFIG_PATH))
    return {"ok": True, "id": _agent.session_id, "title": _agent.title}


@app.post("/api/sessions/{sid}/use")
async def use_session(sid: str) -> dict[str, Any]:
    global _agent
    data = sessions.load(sid)
    if not data:
        raise HTTPException(404, "会话不存在")
    _agent = Agent(get_ppt(), Config.load(CONFIG_PATH), data)
    msgs = []
    for m in data.get("messages", [])[1:]:
        c = m.get("content")
        if isinstance(c, list):
            text = " ".join(p.get("text", "") for p in c if p.get("type") == "text")
            c = text
        msgs.append({"role": m.get("role"), "content": c})
    return {"ok": True, "id": sid, "title": data.get("title"), "messages": msgs[-60:]}


@app.delete("/api/sessions/{sid}")
async def del_session(sid: str) -> dict[str, Any]:
    return {"ok": sessions.remove(sid)}


@app.get("/api/context")
async def context_usage() -> dict[str, Any]:
    a = get_agent()
    return {"session": a.session_id, "title": a.title, "turns": a.turns,
            "chars": a._text_len(), "max_chars": a.cfg.max_chars,
            "compactions": a.compactions, "has_summary": bool(a.summary)}


@app.post("/api/upload")
async def upload(body: UploadIn) -> dict[str, Any]:
    raw = body.data.split(",", 1)[-1]
    ext = os.path.splitext(body.name)[1] or ".png"
    if ext.lower() not in (".png", ".jpg", ".jpeg", ".webp", ".gif"):
        ext = ".png"
    name = f"{uuid.uuid4().hex[:8]}{ext}"
    path = os.path.join(UPLOAD_DIR, name)
    try:
        with open(path, "wb") as fh:
            fh.write(base64.b64decode(raw))
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(400, f"图片解码失败：{exc}") from None
    return {"ok": True, "path": path, "url": f"/api/upload/{name}"}


@app.get("/api/upload/{name}")
async def uploaded(name: str) -> FileResponse:
    safe = os.path.basename(name)
    p = os.path.join(UPLOAD_DIR, safe)
    if not os.path.abspath(p).startswith(os.path.abspath(UPLOAD_DIR)) or not os.path.isfile(p):
        raise HTTPException(404, "找不到图片")
    return FileResponse(p)


@app.get("/api/preview/{slide}")
async def preview(slide: int) -> FileResponse:
    """返回最近一次渲染的某页 PNG（只允许读渲染目录里的文件）。"""
    root = os.path.realpath(render.RENDER_DIR)
    candidates = []
    for name in os.listdir(root):
        if name.endswith(f"-{slide}.png"):
            p = os.path.realpath(os.path.join(root, name))
            if p.startswith(root) and os.path.isfile(p):
                candidates.append(p)
    if not candidates:
        raise HTTPException(404, "还没有这一页的预览图，先让它渲染一次")
    latest = max(candidates, key=os.path.getmtime)
    return FileResponse(latest, media_type="image/png", headers={"Cache-Control": "no-store"})


@app.get("/api/image")
async def image(path: str) -> FileResponse:
    """按绝对路径返回图片，仅限临时渲染目录。"""
    p = os.path.realpath(path)
    for allowed in (os.path.realpath(render.RENDER_DIR),
                    os.path.realpath(os.path.join(os.environ.get("TEMP", ""), "ppt_agent_files"))):
        if p.startswith(allowed) and os.path.isfile(p):
            return FileResponse(p, headers={"Cache-Control": "no-store"})
    raise HTTPException(403, "路径不在允许范围内")


@app.post("/api/chat")
async def chat(body: ChatIn) -> StreamingResponse:
    agent = get_agent()

    async def gen() -> AsyncIterator[str]:
        if _lock.locked():
            yield sse({"type": "error", "message": "上一条还在执行，等它结束再说。"})
            return
        async with _lock:
            try:
                async for event in agent.chat(body.text, body.images):
                    yield sse(event)
            except Exception as exc:  # noqa: BLE001
                yield sse({"type": "error", "message": f"{type(exc).__name__}: {exc}"})
                yield sse({"type": "done"})

    return StreamingResponse(gen(), media_type="text/event-stream",
                             headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})


def main() -> None:
    import argparse

    import uvicorn

    parser = argparse.ArgumentParser(description="PPT Agent 本地服务")
    parser.add_argument("--port", type=int,
                        default=int(os.environ.get("PPT_AGENT_PORT", "8765")))
    parser.add_argument("--idle", type=int,
                        default=int(os.environ.get("PPT_AGENT_IDLE", "1800")),
                        help="空闲多少秒后自动退出，0 表示常驻")
    args = parser.parse_args()
    if args.idle > 0:
        _start_idle_watchdog(args.idle)
    print(f"PPT Agent: http://127.0.0.1:{args.port}（空闲 {args.idle}s 后退出）")
    uvicorn.run(app, host="127.0.0.1", port=args.port, log_level="warning")


if __name__ == "__main__":
    sys.exit(main())
