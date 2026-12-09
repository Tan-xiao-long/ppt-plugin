"""大模型接入层：OpenAI 兼容协议 + 工具调用循环 + 视觉回传。

不依赖 openai SDK，直接走 /chat/completions 的流式接口，
方便 DeepSeek / Qwen / Kimi / 豆包 / OpenRouter / Ollama 统一对接。
"""
from __future__ import annotations

import asyncio
import json
import os
from typing import Any, AsyncIterator

import httpx

from .tools import Ctx, openai_tools, run_tool

SYSTEM_PROMPT = """你是 PowerPoint 智能排版助手，直接操作**用户当前正在编辑**的演示文稿。

## 工作方式
1. 先看上下文：需要了解现状时调用 get_deck_info / list_slides / get_slide，不要凭空猜 shape_id。
2. 出页优先用 apply_style_slide：你只需给出「风格 + 版式 + 内容」，几何由渲染器算好，稳定且好看。
3. 只有在需要微调时，才用 add_textbox / add_shape / set_font / set_fill 这类原子工具。
4. 每次改完，调用 render_slide 复查；若 issue_count > 0，按提示修正后再复查。

## 坐标系
- 单位一律是**英寸**，16:9 画布是 13.333 × 7.5。
- 常用版心：左边距 0.85，右边距 0.85，标题基线约 0.75–1.7，正文从 1.9 开始。

## 排版纪律
- 一页只讲一件事；标题 6–14 字，正文每行不超过 22 个汉字。
- 字号层级：封面 46–56 / 页标题 27–34 / 小标题 18–20 / 正文 13–15 / 注释 10–11。
- 文字溢出时，先删字或降字号，不要靠拉大文本框硬塞。
- 同一次回复里不要重复创建同一页；改现有页时先 get_slide 拿到 shape_id。
- **公式**：复杂公式（分式、积分、求和）用 add_omml_equation 出原生可编辑公式；
  简单行内式子用 add_equation 更快，而且不占剪贴板。

## 工具返回
- 每个写操作都会返回 preview（PNG 路径）与 lint（版面体检）。lint 里的 error 必须处理。
- 失败会返回 {"ok": false, "error": "..."}，读错误原因再决定下一步，不要盲目重试同一调用。
"""


class Config:
    def __init__(self, data: dict[str, Any] | None = None) -> None:
        data = data or {}
        self.base_url = (data.get("base_url") or os.environ.get("PPT_AGENT_BASE_URL")
                         or "https://api.deepseek.com/v1").rstrip("/")
        self.api_key = data.get("api_key") or os.environ.get("PPT_AGENT_API_KEY", "")
        self.model = data.get("model") or os.environ.get("PPT_AGENT_MODEL", "deepseek-chat")
        self.vision = bool(data.get("vision", False))
        self.max_tool_rounds = int(data.get("max_tool_rounds", 12))
        self.temperature = float(data.get("temperature", 0.4))
        self.mock = bool(data.get("mock", False)) or not self.api_key
        # 兼容 Anthropic / 自建网关的额外请求头
        self.headers = data.get("headers") or {}
        ctx = data.get("context") or {}
        self.max_chars = int(ctx.get("max_chars", 48000))
        self.keep_recent = int(ctx.get("keep_recent", 8))
        self.summarize = bool(ctx.get("summarize", True))

    @classmethod
    def load(cls, path: str) -> "Config":
        if path and os.path.exists(path):
            with open(path, "r", encoding="utf-8") as fh:
                return cls(json.load(fh))
        return cls()

    def public(self) -> dict[str, Any]:
        return {"base_url": self.base_url, "model": self.model, "vision": self.vision,
                "mock": self.mock, "has_key": bool(self.api_key),
                "key_hint": self.api_key[-4:] if len(self.api_key) >= 8 else "",
                "max_chars": self.max_chars, "keep_recent": self.keep_recent}


def _json(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, default=str)


def _new_session_id() -> str:
    from . import sessions
    return sessions.new_id()


class Agent:
    """一次会话：维护消息历史，驱动 工具调用 → 执行 → 回填 → 再调用 的循环。"""

    def __init__(self, ppt: Any, config: Config, session: dict[str, Any] | None = None) -> None:
        self.ctx = Ctx(ppt)
        self.cfg = config
        self.session_id = (session or {}).get("id") or _new_session_id()
        self.title = (session or {}).get("title") or "新会话"
        self.turns = int((session or {}).get("turns", 0))
        self.summary = (session or {}).get("summary", "")
        self.messages: list[dict[str, Any]] = (session or {}).get("messages") or [
            {"role": "system", "content": SYSTEM_PROMPT}]
        self.last_preview: str | None = None
        self.compactions = 0

    # ---------- 对外 ----------
    async def chat(self, text: str, images: list[str] | None = None) -> AsyncIterator[dict[str, Any]]:
        parts: list[dict[str, Any]] = []
        if text:
            parts.append({"type": "text", "text": text})
        for p in images or []:
            if p and os.path.exists(p):
                parts.append({"type": "image_path", "path": p})
        content: Any = parts
        if len(parts) == 1 and parts[0]["type"] == "text":
            content = parts[0]["text"]
        self.messages.append({"role": "user", "content": content})
        self.turns += 1
        if self.turns == 1:
            self.title = (text or "图片任务").strip().replace("\n", " ")[:28] or "新会话"
        await self._compact()

        try:
            if self.cfg.mock:
                async for ev in self._mock_turn():
                    yield ev
                return

            for _round in range(self.cfg.max_tool_rounds):
                await self._compact()          # 工具结果会快速膨胀，每轮都检查一次
                assistant, calls = None, []
                async for ev in self._stream_once():
                    if ev["type"] == "_final":
                        assistant, calls = ev["assistant"], ev["tool_calls"]
                    else:
                        yield ev
                if not calls:
                    yield {"type": "done"}
                    return
                self.messages.append(assistant)
                for call in calls:
                    name = call["function"]["name"]
                    try:
                        args = json.loads(call["function"]["arguments"] or "{}")
                    except json.JSONDecodeError:
                        args = {}
                    yield {"type": "tool_call", "id": call["id"], "name": name, "args": args}
                    result = await asyncio.to_thread(run_tool, self.ctx, name, args)
                    result = await self._maybe_preview(name, args, result)
                    yield {"type": "tool_result", "id": call["id"], "name": name, "result": result}
                    self.messages.append({"role": "tool", "tool_call_id": call["id"],
                                          "content": _json(result)})
                if self.cfg.vision and self.last_preview and os.path.exists(self.last_preview):
                    self.messages.append({"role": "user", "content": [
                        {"type": "text", "text": "这是刚才操作后的页面渲染，请据此校准布局。"},
                        {"type": "image_path", "path": self.last_preview},
                    ]})
            yield {"type": "notice", "message": f"已达最大工具轮数 {self.cfg.max_tool_rounds}，先停在这里。"}
            yield {"type": "done"}
        finally:
            self._persist()

    # ---------- 上下文管理 ----------
    def _text_len(self) -> int:
        total = 0
        for m in self.messages:
            c = m.get("content")
            if isinstance(c, str):
                total += len(c)
            elif isinstance(c, list):
                for part in c:
                    total += len(part.get("text", "")) + 300
            for tc in m.get("tool_calls") or []:
                total += len(tc.get("function", {}).get("arguments", ""))
        return total

    async def _compact(self) -> None:
        """超过预算就把早期消息压成摘要，保留最近若干轮。"""
        if self._text_len() <= self.cfg.max_chars:
            return
        n = len(self.messages)
        keep = max(2, min(self.cfg.keep_recent, n - 3))
        if keep >= n - 1:
            return
        head, tail = self.messages[:1], self.messages[-keep:]
        middle = self.messages[1:-keep]
        if not middle:
            return
        transcript = []
        for m in middle:
            c = m.get("content")
            text = c if isinstance(c, str) else " ".join(p.get("text", "") for p in c or [])
            if m.get("tool_calls"):
                text += " [调用] " + ", ".join(t["function"]["name"] for t in m["tool_calls"])
            transcript.append(f"{m.get('role')}: {text[:400]}")
        joined = "\n".join(transcript)[-12000:]
        summary = ""
        if self.cfg.summarize and not self.cfg.mock:
            try:
                summary = await self._complete(
                    "把下面的对话压缩成要点，保留：用户目标、已做的改动、页/形状 id、未完成事项。"
                    "不要寒暄，200 字以内。\n\n" + joined)
            except Exception:  # noqa: BLE001 - 摘要失败就退回截断
                summary = ""
        if not summary:
            lines = []
            for m in middle[-12:]:
                c = m.get("content")
                text = c if isinstance(c, str) else " ".join(
                    p.get("text", "") for p in c or [] if isinstance(p, dict))
                text = text.replace("\n", " ")[:80]
                lines.append(f"- {m.get('role')}: {text}")
            summary = "早期对话摘要（自动截断）：\n" + "\n".join(lines)
        self.summary = summary
        self.messages = head + [{"role": "system", "content": f"[上下文摘要]\n{summary}"}] + tail
        self.compactions += 1

    async def _complete(self, prompt: str) -> str:
        payload = {"model": self.cfg.model, "messages": [{"role": "user", "content": prompt}],
                   "temperature": 0.2, "stream": False}
        headers = {"Authorization": f"Bearer {self.cfg.api_key}",
                   "Content-Type": "application/json", **self.cfg.headers}
        async with httpx.AsyncClient(timeout=60.0) as client:
            r = await client.post(f"{self.cfg.base_url}/chat/completions", json=payload,
                                  headers=headers)
            r.raise_for_status()
            return str(r.json()["choices"][0]["message"].get("content") or "")

    def _persist(self) -> None:
        from . import sessions

        last = ""
        for m in reversed(self.messages):
            c = m.get("content")
            if isinstance(c, str):
                last = c
            elif isinstance(c, list):
                last = " ".join(p.get("text", "") for p in c if p.get("type") == "text")
            if last:
                break
        sessions.save({"id": self.session_id, "title": self.title,
                       "updated": 0, "turns": self.turns, "summary": self.summary,
                       "preview": last[:120], "messages": self.messages})

    def _sanitize(self, messages: list[dict[str, Any]]) -> list[dict[str, Any]]:
        """保证 tool_calls 与 tool 响应严格配对。

        OpenAI 兼容接口的硬约束：每条 role=tool 必须是某条 assistant.tool_calls
        的响应。压缩上下文、生成器被取消、会话从磁盘恢复，都可能把这一对切断，
        接口就会报 400: "Messages with role 'tool' must be a response to a
        preceding message with 'tool_calls'"。这里在发送前统一兜底。
        """
        out: list[dict[str, Any]] = []
        pending: list[str] = []

        def flush() -> None:
            for tid in list(pending):
                out.append({"role": "tool", "tool_call_id": tid,
                            "content": '{"ok": false, "error": "本次调用被中断，没有返回结果"}'})
            pending.clear()

        for m in messages:
            role = m.get("role")
            if role == "tool":
                tid = m.get("tool_call_id")
                if tid in pending:      # 有主才留，孤儿丢弃
                    pending.remove(tid)
                    out.append(m)
                continue
            if pending:                 # 上一条工具调用还没响应就换人了，先补齐
                flush()
            if role == "assistant" and m.get("tool_calls"):
                pending.extend(tc.get("id") for tc in m["tool_calls"] if tc.get("id"))
            out.append(m)
        if pending:
            flush()
        return out

    def _wire(self, messages: list[dict[str, Any]]) -> list[dict[str, Any]]:
        """把本地图片路径换成 data URL，并做协议兜底。"""
        messages = self._sanitize(messages)
        out = []
        for m in messages:
            c = m.get("content")
            if isinstance(c, list):
                parts = []
                for part in c:
                    if part.get("type") == "image_path":
                        path = part.get("path")
                        if path and os.path.exists(path):
                            parts.append({"type": "image_url",
                                          "image_url": {"url": _data_url(path)}})
                    else:
                        parts.append(part)
                m = {**m, "content": parts}
            out.append(m)
        return out

    # ---------- 内部 ----------
    async def _maybe_preview(self, name: str, args: dict[str, Any],
                             result: dict[str, Any]) -> dict[str, Any]:
        """写操作后自动渲染该页，把 PNG 与体检结果塞进工具返回值。"""
        if not result.get("ok") or name in ("render_slide", "render_deck", "lint_deck"):
            return result
        slide = result.get("slide") or args.get("slide")
        if not slide:
            return result
        try:
            prev = await asyncio.to_thread(run_tool, self.ctx, "render_slide", {"slide": int(slide)})
            if prev.get("ok"):
                self.last_preview = prev.get("image")
                result["preview"] = prev.get("image")
                result["lint"] = {"issue_count": prev.get("issue_count", 0),
                                  "has_error": prev.get("has_error", False),
                                  "issues": (prev.get("issues") or [])[:6]}
        except Exception as exc:  # noqa: BLE001 - 预览失败不应中断对话
            result["preview_error"] = str(exc)
        return result

    async def _stream_once(self) -> AsyncIterator[dict[str, Any]]:
        payload = {
            "model": self.cfg.model,
            "messages": self._wire(self.messages),
            "tools": openai_tools(),
            "tool_choice": "auto",
            "temperature": self.cfg.temperature,
            "stream": True,
        }
        headers = {"Authorization": f"Bearer {self.cfg.api_key}",
                   "Content-Type": "application/json", **self.cfg.headers}
        text_parts: list[str] = []
        calls: dict[int, dict[str, Any]] = {}
        async with httpx.AsyncClient(timeout=180.0) as client:
            async with client.stream("POST", f"{self.cfg.base_url}/chat/completions",
                                     json=payload, headers=headers) as resp:
                if resp.status_code >= 400:
                    body = (await resp.aread()).decode("utf-8", "ignore")[:500]
                    yield {"type": "error", "message": f"模型接口 {resp.status_code}: {body}"}
                    yield {"type": "done"}
                    return
                async for line in resp.aiter_lines():
                    if not line or not line.startswith("data:"):
                        continue
                    data = line[5:].strip()
                    if data == "[DONE]":
                        break
                    try:
                        chunk = json.loads(data)
                    except json.JSONDecodeError:
                        continue
                    choices = chunk.get("choices") or []
                    if not choices:
                        continue
                    delta = choices[0].get("delta") or {}
                    if delta.get("content"):
                        text_parts.append(delta["content"])
                        yield {"type": "text", "delta": delta["content"]}
                    for tc in delta.get("tool_calls") or []:
                        idx = int(tc.get("index", 0))
                        slot = calls.setdefault(idx, {"id": "", "type": "function",
                                                      "function": {"name": "", "arguments": ""}})
                        if tc.get("id"):
                            slot["id"] = tc["id"]
                        fn = tc.get("function") or {}
                        if fn.get("name"):
                            slot["function"]["name"] += fn["name"]
                        if fn.get("arguments"):
                            slot["function"]["arguments"] += fn["arguments"]
        ordered = [calls[k] for k in sorted(calls)]
        assistant: dict[str, Any] = {"role": "assistant",
                                     "content": "".join(text_parts) or None}
        if ordered:
            assistant["tool_calls"] = ordered
        yield {"type": "_final", "assistant": assistant, "tool_calls": ordered}

    async def _mock_turn(self) -> AsyncIterator[dict[str, Any]]:
        """没有 API Key 时的演示脚本：跑通 UI 与工具链路。"""
        plan = [
            ("list_styles", {}),
            ("get_deck_info", {}),
            ("apply_style_slide", {"style": "midnight-executive", "layout": "cover",
                                   "content": {"kicker": "DEMO", "title": "没有 Key 也能跑",
                                               "subtitle": "这是本地脚本演示，填好 API Key 后就是真模型在操作"}}),
            ("apply_style_slide", {"style": "consulting-navy", "layout": "kpi",
                                   "content": {"title": "工具链验证",
                                               "items": [{"value": "47", "label": "个工具"},
                                                         {"value": "14", "label": "种版式"},
                                                         {"value": "6", "label": "套风格"}]}}),
            ("render_deck", {"width": 960, "cols": 2}),
        ]
        yield {"type": "text", "delta": "（演示模式）我先看一下可用的风格和当前文稿……\n\n"}
        await asyncio.sleep(0)
        for i, (name, args) in enumerate(plan):
            call_id = f"mock_{i}"
            yield {"type": "text", "delta": f"调用 `{name}`。\n"}
            yield {"type": "tool_call", "id": call_id, "name": name, "args": args}
            result = await asyncio.to_thread(run_tool, self.ctx, name, args)
            result = await self._maybe_preview(name, args, result)
            yield {"type": "tool_result", "id": call_id, "name": name, "result": result}
        yield {"type": "text", "delta": "\n演示完成。接入真实模型后，这里会是模型自己编排的步骤。"}
        self.messages.append({"role": "assistant", "content":
                              "（演示模式）执行了 list_styles → get_deck_info → 两次 apply_style_slide → render_deck。"})
        yield {"type": "done"}


def _data_url(path: str) -> str:
    import base64
    with open(path, "rb") as fh:
        raw = fh.read()
    return "data:image/png;base64," + base64.b64encode(raw).decode()
