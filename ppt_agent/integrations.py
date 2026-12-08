"""外部能力接口：联网搜索 + AI 生图。

默认都是 none（不联网），在 config.json 里配了 provider 才会真调用；
provider 设为 mock 时返回假数据，方便在没有 Key 的环境里跑通链路。
"""
from __future__ import annotations

import base64
import json
import os
import tempfile
import uuid
from typing import Any

import httpx

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG = os.path.join(BASE, "config.json")
TMP = os.path.join(tempfile.gettempdir(), "ppt_agent_media")
os.makedirs(TMP, exist_ok=True)


class IntegrationError(RuntimeError):
    pass


def _cfg() -> dict[str, Any]:
    data: dict[str, Any] = {}
    if os.path.exists(CONFIG):
        try:
            with open(CONFIG, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except Exception:  # noqa: BLE001
            data = {}
    return data


def _section(name: str) -> dict[str, Any]:
    cfg = _cfg().get(name) or {}
    if not isinstance(cfg, dict):
        cfg = {}
    env_prefix = "PPT_AGENT_" + name.upper() + "_"
    cfg.setdefault("provider", os.environ.get(env_prefix + "PROVIDER", "none"))
    cfg.setdefault("api_key", os.environ.get(env_prefix + "API_KEY", ""))
    cfg.setdefault("base_url", os.environ.get(env_prefix + "BASE_URL", ""))
    return cfg


# ---------------------------------------------------------------- 搜索
def web_search(query: str, count: int = 5) -> dict[str, Any]:
    cfg = _section("search")
    provider = str(cfg.get("provider", "none")).lower()
    if provider in ("none", "", "off"):
        raise IntegrationError(
            "联网搜索未启用：在 config.json 的 search.provider 里配置 tavily / serper / mock")
    if provider == "mock":
        return {"provider": "mock", "query": query, "results": [
            {"title": f"{query} · 概览", "url": "https://example.com/overview",
             "snippet": f"这是关于「{query}」的模拟结果，用于在没有 API Key 时验证链路。"},
            {"title": f"{query} · 数据", "url": "https://example.com/data",
             "snippet": "模拟数据条目：2025 年同比增长 23%，样本 1200 份。"},
        ][:max(1, int(count))]}

    key = str(cfg.get("api_key", ""))
    timeout = float(cfg.get("timeout", 20))
    try:
        if provider == "tavily":
            r = httpx.post("https://api.tavily.com/search",
                           json={"api_key": key, "query": query, "max_results": int(count)},
                           timeout=timeout)
            r.raise_for_status()
            items = r.json().get("results", [])
            results = [{"title": i.get("title", ""), "url": i.get("url", ""),
                        "snippet": i.get("content", "")} for i in items]
        elif provider == "serper":
            r = httpx.post("https://google.serper.dev/search",
                           headers={"X-API-KEY": key, "Content-Type": "application/json"},
                           json={"q": query, "num": int(count)}, timeout=timeout)
            r.raise_for_status()
            items = r.json().get("organic", [])
            results = [{"title": i.get("title", ""), "url": i.get("link", ""),
                        "snippet": i.get("snippet", "")} for i in items]
        else:
            raise IntegrationError(f"未知搜索 provider: {provider}")
    except httpx.HTTPError as exc:
        raise IntegrationError(f"搜索请求失败：{exc}") from None
    return {"provider": provider, "query": query, "results": results[:max(1, int(count))]}


# ---------------------------------------------------------------- 生图
def generate_image(prompt: str, width: int = 1280, height: int = 720,
                   style: str | None = None, out_path: str | None = None) -> dict[str, Any]:
    cfg = _section("image")
    provider = str(cfg.get("provider", "none")).lower()
    if provider in ("none", "", "off"):
        raise IntegrationError(
            "AI 生图未启用：在 config.json 的 image.provider 里配置 openai / stability / mock")
    out = out_path or os.path.join(TMP, f"img-{uuid.uuid4().hex[:8]}.png")

    if provider == "mock":
        _mock_image(prompt, width, height, out)
        return {"provider": "mock", "path": out, "prompt": prompt}

    key = str(cfg.get("api_key", ""))
    timeout = float(cfg.get("timeout", 120))
    try:
        if provider == "openai":
            base = str(cfg.get("base_url") or "https://api.openai.com/v1").rstrip("/")
            model = cfg.get("model") or "gpt-image-1"
            r = httpx.post(f"{base}/images/generations",
                           headers={"Authorization": f"Bearer {key}"},
                           json={"model": model, "prompt": prompt,
                                 "size": f"{int(width)}x{int(height)}", "n": 1},
                           timeout=timeout)
            r.raise_for_status()
            data = r.json()["data"][0]
            if data.get("b64_json"):
                with open(out, "wb") as fh:
                    fh.write(base64.b64decode(data["b64_json"]))
            elif data.get("url"):
                img = httpx.get(data["url"], timeout=timeout)
                img.raise_for_status()
                with open(out, "wb") as fh:
                    fh.write(img.content)
            else:
                raise IntegrationError("返回里没有图片数据")
        elif provider == "stability":
            base = str(cfg.get("base_url") or "https://api.stability.ai").rstrip("/")
            r = httpx.post(f"{base}/v2beta/stable-image/generate/core",
                           headers={"Authorization": f"Bearer {key}", "Accept": "image/*"},
                           files={"prompt": (None, prompt), "output_format": (None, "png")},
                           timeout=timeout)
            r.raise_for_status()
            with open(out, "wb") as fh:
                fh.write(r.content)
        else:
            raise IntegrationError(f"未知生图 provider: {provider}")
    except httpx.HTTPError as exc:
        raise IntegrationError(f"生图请求失败：{exc}") from None
    return {"provider": provider, "path": out, "prompt": prompt,
            "bytes": os.path.getsize(out) if os.path.exists(out) else 0}


def _mock_image(prompt: str, width: int, height: int, out: str) -> None:
    """没有 Key 时的占位图：渐变底 + 提示词首行。"""
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (int(width), int(height)), "#12233A")
    draw = ImageDraw.Draw(img)
    for y in range(int(height)):
        t = y / max(1, int(height) - 1)
        draw.line([(0, y), (int(width), y)],
                  fill=(int(18 + 40 * t), int(35 + 60 * t), int(58 + 90 * t)))
    text = (prompt[:40] + "…") if len(prompt) > 40 else prompt
    draw.rectangle([24, int(height) - 96, int(width) - 24, int(height) - 24], fill="#00000066")
    draw.text((40, int(height) - 76), f"[mock image] {text}", fill="#FFFFFF")
    img.save(out, "PNG")
