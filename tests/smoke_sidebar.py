"""侧边栏后端验证：图片上传、带图对话、会话恢复、上下文压缩。"""
import base64
import json
import os
import sys

import httpx

BASE = "http://127.0.0.1:8765"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IMG = os.path.join(ROOT, "tests", "out", "v3-chart.png")

c = httpx.Client(base_url=BASE, timeout=120)


def jget(path):
    return c.get(path).json()


def jpost(path, payload=None):
    return c.post(path, json=payload or {}).json()


print("== upload ==")
data_url = "data:image/png;base64," + base64.b64encode(open(IMG, "rb").read()).decode()
up = jpost("/api/upload", {"name": "chart.png", "data": data_url})
print("upload:", up.get("ok"), up.get("url"))
print("serve:", c.get(up["url"]).status_code, c.get(up["url"]).headers.get("content-type"))

print("== chat with image ==")
r = c.post("/api/chat", json={"text": "参考这张图，做一页 KPID 数据页", "images": [up["path"]]})
events = [line for line in r.text.splitlines() if line.startswith("data:")]
print(f"events={len(events)}")
print("done:", any('"done"' in e for e in events))
ctx = jget("/api/context")
print("context:", {k: ctx[k] for k in ("turns", "chars", "compactions")})

print("== sessions ==")
sess = jget("/api/sessions")
print("count:", len(sess["sessions"]), "current:", sess["current"])
first = sess["sessions"][0]["id"]
print("new session:", jpost("/api/sessions/new")["id"])
used = jpost(f"/api/sessions/{first}/use")
print("restored:", used["id"], "messages:", len(used.get("messages", [])))

print("== compaction ==")
cfg_path = os.path.join(ROOT, "config.json")
cfg = json.load(open(cfg_path, encoding="utf-8"))
cfg.setdefault("context", {})["max_chars"] = 900
json.dump(cfg, open(cfg_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
c.post("/api/config", json={"model": cfg.get("model")})  # 触发配置重载
r = c.post("/api/chat", json={"text": "再补一页流程图，说明侧边栏的三块能力"})
ctx = jget("/api/context")
print("after:", {k: ctx[k] for k in ("turns", "chars", "compactions")}, "summary:", ctx["has_summary"])

cfg["context"]["max_chars"] = 48000
json.dump(cfg, open(cfg_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print("config restored")
