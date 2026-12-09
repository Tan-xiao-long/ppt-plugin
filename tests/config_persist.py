"""验证 Key 持久化：写入 -> 落盘 -> （外部重启服务后）读取 -> 清空。"""
import json
import os
import sys

import httpx

c = httpx.Client(base_url="http://127.0.0.1:8765", timeout=30)
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CFG = os.path.join(ROOT, "config.json")

action = sys.argv[1] if len(sys.argv) > 1 else "set"

if action == "set":
    c.post("/api/config", json={"api_key": "sk-test-abcdef123456"})
    pub = c.get("/api/config").json()
    print("api  ->", {k: pub[k] for k in ("has_key", "key_hint", "mock")})
    disk = json.load(open(CFG, encoding="utf-8"))
    print("disk -> api_key:", repr(disk.get("api_key")), "| model:", disk.get("model"))
    print("base_url:", disk.get("base_url"), "| context:", disk.get("context"))
elif action == "check":
    pub = c.get("/api/config").json()
    print("after restart ->", {k: pub[k] for k in ("has_key", "key_hint", "mock", "model")})
elif action == "clear":
    c.post("/api/config", json={"api_key": ""})
    pub = c.get("/api/config").json()
    print("cleared ->", {k: pub[k] for k in ("has_key", "mock")})
