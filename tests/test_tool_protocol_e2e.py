"""端到端：在严格校验的假模型下跑多轮工具调用，确认不再出现 400。"""
import json
import os
import time

import httpx

BASE = "http://127.0.0.1:8765"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CFG = os.path.join(ROOT, "config.json")


def main() -> int:
    backup = open(CFG, encoding="utf-8").read() if os.path.exists(CFG) else "{}"

    c = httpx.Client(base_url=BASE, timeout=180)
    # 指向假模型，并把上下文预算压得很低，强制多轮压缩
    c.post("/api/config", json={"base_url": "http://127.0.0.1:8899/v1",
                                "api_key": "test-key", "model": "fake-model"})
    cfg = json.loads(open(CFG, encoding="utf-8").read())
    cfg.setdefault("context", {})["max_chars"] = 700
    json.dump(cfg, open(CFG, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    c.post("/api/config", json={"model": "fake-model"})

    errors, tool_calls, done = [], 0, False
    for turn in range(4):
        with c.stream("POST", "/api/chat",
                      json={"text": f"第{turn + 1}轮：做一页封面再改一版"}) as r:
            for line in r.iter_lines():
                if not line.startswith("data:"):
                    continue
                try:
                    ev = json.loads(line[5:].strip())
                except json.JSONDecodeError:
                    continue
                if ev.get("type") == "error":
                    errors.append(ev["message"])
                elif ev.get("type") == "tool_call":
                    tool_calls += 1
                elif ev.get("type") == "done":
                    done = True

    ctx = c.get("/api/context").json()
    print("tool calls:", tool_calls, "| done:", done,
          "| compactions:", ctx["compactions"], "| chars:", ctx["chars"])
    if errors:
        print("ERRORS:")
        for e in errors[:3]:
            print("  ", e[:160])
    ok = not errors and done and tool_calls > 0
    print("PASS" if ok else "FAIL")

    # 复原配置
    open(CFG, "w", encoding="utf-8").write(backup)
    c.post("/api/config", json={"base_url": json.loads(backup).get("base_url"),
                                "model": json.loads(backup).get("model")})
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
