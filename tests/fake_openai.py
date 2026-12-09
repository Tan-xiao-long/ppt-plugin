"""假的 OpenAI 兼容端点：用来验证 llm.py 的流式解析与工具循环。

第一轮返回一个 apply_style_slide 的 tool_call，第二轮返回纯文本。
"""
import json
import time

from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse, StreamingResponse

app = FastAPI()


def chunk(delta: dict, finish=None) -> str:
    payload = {"id": "chatcmpl-fake", "object": "chat.completion.chunk",
               "model": "fake-model",
               "choices": [{"index": 0, "delta": delta, "finish_reason": finish}]}
    return f"data: {json.dumps(payload, ensure_ascii=False)}\n\n"


@app.post("/v1/chat/completions")
async def completions(request: Request):
    body = await request.json()
    messages = body.get("messages", [])

    # 像真接口一样校验 tool_calls / tool 配对，不合法就 400
    pending = set()
    for i, m in enumerate(messages):
        role = m.get("role")
        if role == "tool":
            tid = m.get("tool_call_id")
            if tid not in pending:
                return JSONResponse(status_code=400, content={"error": {
                    "message": "Messages with role 'tool' must be a response to a "
                               "preceding message with 'tool_calls'",
                    "type": "invalid_request_error", "index": i}})
            pending.discard(tid)
        else:
            if pending:
                return JSONResponse(status_code=400, content={"error": {
                    "message": "Messages with role 'tool' must be a response to a "
                               "preceding message with 'tool_calls'",
                    "type": "invalid_request_error", "index": i}})
        if role == "assistant" and m.get("tool_calls"):
            pending = {tc.get("id") for tc in m["tool_calls"]}
    if pending:
        return JSONResponse(status_code=400, content={"error": {
            "message": "Messages with role 'tool' must be a response to a "
                       "preceding message with 'tool_calls'",
            "type": "invalid_request_error", "index": len(messages)}})

    has_tool_result = any(m.get("role") == "tool" for m in messages)

    def gen():
        if not has_tool_result:
            args = json.dumps({
                "style": "tech-grid", "layout": "cover",
                "content": {"kicker": "FAKE MODEL", "title": "流式解析验证",
                            "subtitle": "这条 tool_call 是假端点分片吐出来的"},
            }, ensure_ascii=False)
            yield chunk({"role": "assistant", "content": ""})
            yield chunk({"tool_calls": [{"index": 0, "id": "call_abc", "type": "function",
                                         "function": {"name": "apply_style_slide", "arguments": ""}}]})
            # 故意把参数切成多片，模拟真实流式
            for i in range(0, len(args), 40):
                yield chunk({"tool_calls": [{"index": 0,
                                             "function": {"arguments": args[i:i + 40]}}]})
                time.sleep(0.01)
            yield chunk({}, finish="tool_calls")
        else:
            for piece in ["收到。", "已经按 tech-grid 风格生成封面，", "并自动渲染回传了版面体检结果。"]:
                yield chunk({"content": piece})
                time.sleep(0.02)
            yield chunk({}, finish="stop")
        yield "data: [DONE]\n\n"

    return StreamingResponse(gen(), media_type="text/event-stream")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8899, log_level="error")
