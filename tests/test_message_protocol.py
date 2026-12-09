"""复现并验证：压缩/中断后不能产生「孤儿 tool 消息」。

OpenAI 兼容协议要求：每一条 role=tool 都必须对应前一条 assistant.tool_calls 里
的某个 id，否则接口直接 400。
"""
import sys

sys.path.insert(0, ".")

from ppt_agent.llm import Agent, Config


class FakePPT:
    """只要能构造 Agent 就行，不发真实 COM 调用。"""


def build(messages):
    a = Agent(FakePPT(), Config({"mock": True, "context": {"max_chars": 50}}))
    a.messages = messages
    return a


def valid(msgs):
    """按协议检查：返回第一个违规描述，全部合法返回 None。"""
    pending = set()
    for i, m in enumerate(msgs):
        role = m.get("role")
        if role == "tool":
            tid = m.get("tool_call_id")
            if tid not in pending:
                return f"#{i} tool({tid}) 前面没有对应的 tool_calls"
            pending.discard(tid)
        else:
            if pending:
                return f"#{i} {role} 之前还有 {len(pending)} 个未响应的 tool_calls"
        if role == "assistant" and m.get("tool_calls"):
            pending = {tc.get("id") for tc in m["tool_calls"]}
    if pending:
        return f"结尾仍有 {len(pending)} 个未响应的 tool_calls"
    return None


cases = {
    "正常一轮": [
        {"role": "system", "content": "s"},
        {"role": "user", "content": "u"},
        {"role": "assistant", "content": None, "tool_calls": [
            {"id": "c1", "type": "function", "function": {"name": "f", "arguments": "{}"}}]},
        {"role": "tool", "tool_call_id": "c1", "content": "{}"},
        {"role": "assistant", "content": "done"},
    ],
    "压缩把 assistant 切掉（复现 bug）": [
        {"role": "system", "content": "s"},
        {"role": "user", "content": "u"},
        {"role": "tool", "tool_call_id": "c1", "content": "{}"},
        {"role": "assistant", "content": "done"},
    ],
    "中断：有 tool_calls 没有响应": [
        {"role": "system", "content": "s"},
        {"role": "user", "content": "u"},
        {"role": "assistant", "content": None, "tool_calls": [
            {"id": "c1", "type": "function", "function": {"name": "f", "arguments": "{}"}}]},
        {"role": "user", "content": "继续"},
    ],
    "重复 tool 响应": [
        {"role": "system", "content": "s"},
        {"role": "assistant", "content": None, "tool_calls": [
            {"id": "c1", "type": "function", "function": {"name": "f", "arguments": "{}"}}]},
        {"role": "tool", "tool_call_id": "c1", "content": "{}"},
        {"role": "tool", "tool_call_id": "c1", "content": "{}"},
    ],
}

ok = True
for name, msgs in cases.items():
    a = build(msgs)
    before = valid(msgs)
    fixed = a._sanitize(msgs)
    after = valid(fixed)
    status = "PASS" if after is None else "FAIL"
    if after is not None:
        ok = False
    print(f"{status} {name}: 修复前={before or '合法'} -> 修复后={after or '合法'} "
          f"(条数 {len(msgs)}->{len(fixed)})")

print("\n全部通过" if ok else "\n仍有问题")
sys.exit(0 if ok else 1)
