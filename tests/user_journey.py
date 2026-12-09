"""用户视角的端到端验收。

模拟一个真实用户从「打开 PowerPoint」到「改完一页」的全过程，
并把之前踩过的坑都变成断言（断连、服务残留、Key 丢失、空白页、面板起不来）。
"""
import base64
import json
import os
import socket
import subprocess
import sys
import time

import httpx

BASE = "http://127.0.0.1:8765"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
results = []


def check(name, fn):
    try:
        ok, detail = fn()
    except Exception as exc:  # noqa: BLE001
        ok, detail = False, f"{type(exc).__name__}: {exc}"
    results.append((name, ok, detail))
    print(("PASS " if ok else "FAIL ") + name + ("  — " + detail if detail else ""))
    return ok


def port(host="127.0.0.1", p=8765, timeout=0.4):
    s = socket.socket()
    s.settimeout(timeout)
    try:
        s.connect((host, p))
        return True
    except OSError:
        return False
    finally:
        s.close()


def py_procs():
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
         "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | Measure-Object | "
         "Select-Object -ExpandProperty Count"],
        capture_output=True, text=True).stdout.strip()
    return int(out or 0)


def kill_servers():
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
                    "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | "
                    "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"],
                   capture_output=True)


def kill_ppt():
    subprocess.run(["taskkill", "/F", "/IM", "POWERPNT.EXE"], capture_output=True)
    time.sleep(2)


def ppt_procs():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE"],
                         capture_output=True, text=True).stdout
    return out.count("POWERPNT")


# ---------------------------------------------------------------- 场景
def scenario_env():
    checks = []
    if not os.path.exists(os.path.join(ROOT, "python_path.txt")):
        checks.append("缺少 python_path.txt")
    import winreg
    try:
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\PowerPoint\Addins\PptAgent.Connect")
        lb = winreg.QueryValueEx(k, "LoadBehavior")[0]
        if lb != 3:
            checks.append(f"LoadBehavior={lb}")
    except OSError:
        checks.append("加载项未注册")
    return (not checks), "; ".join(checks) or "加载项已注册"


def scenario_lifecycle():
    kill_servers()
    time.sleep(1)
    if port():
        return False, "服务残留，未能清空"
    import win32com.client as w
    app = w.Dispatch("PowerPoint.Application")
    obj = app.COMAddIns("PptAgent.Connect").Object
    obj.ShowPane()
    started = None
    for i in range(60):
        if port():
            started = i * 0.5
            break
        time.sleep(0.5)
    if started is None:
        return False, "点开面板 30s 内服务未起来"
    if py_procs() != 1:
        return False, f"服务进程数={py_procs()}"
    time.sleep(6)
    obj.ClosePane()
    time.sleep(5)
    if port():
        return False, "关掉面板后服务还在"
    if py_procs() != 0:
        return False, f"关掉面板后残留进程 {py_procs()}"
    return True, f"{started:.1f}s 起来，关闭后干净退出"


def scenario_reopen():
    import win32com.client as w
    app = w.Dispatch("PowerPoint.Application")
    obj = app.COMAddIns("PptAgent.Connect").Object
    obj.ShowPane()
    for _ in range(40):
        if port():
            break
        time.sleep(0.5)
    time.sleep(3)
    n = py_procs()
    obj.ClosePane()
    time.sleep(5)
    return n == 1 and not port(), f"第二次打开进程数={n}"


def ensure_service(wait=40):
    """面板关掉后服务也会退出；后续 HTTP 场景前需要重新拉起。"""
    if port():
        return True
    import win32com.client as w
    app = w.Dispatch("PowerPoint.Application")
    app.COMAddIns("PptAgent.Connect").Object.ShowPane()
    for _ in range(int(wait / 0.5)):
        if port():
            return True
        time.sleep(0.5)
    return False


def scenario_reconnect():
    if not ensure_service():
        return False, "服务没能拉起来"
    kill_ppt()
    c = httpx.Client(base_url=BASE, timeout=60)
    h = c.get("/api/health").json()
    if h.get("connected"):
        return False, "PPT 已关但 health 仍报连接"
    if ppt_procs() != 0:
        return False, "健康检查把 PPT 拉起来了（不该）"
    t0 = time.time()
    st = c.get("/api/state").json()
    if not st.get("ok"):
        return False, f"重连失败：{st.get('error')}"
    return True, f"{time.time() - t0:.1f}s 自动重连并拉起 PPT"


def scenario_chat():
    if not ensure_service():
        return False, "服务没能拉起来"
    c = httpx.Client(base_url=BASE, timeout=180)
    before = c.get("/api/state").json().get("slide_count", 0)
    tools, previews = [], []
    with c.stream("POST", "/api/chat", json={"text": "用午夜商务做一页封面，标题：验收测试"}) as r:
        for line in r.iter_lines():
            if not line.startswith("data:"):
                continue
            try:
                ev = json.loads(line[5:].strip())
            except json.JSONDecodeError:
                continue
            if ev.get("type") == "tool_call":
                tools.append(ev["name"])
            if ev.get("type") == "tool_result":
                res = ev.get("result") or {}
                if res.get("preview"):
                    previews.append(res["preview"])
    after = c.get("/api/state").json().get("slide_count", 0)
    if not tools:
        return False, "没有触发任何工具"
    if after <= before:
        return False, f"页数没有增加：{before} -> {after}"
    if not previews:
        return False, "没有回传预览图"
    if not os.path.exists(previews[-1]) or os.path.getsize(previews[-1]) < 5000:
        return False, "预览图不存在或过小"
    return True, f"{len(tools)} 次工具调用，页数 {before}->{after}，预览 {os.path.getsize(previews[-1]) // 1024}KB"


def scenario_sessions():
    c = httpx.Client(base_url=BASE, timeout=30)
    lst = c.get("/api/sessions").json()
    if not lst["sessions"]:
        return False, "没有历史会话"
    sid = lst["sessions"][0]["id"]
    used = c.post(f"/api/sessions/{sid}/use").json()
    return bool(used.get("ok")), f"{len(lst['sessions'])} 个会话，切换正常"


def scenario_upload():
    c = httpx.Client(base_url=BASE, timeout=30)
    png = base64.b64encode(bytes.fromhex(
        "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
        "0000000a49444154789c6360000002000100ffff03000006000557bfabd40000000049454e44ae426082")).decode()
    up = c.post("/api/upload", json={"name": "t.png", "data": "data:image/png;base64," + png}).json()
    if not up.get("ok"):
        return False, up
    r = c.get(up["url"])
    return r.status_code == 200, f"{r.headers.get('content-type')}"


def scenario_config():
    c = httpx.Client(base_url=BASE, timeout=30)
    cfg = c.get("/api/config").json()
    if not cfg.get("has_key"):
        return True, "SKIP：当前未配置 Key（处于演示模式）"
    c.post("/api/config", json={"model": cfg.get("model")})   # 留空 Key 不应清掉
    cfg2 = c.get("/api/config").json()
    return cfg2.get("has_key"), f"Key 尾号 {cfg2.get('key_hint')}，留空保存后仍在"


def scenario_context():
    c = httpx.Client(base_url=BASE, timeout=30)
    ctx = c.get("/api/context").json()
    return ctx["chars"] <= ctx["max_chars"] * 1.2, f"{ctx['chars']}/{ctx['max_chars']}，压缩 {ctx['compactions']} 次"


def main():
    print("=== PPT Agent 用户验收 ===\n")
    check("A1 环境与注册", scenario_env)
    check("A2 点开即启动 / 关闭即退出", scenario_lifecycle)
    check("A3 二次打开不残留", scenario_reopen)
    check("B1 PPT 关闭后 health 不误拉进程", scenario_reconnect)
    check("C1 一句话生成整页并回传预览", scenario_chat)
    check("C2 历史会话可切换", scenario_sessions)
    check("C3 图片上传可访问", scenario_upload)
    check("D1 Key 持久化（留空不清空）", scenario_config)
    check("D2 上下文预算", scenario_context)

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n=== {passed}/{len(results)} 通过 ===")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
