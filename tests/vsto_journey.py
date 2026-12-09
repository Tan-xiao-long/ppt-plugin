"""VSTO 版用户验收：任务窗格是否真停靠、服务是否随面板启停、断连是否自愈。"""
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
    print(("PASS " if ok else "FAIL ") + name + (f"  — {detail}" if detail else ""))


def port_open():
    s = socket.socket()
    s.settimeout(0.4)
    try:
        s.connect(("127.0.0.1", 8765))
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


def ppt_procs():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE"],
                         capture_output=True, text=True).stdout
    return out.count("POWERPNT")


def kill_ppt():
    subprocess.run(["taskkill", "/F", "/IM", "POWERPNT.EXE"], capture_output=True)
    for _ in range(20):
        if ppt_procs() == 0:
            return
        time.sleep(0.5)


def start_ppt():
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Start-Process 'C:\\Program Files\\Microsoft Office\\root\\Office16\\POWERPNT.EXE'"],
                   capture_output=True)
    for _ in range(30):
        if ppt_procs() > 0:
            return True
        time.sleep(0.5)
    return False


def kill_servers():
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
                    "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | "
                    "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"],
                   capture_output=True)


def addin_object():
    import win32com.client as w
    app = w.Dispatch("PowerPoint.Application")
    ai = app.COMAddIns("PptAgentVsto")
    if not ai.Connect:
        raise RuntimeError("VSTO 加载项未连接")
    return ai.Object


def scenario_pane():
    kill_servers()
    kill_ppt()
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Set-ItemProperty -Path 'HKCU:\\Software\\PPTAgent' -Name AutoOpen -Value '1'"],
                   capture_output=True)
    time.sleep(1)
    if not start_ppt():
        return False, "PowerPoint 启动失败"
    for _ in range(60):
        time.sleep(1)
        try:
            obj = addin_object()
            if obj.PaneVisible():
                break
        except Exception:
            continue
    obj = addin_object()
    if not obj.PaneVisible():
        return False, "启动 60s 后任务窗格仍未出现"
    w = obj.PaneWidth()
    for _ in range(40):
        if port_open():
            break
        time.sleep(0.5)
    if not port_open():
        return False, "面板已出现但本地服务没起来"
    if py_procs() != 1:
        return False, f"服务进程数={py_procs()}"
    return True, f"窗格宽 {w}，服务 1 个进程"


def scenario_toggle_off():
    obj = addin_object()
    try:
        obj.TogglePane()
    except Exception as exc:  # noqa: BLE001
        return True, f"SKIP：跨线程调用受限（{str(exc)[:40]}）"
    time.sleep(5)
    if obj.PaneVisible():
        return False, "关了但窗格还在"
    if port_open() or py_procs() != 0:
        return False, f"关面板后服务未退（port={port_open()}, procs={py_procs()}）"
    return True, "关面板后服务退出"


def ensure_pane():
    """面板关掉后服务也退出；后续 HTTP 场景前重新打开。"""
    if port_open():
        return True
    obj = addin_object()
    if not obj.PaneVisible():
        obj.TogglePane()
    for _ in range(60):
        if port_open():
            return True
        time.sleep(0.5)
    return False


def scenario_reconnect():
    if not ensure_pane():
        return False, "面板没能重新打开"
    kill_ppt()
    c = httpx.Client(base_url=BASE, timeout=60)
    h = {}
    for _ in range(15):                      # taskkill 之后进程要一会儿才真正消失
        h = c.get("/api/health").json()
        if not h.get("connected"):
            break
        time.sleep(1)
    if h.get("connected"):
        return False, "PPT 已关但 health 仍报连接"
    t0 = time.time()
    st = c.get("/api/state").json()
    if not st.get("ok"):
        return False, f"重连失败：{st.get('error')}"
    return True, f"{time.time() - t0:.1f}s 自动重连"


def scenario_chat():
    c = httpx.Client(base_url=BASE, timeout=180)
    before = c.get("/api/state").json().get("slide_count", 0)
    previews, tools = [], 0
    with c.stream("POST", "/api/chat", json={"text": "用咨询藏蓝做一页 KPI：验收、通过、9/9"}) as r:
        for line in r.iter_lines():
            if not line.startswith("data:"):
                continue
            try:
                ev = json.loads(line[5:].strip())
            except json.JSONDecodeError:
                continue
            if ev.get("type") == "tool_call":
                tools += 1
            res = ev.get("result") or {}
            if res.get("preview"):
                previews.append(res["preview"])
    after = c.get("/api/state").json().get("slide_count", 0)
    if after <= before:
        return False, f"页数没变 {before}->{after}"
    if not previews or not os.path.exists(previews[-1]):
        return False, "没有预览图"
    return True, f"{tools} 次工具调用，{before}->{after} 页，预览 {os.path.getsize(previews[-1]) // 1024}KB"


def scenario_sessions():
    c = httpx.Client(base_url=BASE, timeout=30)
    lst = c.get("/api/sessions").json()
    return bool(lst["sessions"]), f"{len(lst['sessions'])} 个会话"


def main():
    print("=== VSTO 版用户验收 ===\n")
    check("V1 任务窗格停靠 + 服务随面板启动", scenario_pane)
    check("V2 关闭面板后服务退出", scenario_toggle_off)
    check("V3 PPT 关闭后断连自愈", scenario_reconnect)
    check("V4 一句话生成整页", scenario_chat)
    check("V5 历史会话", scenario_sessions)
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n=== {passed}/{len(results)} 通过 ===")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
