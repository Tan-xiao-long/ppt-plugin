"""验证「点开才启动、关掉就退出」的服务生命周期。"""
import subprocess
import time

import win32com.client as w


def py_procs():
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
         "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | Measure-Object | "
         "Select-Object -ExpandProperty Count"],
        capture_output=True, text=True).stdout.strip()
    return int(out or 0)


def port_open():
    import socket
    s = socket.socket()
    s.settimeout(0.5)
    try:
        s.connect(("127.0.0.1", 8765))
        return True
    except OSError:
        return False
    finally:
        s.close()


# 先清理：杀掉任何在跑的服务
subprocess.run(["powershell", "-NoProfile", "-Command",
                "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
                "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | "
                "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"],
               capture_output=True)
time.sleep(1)
print("初始: 服务进程 =", py_procs(), "端口 =", port_open())

app = w.Dispatch("PowerPoint.Application")
addin = app.COMAddIns("PptAgent.Connect").Object

t0 = time.time()
addin.ShowPane()
print("点开面板…")
for _ in range(60):
    if port_open():
        break
    time.sleep(0.5)
print("  %.1fs 后：端口 = %s | 服务进程 = %s" % (time.time() - t0, port_open(), py_procs()))

time.sleep(8)  # 等 WebView2 起来
print("  面板窗口:", end=" ")
import win32gui

titles = []
win32gui.EnumWindows(lambda h, _: titles.append(win32gui.GetWindowText(h))
                     if "PPT Agent" in win32gui.GetWindowText(h) else None, None)
print(titles)

print("关闭面板…")
addin.ClosePane()
time.sleep(5)
print("  端口 =", port_open(), "| 服务进程 =", py_procs())
