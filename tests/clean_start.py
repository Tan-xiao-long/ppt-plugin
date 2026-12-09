"""确认「点按钮才开」的默认状态：启动 PPT 后不应有面板、不应有服务。"""
import socket
import subprocess

import win32com.client as w


def port_open() -> bool:
    s = socket.socket()
    s.settimeout(1)
    try:
        s.connect(("127.0.0.1", 8765))
        return True
    except OSError:
        return False
    finally:
        s.close()


def servers() -> int:
    out = subprocess.run(
        ["powershell", "-NoProfile", "-Command",
         "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
         "Where-Object { $_.CommandLine -match 'ppt_agent.server' } | Measure-Object | "
         "Select-Object -ExpandProperty Count"],
        capture_output=True, text=True).stdout.strip()
    return int(out or 0)


app = w.Dispatch("PowerPoint.Application")
ai = app.COMAddIns("PptAgentVsto")
print("addin connect :", ai.Connect)
obj = ai.Object
print("pane visible  :", obj.PaneVisible(), "(期望 False)")
print("service       :", obj.ServiceRunning(), "(期望 False)")
print("port          :", port_open(), "(期望 False)")
print("server procs  :", servers(), "(期望 0)")
