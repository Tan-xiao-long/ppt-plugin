"""把 PPT Agent 窗格自身按 PrintWindow 抓成 PNG，验证 WebView2 是否真的渲染了 UI。"""
import ctypes
import os

import win32gui
import win32ui
from PIL import Image

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "shot-pane.png")

targets = []
def cb(hwnd, _):
    if not win32gui.IsWindowVisible(hwnd):
        return
    title = win32gui.GetWindowText(hwnd)
    cls = win32gui.GetClassName(hwnd)
    if title == "PPT Agent" and "WindowsForms" in cls:
        targets.append((hwnd, cls))

win32gui.EnumWindows(cb, None)
print("targets:", targets)
if not targets:
    raise SystemExit("no pane window")

hwnd = targets[0][0]
win32gui.SetForegroundWindow(hwnd)
left, top, right, bottom = win32gui.GetWindowRect(hwnd)
w, h = right - left, bottom - top
print("rect:", w, h)

hwnd_dc = win32gui.GetWindowDC(hwnd)
src = win32ui.CreateDCFromHandle(hwnd_dc)
mem = src.CreateCompatibleDC()
bmp = win32ui.CreateBitmap()
bmp.CreateCompatibleBitmap(src, w, h)
mem.SelectObject(bmp)
ok = ctypes.windll.user32.PrintWindow(hwnd, mem.GetSafeHdc(), 2)  # PW_RENDERFULLCONTENT
print("PrintWindow:", ok)
bmp.SaveBitmapFile(mem, OUT.replace(".png", ".bmp"))
mem.DeleteDC()
src.DeleteDC()
win32gui.ReleaseDC(hwnd, hwnd_dc)
Image.open(OUT.replace(".png", ".bmp")).save(OUT)
os.remove(OUT.replace(".png", ".bmp"))
print("saved:", OUT, os.path.getsize(OUT))
