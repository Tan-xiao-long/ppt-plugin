"""探测 5：早期绑定（gencache）下 MathZones.Add 是否可用。"""
import os
import sys

import pythoncom
import win32com.client as win32

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)


def main():
    pythoncom.CoInitialize()
    app = win32.gencache.EnsureDispatch("PowerPoint.Application")
    app.Visible = True
    pres = app.ActivePresentation
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)

    box = slide.Shapes.AddTextbox(1, 80, 80, 700, 80)
    tr2 = box.TextFrame2.TextRange
    tr2.Text = "f(x)=∫_0^1 x^2 dx"
    tr2.Font.Size = 28
    print("text set:", tr2.Text)

    mz = tr2.MathZones
    print("MathZones type:", type(mz), "count:", getattr(mz, "Count", "?"))
    try:
        zone = mz.Add(tr2)
        print("Add OK ->", zone, "zone text:", zone.TextRange.Text)
    except Exception as exc:  # noqa: BLE001
        print("Add FAIL:", type(exc).__name__, str(exc)[:200])

    p = os.path.join(OUT, "probe-early.png")
    slide.Export(p, "PNG", 1600, 900)
    print("exported", p)


main()
