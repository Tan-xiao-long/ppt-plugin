"""探测 7：用正确签名插入 Equation OLE，看是否可写入内容。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    log = []
    for cls in ("Equation.3", "Equation.DSMT4"):
        try:
            shp = s.Shapes.AddOLEObject(Left=60, Top=80, Width=340, Height=90, ClassName=cls)
            info = f"type={shp.Type} name={shp.Name!r}"
            try:
                info += f" progID={shp.OLEFormat.ProgID!r}"
            except Exception as exc:  # noqa: BLE001
                info += f" progID?({type(exc).__name__})"
            log.append(f"[ole] {cls} OK id={shp.Id} {info}")
            # 能不能写内容
            try:
                shp.TextFrame.TextRange.Text = "x^2+y^2"
                log.append(f"[ole] {cls} 可写文字 -> {shp.TextFrame.TextRange.Text!r}")
            except Exception as exc:  # noqa: BLE001
                log.append(f"[ole] {cls} 不可写文字: {type(exc).__name__}: {str(exc)[:80]}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"[ole] {cls} FAIL {str(exc)[:140]}")
    p1 = os.path.join(OUT, "probe-ole2.png")
    s.Export(p1, "PNG", 1600, 900)
    log.append(f"[export] {p1} shapes={s.Shapes.Count}")
    return log


for line in ppt.run(probe):
    print(line)
