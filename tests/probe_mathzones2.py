"""探测 4：能否经 IDispatch 调到 MathZones.Add，或借 Ribbon 命令插入原生公式。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pythoncom
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    log = []

    box = s.Shapes.AddTextbox(1, 80, 80, 700, 80)
    tr2 = box.TextFrame2.TextRange
    tr2.Text = "f(x)=∫_0^1 x^2 dx"
    tr2.Font.Size = 26

    mz = tr2.MathZones
    log.append(f"[mz] repr={mz!r}")
    # 1) 直接找 Add 的 dispid
    try:
        disp = mz._oleobj_.GetIDsOfNames("Add")
        log.append(f"[mz] GetIDsOfNames('Add') -> {disp}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[mz] GetIDsOfNames FAIL {type(exc).__name__}: {str(exc)[:90]}")

    # 2) 列成员
    try:
        ti = mz._oleobj_.GetTypeInfo()
        attr = ti.GetTypeAttr()
        names = []
        for i in range(attr.cFuncs):
            fd = ti.GetFuncDesc(i)
            n = ti.GetNames(fd.memid)
            if n:
                names.append(f"{n[0]}(dispid={fd.memid})")
        log.append(f"[mz] members={names}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[mz] typeinfo FAIL {type(exc).__name__}: {str(exc)[:90]}")

    # 3) 选中后走 Ribbon
    try:
        pres.Windows(1).Activate()
        tr2.Select()
        ppt.app.CommandBars.ExecuteMso("EquationInsert")
        log.append(f"[mso] EquationInsert OK shapes={s.Shapes.Count}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[mso] EquationInsert FAIL {str(exc)[:110]}")

    p1 = os.path.join(OUT, "probe-mathzones2.png")
    s.Export(p1, "PNG", 1600, 900)
    log.append(f"[export] {p1} shapes={s.Shapes.Count}")
    for i in range(1, s.Shapes.Count + 1):
        log.append(f"  shape {i}: id={s.Shapes(i).Id} type={s.Shapes(i).Type} name={s.Shapes(i).Name!r}")
    return log


for line in ppt.run(probe):
    print(line)
