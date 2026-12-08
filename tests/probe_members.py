"""探测 2：枚举 TextRange2 真实可用的属性名 + OLE 位置参数 + 公式渲染备选方案。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def members(obj, limit=200):
    ti = obj._oleobj_.GetTypeInfo()
    attr = ti.GetTypeAttr()
    names = []
    for i in range(attr.cFuncs):
        try:
            fd = ti.GetFuncDesc(i)
            n = ti.GetNames(fd.memid)
            if n:
                names.append(n[0])
        except Exception:  # noqa: BLE001
            continue
    return sorted(set(names))[:limit]


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    tb = s.Shapes.AddTextbox(1, 60, 60, 700, 100)
    tb.TextFrame2.TextRange.Text = "枚举测试"
    log = []

    tr2 = tb.TextFrame2.TextRange
    log.append(f"[TextRange2] {members(tr2)}")
    log.append(f"[Font2] {members(tr2.Font)}")
    log.append(f"[ParagraphFormat2] {members(tr2.ParagraphFormat)}")

    # OLE 位置参数尝试
    for label, args in (
        ("positional-full", ("Equation.3", "", 0, 0, "", 0, "", 60, 320, 200, 60)),
        ("positional-min", ("Equation.3",)),
    ):
        try:
            shp = s.Shapes.AddOLEObject(*args)
            log.append(f"[ole] {label} OK id={shp.Id}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"[ole] {label} FAIL {str(exc)[:120]}")

    # 公式渲染备选
    for mod in ("matplotlib", "latex2mathml"):
        try:
            __import__(mod)
            log.append(f"[dep] {mod} 可用")
        except Exception:  # noqa: BLE001
            log.append(f"[dep] {mod} 缺失")
    return log


for line in ppt.run(probe):
    print(line)
