"""探测 6：AddOLEObject 的真实参数名，尝试插入 Equation OLE 对象。"""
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

    shapes = s.Shapes
    ti = shapes._oleobj_.GetTypeInfo()
    attr = ti.GetTypeAttr()
    for i in range(attr.cFuncs):
        fd = ti.GetFuncDesc(i)
        names = ti.GetNames(fd.memid)
        if names and names[0] == "AddOLEObject":
            log.append(f"[sig] AddOLEObject params={names[1:]}")
            log.append(f"[sig] optional={fd.cParamsOpt}")

    # 按枚举出来的名字调用
    for kwargs in (
        {"ClassType": "Equation.3"},
        {"classType": "Equation.3"},
        {"Type": "Equation.3"},
        {"className": "Equation.3"},
    ):
        try:
            shp = shapes.AddOLEObject(**kwargs)
            log.append(f"[ole] {kwargs} OK id={shp.Id} name={shp.Name!r}")
            break
        except Exception as exc:  # noqa: BLE001
            log.append(f"[ole] {kwargs} FAIL {str(exc)[:100]}")

    p1 = os.path.join(OUT, "probe-ole.png")
    s.Export(p1, "PNG", 1600, 900)
    log.append(f"[export] {p1} shapes={s.Shapes.Count}")
    return log


for line in ppt.run(probe):
    print(line)
