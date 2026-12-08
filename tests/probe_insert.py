"""探测：InsertAfter 返回的 TextRange2 能不能直接设上下标（替代 Characters）。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    box = s.Shapes.AddTextbox(1, 60, 60, 700, 120)
    tr = box.TextFrame2.TextRange
    tr.Text = ""
    log = []

    try:
        r1 = tr.InsertAfter("f(x)=∫")
        log.append(f"InsertAfter -> {r1.Text!r} type={type(r1).__name__}")
        r2 = tr.InsertAfter("0")           # 下标
        log.append(f"InsertAfter('0') -> {r2.Text!r}")
        r2.Font.Subscript = -1
        log.append(f"  subscript ok, read={r2.Font.Subscript}")
        r3 = tr.InsertAfter("1")           # 上标
        r3.Font.Superscript = -1
        log.append(f"  superscript ok, read={r3.Font.Superscript}")
        tr.InsertAfter(" x")
        r4 = tr.InsertAfter("2")
        r4.Font.Superscript = -1
        tr.InsertAfter(" dx")
        log.append(f"final text={tr.Text!r}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"FAIL {str(exc)[:160]}")
        log.append(f"partial text={tr.Text!r}")

    # 对照：Characters 单参数
    try:
        c = tr.Characters(3)
        log.append(f"Characters(3) -> {c.Text!r}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"Characters(3) FAIL {str(exc)[:90]}")

    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out", "probe-scripts.png")
    s.Export(p, "PNG", 1600, 900)
    log.append(f"export {p}")
    return log


for line in ppt.run(probe):
    print(line)
