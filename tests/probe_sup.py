"""探测：TextRange2.Characters(Start,Length) 上设置上下标为什么会报 0x80020011。"""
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
    box = s.Shapes.AddTextbox(1, 60, 60, 600, 100)
    tr = box.TextFrame2.TextRange
    tr.Text = "f(x)=∫ x2 dx"
    log = [f"text={tr.Text!r} len={tr.Length}"]

    for start, length in ((8, 1), (1, 3)):
        try:
            rng = tr.Characters(start, length)
            log.append(f"Characters({start},{length}) -> {rng.Text!r}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"Characters({start},{length}) FAIL {str(exc)[:120]}")

    # 方式 A：直接链式
    try:
        tr.Characters(8, 1).Font.Superscript = -1
        log.append("A chained superscript OK")
    except Exception as exc:  # noqa: BLE001
        log.append(f"A chained FAIL {str(exc)[:120]}")

    # 方式 B：Range(start, length)
    try:
        rng = tr.Range(8, 1) if hasattr(tr, "Range") else None
        log.append(f"B tr.Range -> {rng}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"B FAIL {str(exc)[:120]}")

    # 方式 C：先整体，再单字符 Font.Subscript
    try:
        tr.Characters(8, 1).Font.Subscript = -1
        log.append("C subscript= -1 OK")
    except Exception as exc:  # noqa: BLE001
        log.append(f"C FAIL {str(exc)[:120]}")

    # 方式 D：TextRange2.Characters 传关键字
    try:
        rng = tr.Characters(Start=8, Length=1)
        rng.Font.Superscript = -1
        log.append("D kwargs OK")
    except Exception as exc:  # noqa: BLE001
        log.append(f"D FAIL {str(exc)[:120]}")

    # 方式 E：设置后读回
    log.append(f"final text={tr.Text!r}")
    return log


for line in ppt.run(probe):
    print(line)
