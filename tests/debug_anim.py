"""定位 Sequence.AddEffect 的正确调用方式。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    slide = pres.Slides.Add(pres.Slides.Count + 1, 12)
    sh = slide.Shapes.AddShape(5, 100, 100, 200, 100)
    seq = slide.TimeLine.MainSequence
    log = [f"seq before={seq.Count}"]
    variants = [
        ("2 args", lambda: seq.AddEffect(sh, 10)),
        ("3 args level=1", lambda: seq.AddEffect(sh, 10, 1)),
        ("5 args", lambda: seq.AddEffect(sh, 10, 1, 1, -1)),
        ("kwargs", lambda: seq.AddEffect(Shape=sh, effectId=10, Level=1, trigger=1, Index=-1)),
    ]
    for label, fn in variants:
        try:
            eff = fn()
            log.append(f"{label:18s} OK count={seq.Count} type={eff.EffectType}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"{label:18s} FAIL {exc}")
    return log


for line in ppt.run(probe):
    print(line)
