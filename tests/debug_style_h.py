"""诊断：样式引擎画完后，文本框真实高度与 AutoSize 状态。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent import styles
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)
    styles.draw_slide(ppt, slide, "midnight-executive", "cover",
                      {"kicker": "2026 年度战略", "title": "把演示文稿\n交给智能体", "subtitle": "副标题"},
                      960.0, 540.0)
    log = []
    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes(i)
        try:
            auto = sh.TextFrame2.AutoSize
        except Exception as exc:  # noqa: BLE001
            auto = f"err:{exc}"
        txt = ""
        try:
            if sh.HasTextFrame and sh.TextFrame.HasText:
                txt = str(sh.TextFrame.TextRange.Text)[:12].replace("\r", "/").replace("\n", "/")
        except Exception:  # noqa: BLE001
            pass
        log.append(f"id={sh.Id} h={sh.Height:6.1f} w={sh.Width:6.1f} auto={auto} text={txt!r}")
    return log


for line in ppt.run(probe):
    print(line)
