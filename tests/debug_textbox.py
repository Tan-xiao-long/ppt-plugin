"""诊断：AddTextbox 之后高度为什么变成 22pt。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    slide = pres.Slides.Add(pres.Slides.Count + 1, 12)
    log = []
    sh = slide.Shapes.AddTextbox(1, 72, 72, 500, 200)
    log.append(f"after add: h={sh.Height:.1f} autoSize={sh.TextFrame2.AutoSize} wordwrap={sh.TextFrame2.WordWrap}")
    sh.TextFrame2.AutoSize = 0
    log.append(f"after autosize=0: h={sh.Height:.1f} autoSize={sh.TextFrame2.AutoSize}")
    sh.TextFrame2.WordWrap = -1
    sh.TextFrame2.MarginLeft = sh.TextFrame2.MarginRight = 0
    sh.TextFrame2.MarginTop = sh.TextFrame2.MarginBottom = 0
    sh.TextFrame2.VerticalAnchor = 1
    tr = sh.TextFrame2.TextRange
    tr.Text = "第一行标题\r第二行副标题内容"
    tr.Font.Size = 40
    log.append(f"after text: h={sh.Height:.1f} autoSize={sh.TextFrame2.AutoSize}")
    sh.TextFrame.WordWrap = -1
    log.append(f"after TextFrame.wordwrap: h={sh.Height:.1f}")
    sh.TextFrame2.AutoSize = 0
    log.append(f"after autosize=0 again: h={sh.Height:.1f}")
    return log


for line in ppt.run(probe):
    print(line)
