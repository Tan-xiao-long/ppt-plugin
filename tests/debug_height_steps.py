"""逐步定位：哪一步把文本框高度从 136 压到 21.8。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    slide = pres.Slides.Add(pres.Slides.Count + 1, 12)
    log = []

    def snap(tag, sh):
        log.append(f"{tag:22s} h={sh.Height:7.2f} w={sh.Width:7.2f} auto={sh.TextFrame2.AutoSize}")

    sh = slide.Shapes.AddTextbox(1, 0.85 * 72, 1.86 * 72, 8.6 * 72, 1.9 * 72)
    snap("add(float)", sh)
    sh.TextFrame.WordWrap = -1
    snap("old.wordwrap", sh)
    sh.TextFrame.MarginLeft = sh.TextFrame.MarginRight = 0.0
    sh.TextFrame.MarginTop = sh.TextFrame.MarginBottom = 0.0
    snap("old.margins", sh)
    sh.TextFrame.VerticalAnchor = 1
    snap("old.anchor", sh)
    sh.TextFrame2.AutoSize = 0
    snap("tf2.autosize=0", sh)
    sh.TextFrame.TextRange.Text = "第一行\r第二行"
    snap("old.text", sh)
    sh.TextFrame.TextRange.Font.Size = 48.0
    snap("old.fontsize", sh)

    # 对照：全新文本框走 TextFrame2 路线
    sh2 = slide.Shapes.AddTextbox(1, 72, 400, 500, 200)
    snap("ref add", sh2)
    sh2.TextFrame2.AutoSize = 0
    sh2.TextFrame2.TextRange.Text = "第一行\r第二行"
    sh2.TextFrame2.TextRange.Font.Size = 48.0
    snap("ref text2", sh2)
    return log


for line in ppt.run(probe):
    print(line)
