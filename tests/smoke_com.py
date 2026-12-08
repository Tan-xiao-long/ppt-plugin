"""COM 内核冒烟测试：连接、建页、画形状、导出 PNG。

注意：所有 COM 对象只能在 STA 线程内使用，返回值必须是普通 Python 数据。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def build():
    log = []
    log.append(f"connected: {ppt.app.Version}")
    pres = ppt.presentation()
    slide = pres.Slides.Add(pres.Slides.Count + 1, 12)  # ppLayoutBlank
    box = slide.Shapes.AddTextbox(1, 80, 80, 600, 120)
    tr = box.TextFrame.TextRange
    tr.Text = "中文测试 Hello"
    tr.Font.Size = 40
    tr.Font.NameFarEast = "微软雅黑"
    tr.Font.NameAscii = "Segoe UI"
    tr.Font.Bold = -1
    tr.Font.Color.RGB = 0x1F3A93
    oval = slide.Shapes.AddShape(9, 750, 120, 200, 200)
    oval.Fill.ForeColor.RGB = 0xE8A33D
    oval.Line.ForeColor.RGB = 0x000000
    oval.Line.Weight = 2.5

    log.append(f"slides={pres.Slides.Count} shapes={slide.Shapes.Count}")
    log.append(f"shape id={box.Id} text={tr.Text!r}")
    log.append(f"font={tr.Font.Size} color=0x{tr.Font.Color.RGB:06X} farEast={tr.Font.NameFarEast}")
    log.append(f"oval fill=0x{oval.Fill.ForeColor.RGB:06X} line={oval.Line.Weight}")
    log.append(f"slide size={pres.PageSetup.SlideWidth}x{pres.PageSetup.SlideHeight}")

    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "smoke.png")
    slide.Export(out, "PNG", 1600, 900)
    log.append(f"exported={os.path.exists(out)} bytes={os.path.getsize(out) if os.path.exists(out) else 0}")
    return log


for line in ppt.run(build):
    print(line)
