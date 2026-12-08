"""干净验证：SetSourceData 字符串 + Close(True) + 导出图片看真实效果。"""
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    shp = s.Shapes.AddChart2(-1, 51, 60, 60, 480, 300)
    ch = shp.Chart
    cd = ch.ChartData
    cd.Activate()
    time.sleep(1.0)
    wb = cd.Workbook
    ws = wb.Worksheets(1)
    ws.Range("A1:E10").ClearContents()
    for i, c in enumerate(["A", "B", "C"], start=2):
        ws.Cells(i, 1).Value = c
    for k in range(2, 4):
        ws.Cells(1, k).Value = "S%d" % (k - 1)
    for i in range(2, 5):
        for k in range(2, 4):
            ws.Cells(i, k).Value = 100 + (i - 2) * 10 + (k - 2)
    ch.SetSourceData("Sheet1!$A$1:$C$4")
    wb.Close(SaveChanges=True)
    time.sleep(1.5)
    out = ["series=%d" % ch.SeriesCollection().Count]
    for i in range(1, ch.SeriesCollection().Count + 1):
        v = [x for x in (ch.SeriesCollection(i).Values or [])]
        out.append("S%d %s" % (i, [None if x is None else round(x) for x in v]))
    s.Export(os.path.join(OUT, "chart-close-save.png"), "PNG", 1600, 900)
    return out


for line in ppt.run(probe):
    print(line)
