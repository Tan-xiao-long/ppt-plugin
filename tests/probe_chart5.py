"""严格按已知可用顺序：先 Activate 再取 Workbook；试 wb.Save() 能否把改动写回嵌入数据。"""
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    out = []
    shp = s.Shapes.AddChart2(-1, 51, 60, 60, 480, 300)

    def write(tag, base, save):
        chart = shp.Chart
        try:
            cd = chart.ChartData
            cd.Activate()
            wb = cd.Workbook
            ws = wb.Worksheets(1)
            ws.Range("A1:E10").ClearContents()
            for i, c in enumerate(["Q1", "Q2", "Q3"], start=2):
                ws.Cells(i, 1).Value = c
            for k in range(2, 5):
                ws.Cells(1, k).Value = f"S{k - 1}"
            for i in range(2, 5):
                for k in range(2, 5):
                    ws.Cells(i, k).Value = base + (i - 2) * 10 + (k - 2)
            if save:
                wb.Save()
            wb.Close(SaveChanges=False)
            vals = [x for x in (chart.SeriesCollection(1).Values or [])]
            out.append(f"{tag}: series={chart.SeriesCollection().Count} "
                       f"vals={[None if v is None else round(v) for v in vals]}")
        except Exception as exc:  # noqa: BLE001
            out.append(f"{tag} FAIL {str(exc)[:140]}")
        time.sleep(0.6)

    write("1 save=T", 100, True)
    write("2 save=T", 200, True)
    write("3 save=F", 300, False)
    write("4 save=T", 400, True)
    return out


for line in ppt.run(probe):
    print(line)
