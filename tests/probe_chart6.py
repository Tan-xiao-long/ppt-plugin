"""变体：wb.Close(SaveChanges=True)，两张图连续创建，验证能否稳定写回。"""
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

    def build(idx, base):
        try:
            shp = s.Shapes.AddChart2(-1, 51, 60 + idx * 20, 60 + idx * 20, 420, 240)
            chart = shp.Chart
            cd = chart.ChartData
            cd.Activate()
            wb = cd.Workbook
            ws = wb.Worksheets(1)
            ws.Range("A1:E10").ClearContents()
            for i, c in enumerate(["A", "B", "C"], start=2):
                ws.Cells(i, 1).Value = c
            for k in range(2, 4):
                ws.Cells(1, k).Value = f"S{k - 1}"
            for i in range(2, 5):
                for k in range(2, 4):
                    ws.Cells(i, k).Value = base + (i - 2) * 10 + (k - 2)
            wb.Close(SaveChanges=True)
            vals = [x for x in (chart.SeriesCollection(1).Values or [])]
            out.append(f"chart{idx}: series={chart.SeriesCollection().Count} "
                       f"vals={[None if v is None else round(v) for v in vals]}")
        except Exception as exc:  # noqa: BLE001
            out.append(f"chart{idx} FAIL {str(exc)[:130]}")
        time.sleep(0.8)

    build(1, 100)
    build(2, 200)
    return out


for line in ppt.run(probe):
    print(line)
