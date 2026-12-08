"""干净单次：SetSourceData 传字符串，Close(True)，检查系列数是否收敛。"""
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
    chart = shp.Chart
    try:
        cd = chart.ChartData
        cd.Activate()
        time.sleep(1.0)
        wb = cd.Workbook
        ws = wb.Worksheets(1)
        ws.Range("A1:E10").ClearContents()
        for i, c in enumerate(["A", "B", "C"], start=2):
            ws.Cells(i, 1).Value = c
        for k in range(2, 4):
            ws.Cells(1, k).Value = f"S{k - 1}"
        for i in range(2, 5):
            for k in range(2, 4):
                ws.Cells(i, k).Value = 100 + (i - 2) * 10 + (k - 2)
        try:
            chart.SetSourceData("Sheet1!$A$1:$C$4")
            out.append("SetSourceData(str) OK")
        except Exception as exc:  # noqa: BLE001
            out.append(f"SetSourceData(str) FAIL {str(exc)[:90]}")
        wb.Close(SaveChanges=True)
        out.append(f"series={chart.SeriesCollection().Count}")
        for i in range(1, chart.SeriesCollection().Count + 1):
            vals = [x for x in (chart.SeriesCollection(i).Values or [])]
            out.append(f"  S{i}: {[None if v is None else round(v) for v in vals]}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"FAIL {str(exc)[:160]}")
    return out


for line in ppt.run(probe):
    print(line)
