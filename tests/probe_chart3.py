"""保守版：只清内容、不保存、写完立刻读回验证。"""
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
    out = []
    shp = s.Shapes.AddChart2(-1, 51, 60, 60, 480, 300)
    chart = shp.Chart
    out.append(f"created series={chart.SeriesCollection().Count}")

    def write(tag, base):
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
            try:
                chart.SetSourceData(ws.Range(ws.Cells(1, 1), ws.Cells(4, 4)))
            except Exception as exc:  # noqa: BLE001
                out.append(f"  {tag} SetSourceData FAIL {str(exc)[:60]}")
            wb.Close(SaveChanges=False)
            vals = [x for x in (chart.SeriesCollection(1).Values or [])]
            out.append(f"{tag}: series={chart.SeriesCollection().Count} "
                       f"vals={[None if v is None else round(v) for v in vals]}")
        except Exception as exc:  # noqa: BLE001
            out.append(f"{tag} FAIL {str(exc)[:150]}")

    write("first ", 100)
    write("second", 200)
    write("third ", 300)
    return out


for line in ppt.run(probe):
    print(line)
