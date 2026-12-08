"""定位图表数据写入的正确姿势：Clear 时机、SetSourceData、Close 是否保存。"""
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
    shp = s.Shapes.AddChart2(-1, 51, 60, 60, 480, 300)
    chart = shp.Chart
    out = []

    def write(tag, vals, save_changes, clear_mode, set_source):
        cd = chart.ChartData
        cd.Activate()
        wb = cd.Workbook
        ws = wb.Worksheets(1)
        if clear_mode == "all":
            ws.Cells.Clear()
        elif clear_mode == "contents":
            ws.Range("A1:Z50").ClearContents()
        cats = ["A", "B", "C"]
        for i, c in enumerate(cats, start=2):
            ws.Cells(i, 1).Value = c
        for k in range(1, 3):
            ws.Cells(1, k + 1).Value = f"S{k}"
        for i, v in enumerate(vals, start=2):
            for k in range(1, 3):
                ws.Cells(i, k + 1).Value = v
        if set_source:
            try:
                chart.SetSourceData(ws.Range(ws.Cells(1, 1), ws.Cells(4, 3)))
            except Exception as exc:  # noqa: BLE001
                out.append(f"  SetSourceData FAIL {str(exc)[:70]}")
        wb.Close(SaveChanges=save_changes)
        got = [x for x in (chart.SeriesCollection(1).Values or [])]
        safe = [None if x is None else round(x) for x in got]
        out.append(f"{tag}: plot={safe} expected={vals}")

    write("A clear=all  save=False src=True ", [11, 12, 13], False, "all", True)
    write("B clear=all  save=True  src=True ", [21, 22, 23], True, "all", True)
    write("C clear=cont save=True  src=True ", [31, 32, 33], True, "contents", True)
    write("D clear=cont save=False src=True ", [41, 42, 43], False, "contents", True)
    write("E no clear   save=True  src=True ", [51, 52, 53], True, None, True)
    return out


for line in ppt.run(probe):
    print(line)
