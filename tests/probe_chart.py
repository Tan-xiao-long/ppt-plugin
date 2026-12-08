"""探针：图表数据编辑、占位符、母版、媒体。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def probe():
    app = ppt.app
    out = []
    # Excel 是否可用
    try:
        import win32com.client as w
        xl = w.Dispatch("Excel.Application")
        out.append(f"Excel 可用 version={xl.Version}")
        xl.Quit()
    except Exception as exc:  # noqa: BLE001
        out.append(f"Excel 不可用: {str(exc)[:90]}")

    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)

    # 1. 图表创建 + 数据编辑
    chart = None
    try:
        shp = slide.Shapes.AddChart2(-1, 51, 60, 60, 480, 300)
        chart = shp.Chart
        cd = chart.ChartData
        cd.Activate()
        wb = cd.Workbook
        ws = wb.Worksheets(1)
        cats = ["一月", "二月", "三月"]
        for i, c in enumerate(cats, start=2):
            ws.Cells(i, 1).Value = c
        ws.Cells(1, 2).Value = "营收"
        for i, v in enumerate([120, 180, 150], start=2):
            ws.Cells(i, 2).Value = v
        wb.Close(SaveChanges=False)
        out.append(f"chart created id={shp.Id} series={chart.SeriesCollection().Count}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"chart FAIL {str(exc)[:140]}")

    if chart is not None:
        for label, fn in (
            ("ChartType 改折线", lambda: setattr(chart, "ChartType", 4)),
            ("Legend 位置", lambda: setattr(chart.Legend, "Position", -4107)),
            ("HasTitle", lambda: setattr(chart, "HasTitle", -1)),
            ("标题文字", lambda: setattr(chart.ChartTitle, "Text", "季度营收")),
            ("DataLabels", lambda: setattr(chart.SeriesCollection(1), "HasDataLabels", -1)),
            ("系列颜色", lambda: setattr(chart.SeriesCollection(1).Format.Fill.ForeColor, "RGB", 0xC94B3D)),
            ("系列名", lambda: setattr(chart.SeriesCollection(1), "Name", "实际")),
            ("按点着色", lambda: setattr(chart.SeriesCollection(1), "VaryByCategories", -1)),
        ):
            try:
                fn()
                out.append(f"OK   {label}")
            except Exception as exc:  # noqa: BLE001
                out.append(f"FAIL {label} {str(exc)[:100]}")

        # 读回数据
        try:
            cd = chart.ChartData
            cd.Activate()
            wb = cd.Workbook
            ws = wb.Worksheets(1)
            vals = [ws.Cells(i, 2).Value for i in range(2, 5)]
            wb.Close(SaveChanges=False)
            out.append(f"读回数据={vals}")
        except Exception as exc:  # noqa: BLE001
            out.append(f"读回 FAIL {str(exc)[:100]}")

    # 2. 占位符
    try:
        ss = pres.Slides.Add(2, 11)  # title only
        phs = []
        for i in range(1, ss.Shapes.Count + 1):
            sh = ss.Shapes(i)
            try:
                phs.append(f"{sh.Name}:type={sh.PlaceholderFormat.Type}")
            except Exception:  # noqa: BLE001
                phs.append(f"{sh.Name}:not-placeholder")
        out.append(f"placeholders={phs}")

        ss2 = pres.Slides.Add(3, 2)  # title + content
        ph2 = []
        for i in range(1, ss2.Shapes.Count + 1):
            sh = ss2.Shapes(i)
            try:
                ph2.append(f"{sh.Name}:{sh.PlaceholderFormat.Type}")
            except Exception:  # noqa: BLE001
                track = []
                try:
                    track = [sh.PlaceholderFormat.Type]
                except Exception:  # noqa: BLE001
                    pass
                ph2.append(f"{sh.Name}:?{track}")
        out.append(f"title+content placeholders={ph2}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"placeholder FAIL {str(exc)[:110]}")

    # 3. 母版
    try:
        m = pres.SlideMaster
        cnt = m.Shapes.Count
        bg = m.Background.Fill.ForeColor.RGB
        out.append(f"master shapes={cnt} bg=0x{bg:06X}")
        m.Background.Fill.Solid()
        m.Background.Fill.ForeColor.RGB = 0xF2F2F2
        out.append("master background 可写")
    except Exception as exc:  # noqa: BLE001
        out.append(f"master FAIL {str(exc)[:110]}")

    # 4. 媒体
    try:
        out.append(f"AddMediaObject2={hasattr(slide.Shapes, 'AddMediaObject2')}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"media? {exc}")

    # 5. 放映设置
    try:
        st = pres.SlideShowSettings
        out.append(f"ShowType={st.ShowType} StartingSlide={st.StartingSlide} "
                   f"Run={hasattr(st, 'Run')}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"slideshow FAIL {str(exc)[:110]}")

    p = os.path.join(OUT, "probe-chart.png")
    slide.Export(p, "PNG", 1600, 900)
    out.append(f"export {p}")
    return out


for line in ppt.run(probe):
    print(line)
