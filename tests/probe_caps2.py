"""细节确认：表格样式 ID、PDF 导出签名、SmartArt 版式。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def probe():
    out = []
    app = ppt.app
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)

    # 表格样式
    try:
        n = pres.TableStyles.Count
        out.append(f"TableStyles={n}")
        for i in range(1, min(n, 6) + 1):
            ts = pres.TableStyles(i)
            out.append(f"  [{i}] {ts.Name!r} id={ts.Id}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"TableStyles FAIL {str(exc)[:90]}")

    # 应用表格样式
    try:
        shp = slide.Shapes.AddTable(2, 2, 40, 40, 240, 80)
        ts = pres.TableStyles(3)
        shp.Table.ApplyStyle(ts.Id)
        out.append(f"ApplyStyle OK -> {ts.Name}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"ApplyStyle FAIL {str(exc)[:110]}")

    # PDF：SaveAs
    pdf1 = os.path.join(OUT, "probe-saveas.pdf")
    try:
        pres.SaveAs(pdf1, 32)
        out.append(f"SaveAs(32=PDF) OK size={os.path.getsize(pdf1)}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"SaveAs FAIL {str(exc)[:110]}")

    # PDF：ExportAsFixedFormat 全参
    pdf2 = os.path.join(OUT, "probe-fixed.pdf")
    try:
        pres.ExportAsFixedFormat(pdf2, 2, 1, 0, 0, pdf2, 0, 0, 0)
        out.append(f"ExportAsFixedFormat OK size={os.path.getsize(pdf2)}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"ExportAsFixedFormat FAIL {str(exc)[:110]}")

    # SmartArt 版式
    try:
        n = app.SmartArtLayouts.Count
        out.append(f"SmartArtLayouts={n}")
        for i in (1, 2, 3, 5, 10):
            if i <= n:
                lay = app.SmartArtLayouts(i)
                out.append(f"  [{i}] {lay.Name}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"SmartArtLayouts FAIL {str(exc)[:90]}")

    # SmartArt 节点操作
    try:
        shp = slide.Shapes.AddSmartArt(app.SmartArtLayouts(1), 400, 300, 320, 200)
        shp.SmartArt.Nodes.Item(1).TextFrame2.TextRange.Text = "第一步"
        node = shp.SmartArt.Nodes.Add()
        node.TextFrame2.TextRange.Text = "第二步"
        out.append(f"SmartArt nodes={shp.SmartArt.Nodes.Count}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"SmartArt edit FAIL {str(exc)[:110]}")

    # 媒体对象
    try:
        out.append(f"AddMediaObject2={hasattr(slide.Shapes, 'AddMediaObject2')}")
    except Exception as exc:  # noqa: BLE001
        out.append(f"media? {exc}")

    return out


for line in ppt.run(probe):
    print(line)
