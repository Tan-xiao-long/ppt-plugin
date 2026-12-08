"""能力探针：逐一尝试 PPT 制作常用但当前未封装的接口，记录可用性与版本差异。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
TMP = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(TMP, exist_ok=True)


def probe():
    out = []
    app = ppt.app
    out.append(f"version={app.Version} build={getattr(app, 'Build', '?')}")
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)

    def check(label, fn):
        try:
            val = fn()
            out.append(f"OK   {label:34s} {val if val is not None else ''}")
            return val
        except Exception as exc:  # noqa: BLE001
            msg = str(exc).split("\n")[0][:90]
            out.append(f"FAIL {label:34s} {msg}")
            return None

    # 1. 母版版式
    layouts = check("SlideMaster.CustomLayouts", lambda: pres.SlideMaster.CustomLayouts.Count)
    if layouts:
        check("layout name", lambda: pres.SlideMaster.CustomLayouts(1).Name)
        check("slide.CustomLayout 赋值", lambda: setattr(slide, "CustomLayout",
                                                          pres.SlideMaster.CustomLayouts(2)) or "set ok")
    check("Presentations.ApplyTemplate", lambda: hasattr(pres, "ApplyTemplate"))

    # 2. SmartArt
    def smartart():
        lay = app.SmartArtLayouts(1)
        shp = slide.Shapes.AddSmartArt(lay, 40, 40, 300, 200)
        return f"{lay.Name} type={shp.Type} hasSA={shp.HasSmartArt}"
    check("AddSmartArt", smartart)

    # 3. 媒体
    check("AddMediaObject2", lambda: hasattr(slide.Shapes, "AddMediaObject2"))

    # 4. 表格样式
    def table_style():
        shp = slide.Shapes.AddTable(2, 2, 400, 40, 240, 80)
        return f"hasStyle={hasattr(shp.Table, 'Style')} applyStyle={hasattr(shp.Table, 'ApplyStyle')}"
    check("Table.Style", table_style)

    # 5. 导出 PDF
    pdf = os.path.join(TMP, "probe-export.pdf")
    check("ExportAsFixedFormat(PDF)", lambda: pres.ExportAsFixedFormat(pdf, 2) or os.path.getsize(pdf))

    # 6. 节
    check("SectionProperties.Count", lambda: pres.SectionProperties.Count)
    check("SectionProperties.AddSection",
          lambda: pres.SectionProperties.AddSection(1, "第一节") or pres.SectionProperties.Count)

    # 7. 隐藏页 / 放映设置
    check("Slide.Hidden", lambda: setattr(slide, "Hidden", -1) or slide.Hidden)
    check("SlideShowSettings", lambda: pres.SlideShowSettings.ShowType)

    # 8. 图片裁剪
    png = os.path.join(TMP, "probe-src.png")
    slide.Export(png, "PNG", 640, 360)
    def crop():
        pic = slide.Shapes.AddPicture(png, 0, -1, 700, 40, 200, 120)
        pic.PictureFormat.CropLeft = 0.1
        pic.PictureFormat.CropRight = 0.1
        return f"cropped={pic.PictureFormat.CropLeft}"
    check("PictureFormat.Crop", crop)

    # 9. 连接符
    check("AddConnector(elbow)",
          lambda: slide.Shapes.AddConnector(3, 40, 300, 200, 300).Name)

    # 10. 媒体/视频控件、备注母版
    check("NotesMaster", lambda: pres.NotesMaster is not None)
    check("HandoutMaster", lambda: pres.HandoutMaster is not None)

    # 11. 保存/另存为
    check("SaveCopyAs", lambda: pres.SaveCopyAs(os.path.join(TMP, "probe-copy.pptx"), 24) or "ok")

    # 12. 动画：退出/强调效果
    def anim_out():
        shp = slide.Shapes.AddShape(1, 40, 400, 120, 60)
        seq = slide.TimeLine.MainSequence
        eff = seq.AddEffect(shp, 10)
        eff.Exit = -1
        return f"exit={eff.Exit} type={eff.EffectType}"
    check("Animation Exit", anim_out)

    # 13. 字体替换
    check("Presentation.Fonts", lambda: pres.Fonts.Count)
    check("ReplaceFonts", lambda: hasattr(pres, "ReplaceFonts"))

    # 14. 段落编号列表
    def numbering():
        box = slide.Shapes.AddTextbox(1, 40, 470, 400, 60)
        box.TextFrame.TextRange.Text = "第一项\r第二项"
        pf = box.TextFrame.TextRange.ParagraphFormat
        pf.Bullet.Visible = -1
        pf.Bullet.Type = 2  # ppBulletNumbered
        return f"type={pf.Bullet.Type} char={pf.Bullet.Character}"
    check("Bullet 编号列表", numbering)

    # 15. 图表数据更新
    def chart_edit():
        shp = slide.Shapes(1)
        return "?"
    check("Shapes.AddChart2(占位)", lambda: hasattr(slide.Shapes, "AddChart2"))

    return out


for line in ppt.run(probe):
    print(line)
