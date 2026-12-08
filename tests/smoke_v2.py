"""新能力验证：版本探测 / 母版版式 / SmartArt / 连接符 / 裁剪 / PDF / 编号列表。"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(os.path.dirname(__file__))))

from ppt_agent.com import PowerPoint
from ppt_agent.tools import Ctx, TOOLS, run_tool

ppt = PowerPoint()
ctx = Ctx(ppt)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)


def call(tool_name, **args):
    r = run_tool(ctx, tool_name, args)
    flag = "OK " if r.get("ok") else "FAIL"
    info = r.get("error", "") if not r.get("ok") else " ".join(
        f"{k}={r[k]}" for k in ("slide", "shape_id", "count", "sections", "layout", "path", "bytes", "nodes")
        if k in r)
    print(f"{flag} {tool_name:20s} {info}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return 1


ppt.run(reset)

caps = call("get_capabilities")
print("   edition:", caps.get("edition"), "missing:", caps.get("missing"))
call("list_layouts")

call("apply_style_slide", style="swiss-paper", layout="bullets",
     content={"title": "系统架构", "bullets": [{"text": "接入层"}, {"text": "工具层"}, {"text": "模型层"}]})

# SmartArt：在第二页画流程
call("add_slide")
sa = call("add_smartart", slide=2, layout="基本流程", items=["输入", "解析", "执行", "回写"],
          left=0.9, top=1.6, width=7.4, height=3.2)
if sa.get("shape_id"):
    pass

# 连接符吸附两个形状
b1 = call("add_shape", slide=2, shape="rounded_rectangle", left=9.0, top=1.6, width=3.0, height=1.0,
          fill={"type": "solid", "color": "#111111"}, text="模型", font_size=16)
b2 = call("add_shape", slide=2, shape="rounded_rectangle", left=9.0, top=4.0, width=3.0, height=1.0,
          fill={"type": "solid", "color": "#D8261C"}, text="PPT", font_size=16)
if b1.get("shape_id") and b2.get("shape_id"):
    call("add_connector", slide=2, kind="elbow", x1=10.5, y1=2.6, x2=10.5, y2=4.0,
         begin_shape=b1["shape_id"], end_shape=b2["shape_id"], color="#D8261C", width=2)

# 图片裁剪
src = os.path.join(OUT, "crop-src.png")
ppt.run(lambda: ctx.pres().Slides(1).Export(src, "PNG", 800, 450))
pic = call("add_picture", slide=2, path=src, left=0.9, top=5.2, width=3.0, height=1.7)
if pic.get("shape_id"):
    call("crop_picture", slide=2, shape_id=pic["shape_id"], left=0.15, right=0.15, top=0.05, bottom=0.05)

# 编号列表
tb = call("add_textbox", slide=2, text="准备素材\r生成初稿\r校对排版", left=4.6, top=5.2,
          width=3.4, height=1.4, font_size=14)
if tb.get("shape_id"):
    call("set_paragraph", slide=2, shape_id=tb["shape_id"], bullet_type="number", line_spacing=1.5)

# 表格行高列宽
tbl = call("add_table", slide=3 if False else 2, headers=["指标", "值"],
           rows=[["工具数", "64"], ["版式", "15"]], left=8.6, top=5.2, width=3.4, height=1.2)
if tbl.get("shape_id"):
    call("set_table_layout", slide=2, shape_id=tbl["shape_id"], row_heights=[26, 26, 26],
         col_widths=[140, 100])

# 动画 + 隐藏页 + 节
if b1.get("shape_id"):
    call("add_animation", slide=2, shape_id=b1["shape_id"], effect="fly", kind="entrance", duration=0.4)
call("add_section", name="第二部分")
call("set_slide_hidden", slide=2, hidden=True)
call("set_slide_hidden", slide=2, hidden=False)

# 版式套用
call("set_layout", slide=2, layout="空白")

# 导出
call("export_pdf", path=os.path.join(OUT, "deck.pdf"))
call("save_as", path=os.path.join(OUT, "deck-copy.pptx"), format="pptx")

png = os.path.join(OUT, "v2-slide2.png")
ppt.run(lambda: ctx.pres().Slides(2).Export(png, "PNG", 1600, 900))
print("exported:", png)
print("lint:", run_tool(ctx, "lint_deck", {}).get("error_count"), "errors")
print("工具总数:", len(TOOLS))
