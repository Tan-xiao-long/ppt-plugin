"""工具层冒烟：尽可能多地把工具跑一遍，看有没有 COM 层错误。"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent.com import PowerPoint
from ppt_agent.tools import Ctx, TOOLS, run_tool

ppt = PowerPoint()
ctx = Ctx(ppt)


def call(tool_name, **args):
    r = run_tool(ctx, tool_name, args)
    flag = "OK " if r.get("ok") else "FAIL"
    extra = ""
    if r.get("ok"):
        keys = [k for k in ("slide", "shape_id", "count", "slide_count", "issue_count")
                if k in r]
        extra = " ".join(f"{k}={r[k]}" for k in keys)
    else:
        extra = r.get("error", "")
    print(f"{flag} {tool_name:20s} {extra}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return pres


ppt.run(reset)

call("list_styles")
call("get_deck_info")
call("add_slide")
r = call("apply_style_slide", style="midnight-executive", layout="cover",
         content={"kicker": "工具测试", "title": "全量能力验证", "subtitle": "覆盖字体/形状/颜色/线条/表格/图表/动效"})
cover_slide = r.get("slide")

call("apply_style_slide", style="consulting-navy", layout="bullets",
     content={"title": "工具箱", "bullets": [{"text": "形状", "detail": "矩形、圆角、圆、箭头"},
                                             {"text": "文字", "detail": "字体、字号、颜色、行距"},
                                             {"text": "效果", "detail": "填充、描边、阴影"}]})

tb = call("add_textbox", slide=cover_slide, text="手工文本框 ABC 123", left=1.0, top=5.6,
          width=6, height=0.8, font_size=20, color="#F2C14E", bold=True)
if tb.get("shape_id"):
    sid = tb["shape_id"]
    call("set_font", slide=cover_slide, shape_id=sid, name="微软雅黑", size=22, italic=True)
    call("set_paragraph", slide=cover_slide, shape_id=sid, line_spacing=1.4, align="left")
    call("set_text_frame", slide=cover_slide, shape_id=sid, anchor="middle")
    call("set_text", slide=cover_slide, shape_id=sid, text="手工文本框（已改字体）", mode="replace")

box = call("add_shape", slide=cover_slide, shape="rounded_rectangle", left=8.2, top=5.4,
           width=2.4, height=0.9, fill={"type": "solid", "color": "#F2C14E"},
           text="胶囊按钮", font_size=14, color="#0B1220")
if box.get("shape_id"):
    call("set_fill", slide=cover_slide, shape_id=box["shape_id"], type="gradient",
         colors=["#F2C14E", "#B4552D"], angle=45)
    call("set_line", slide=cover_slide, shape_id=box["shape_id"], color="#FFFFFF", width=1.5, dash="dash")
    call("set_effects", slide=cover_slide, shape_id=box["shape_id"], shadow=True,
         shadow_blur=12, shadow_offset=6, shadow_transparency=0.5)
    call("set_rotation", slide=cover_slide, shape_id=box["shape_id"], angle=0)
    call("duplicate_shape", slide=cover_slide, shape_id=box["shape_id"], dx=-0.2, dy=-1.1)
    call("set_zorder", slide=cover_slide, shape_id=box["shape_id"], action="bring_to_front")
    call("add_animation", slide=cover_slide, shape_id=box["shape_id"], effect="fade", duration=0.6)

line = call("add_line", slide=cover_slide, x1=1.0, y1=5.3, x2=7.2, y2=5.3,
            color="#4C8DFF", width=2, end_arrow="triangle")

tbl = call("add_table", slide=cover_slide, headers=["能力", "覆盖度", "备注"],
           rows=[["字体", "100%", "中西文分离"], ["形状", "100%", "20+ 类型"], ["效果", "90%", "阴影/发光"]],
           left=6.6, top=2.6, width=5.4, height=2.2, font_size=11)

if tbl.get("shape_id"):
    call("set_table_cell", slide=cover_slide, shape_id=tbl["shape_id"], row=2, col=2, text="100% ✓")

call("set_transition", slide=cover_slide, effect="fade", duration=0.5)
call("set_notes", slide=cover_slide, text="这是演讲者备注：讲清楚工具有多少。")
call("get_notes", slide=cover_slide)
call("get_shape", slide=cover_slide, shape_id=box.get("shape_id") or 1)
call("get_slide", slide=cover_slide)
call("list_slides")

rs = call("render_slide", slide=cover_slide)
print("  preview:", rs.get("image"))
print("  issues :", json.dumps(rs.get("issues", []), ensure_ascii=False)[:400])

call("duplicate_slide", slide=cover_slide)
call("move_slide", slide=3, to=2)
call("add_slide", position=3)
call("delete_slide", slide=3)
call("go_to_slide", slide=1)
call("lint_deck")
rd = call("render_deck")
print("  sheet:", rd.get("image"))
call("set_background", slide=2, gradient=["#0B1220", "#1B2A4A"], angle=90)
call("render_slide", slide=2)
print("\n工具总数:", len(TOOLS))
