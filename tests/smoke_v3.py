"""第二批能力验证：图表编辑 / 占位符填充 / 快照 / 母版与字体 / 放映 / 媒体。"""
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
        f"{k}={r[k]}" for k in ("slide", "shape_id", "count", "series", "id", "slides",
                                "replaced", "layouts_updated", "from_slide")
        if k in r)
    print(f"{flag} {tool_name:22s} {info}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return 1


ppt.run(reset)

# ---------- 占位符 ----------
r = call("add_slide", layout="title_and_content")
s1 = r.get("slide")
call("list_placeholders", slide=s1)
call("fill_placeholder", slide=s1, type="title", text="季度经营分析", font_size=32, bold=True)
call("fill_placeholder", slide=s1, type="body",
     text="营收同比增长 23%\r毛利率提升 2.1 个百分点\r新客户 148 家", font_size=18)

# ---------- 图表 ----------
call("add_slide")
chart = call("add_chart", slide=2, chart_type="column_clustered",
             categories=["Q1", "Q2", "Q3", "Q4"],
             series=[{"name": "营收", "values": [120, 180, 150, 210]},
                     {"name": "成本", "values": [80, 95, 92, 110]}],
             left=0.9, top=1.6, width=7.4, height=4.4, title="收入结构")
if chart.get("shape_id"):
    call("update_chart_data", slide=2, shape_id=chart["shape_id"],
         categories=["Q1", "Q2", "Q3", "Q4"],
         series=[{"name": "营收", "values": [130, 190, 160, 230]},
                 {"name": "成本", "values": [85, 100, 96, 118]},
                 {"name": "利润", "values": [45, 90, 64, 112]}])
    call("set_chart_style", slide=2, shape_id=chart["shape_id"], chart_type="line_markers",
         legend="bottom", title="收入结构（万）", data_labels=True,
         colors=["#12305C", "#C9A227", "#2E7D6B"], font_size=12)

# ---------- 快照 / 母版 / 字体 ----------
snap = call("snapshot", label="图表改完")
call("list_snapshots")
call("set_font", slide=s1, shape_id=2, name="微软雅黑", size=32)
call("replace_fonts", old="微软雅黑", new="思源黑体", scope="all")
call("set_master_background", color="#FAFAF8", all_layouts=True)
if snap.get("id"):
    call("open_snapshot", id=snap["id"])

# ---------- 放映 ----------
call("start_slideshow", from_slide=1, fullscreen=False)
call("goto_show_slide", slide=2)
call("end_slideshow")

png = os.path.join(OUT, "v3-slides.png")
ppt.run(lambda: ctx.pres().Slides(1).Export(png, "PNG", 1600, 900))
png2 = os.path.join(OUT, "v3-chart.png")
ppt.run(lambda: ctx.pres().Slides(2).Export(png2, "PNG", 1600, 900))
print("exported:", png, png2)
print("lint errors:", run_tool(ctx, "lint_deck", {}).get("error_count"))
print("工具总数:", len(TOOLS))
