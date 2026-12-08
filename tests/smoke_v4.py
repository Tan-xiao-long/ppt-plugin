"""第三批验证：逆向版式 / 联网搜索 / 生图。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(os.path.dirname(__file__))))

from ppt_agent.com import PowerPoint
from ppt_agent.tools import Ctx, TOOLS, run_tool

ppt = PowerPoint()
ctx = Ctx(ppt)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def call(tool_name, **args):
    r = run_tool(ctx, tool_name, args)
    flag = "OK " if r.get("ok") else "FAIL"
    detail = r.get("error", "") if not r.get("ok") else ""
    if r.get("ok"):
        keys = ("style_id", "provider", "path", "shape_id", "slide", "slides_sampled", "bytes")
        detail = " ".join(f"{k}={r[k]}" for k in keys if k in r)
    print(f"{flag} {tool_name:18s} {detail}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return 1


ppt.run(reset)

# 用之前导出的副本当"参考稿"
ref = os.path.join(OUT, "deck-copy.pptx")
if not os.path.exists(ref):
    ref = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "snapshots")
    files = [f for f in os.listdir(ref) if f.endswith(".pptx")] if os.path.isdir(ref) else []
    ref = os.path.join(ref, files[0]) if files else ref
print("reference:", ref, os.path.exists(ref))

ex = call("extract_style", path=ref, name="参考稿风格")
if ex.get("style_id"):
    print("   palette:", ex["pack"]["colors"])
    print("   fonts:", ex["pack"]["fonts"], "type:", ex["pack"]["type"])
    call("apply_style_slide", style=ex["style_id"], layout="cover",
         content={"kicker": "EXTRACTED", "title": "用参考稿的调性画新页",
                  "subtitle": "配色/字体/字号层级都来自那份文件"})
    call("apply_style_slide", style=ex["style_id"], layout="cards",
         content={"title": "提取到的设计规则",
                  "items": [{"title": "配色", "text": "背景/主色/强调色"},
                            {"title": "字体", "text": "中西文分别提取"},
                            {"title": "字号", "text": "按出现频率推断层级"}]})

# 搜索 / 生图（mock）
call("web_search", query="2026 年 AI 演示文稿趋势", count=3)
img = call("generate_image", prompt="深蓝色抽象的神经网络连接图，极简风格", width=1024, height=576)
if img.get("path"):
    call("add_picture", slide=1, path=img["path"], left=1.0, top=4.6, width=4.4, height=2.48)

png = os.path.join(OUT, "v4-extracted.png")
ppt.run(lambda: ctx.pres().Slides(1).Export(png, "PNG", 1600, 900))
png2 = os.path.join(OUT, "v4-cards.png")
ppt.run(lambda: ctx.pres().Slides(2).Export(png2, "PNG", 1600, 900))
print("exported:", png)
print("工具总数:", len(TOOLS))
