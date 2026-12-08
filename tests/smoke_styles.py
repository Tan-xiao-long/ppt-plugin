"""风格版式冒烟测试：六套风格各画一页，导出 PNG 与拼图，并跑版面体检。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent import render
from ppt_agent.com import PowerPoint
from ppt_agent.styles import STYLES, draw_slide

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)

ppt = PowerPoint()

PAGES = [
    ("midnight-executive", "cover", {
        "kicker": "2026 年度战略", "title": "把演示文稿\n交给智能体",
        "subtitle": "侧边栏接入大模型，直接操作正在编辑的 PPT", "footnote": "内部资料 · 请勿外传"}),
    ("midnight-executive", "bullets", {
        "kicker": "现状", "title": "现在的三个卡点",
        "bullets": [{"text": "排版靠手工", "detail": "一页 20 个形状，改一次字体要半小时"},
                    {"text": "风格不统一", "detail": "每页边距、字号、颜色都在飘"},
                    {"text": "改完不知道对不对", "detail": "没有渲染回看，只能靠肉眼"}]}),
    ("consulting-navy", "kpi", {
        "kicker": "关键指标", "title": "上线后的量化收益",
        "items": [{"value": "73%", "label": "制版时间下降", "note": "对比人工 4.2 小时"},
                  {"value": "12×", "label": "单页产出效率", "note": "含校对与重排"},
                  {"value": "0.4s", "label": "渲染回传延迟", "note": "1600px PNG"}]}),
    ("swiss-paper", "cards", {
        "kicker": "能力", "title": "四类工具覆盖全流程",
        "items": [{"title": "结构", "text": "增删页、复制、重排、节与母版"},
                  {"title": "样式", "text": "字体、字号、颜色、行距、段距、项目符号"},
                  {"title": "形状", "text": "文本框、几何形状、图片、表格、图表、连接线"},
                  {"title": "校验", "text": "渲染成图 + 越界/溢出/重叠检测"}]}),
    ("warm-editorial", "timeline", {
        "kicker": "路线", "title": "三步走",
        "items": [{"time": "Q1", "title": "工具层", "text": "把 COM 能力拆成可调用工具"},
                  {"time": "Q2", "title": "风格层", "text": "沉淀 6 套模板与 14 种版式"},
                  {"time": "Q3", "title": "闭环", "text": "渲染回传 + 自动校准"}]}),
    ("tech-grid", "chart", {
        "kicker": "数据", "title": "每页平均耗时（秒）",
        "chart": {"categories": ["人工", "模板", "Agent v1", "Agent v2"],
                  "series": [{"name": "耗时", "values": [128, 46, 19, 7]}]}}),
    ("apple-keynote", "quote", {
        "quote": "让模型只负责想内容，几何交给渲染器。", "author": "设计原则", "role": "Deterministic layout"}),
    ("apple-keynote", "closing", {"title": "谢谢", "subtitle": "现在可以开始改第一页了", "contact": "ppt-agent@local"}),
]


def build():
    pres = ppt.presentation()
    while pres.Slides.Count > 0:
        pres.Slides(1).Delete()
    paths = []
    log = []
    for i, (style_id, layout, data) in enumerate(PAGES, start=1):
        slide = pres.Slides.Add(pres.Slides.Count + 1, 12)
        data = {**data, "footer_index": i, "footer_label": STYLES[style_id]["name"]}
        info = draw_slide(ppt, slide, style_id, layout, data,
                          float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight))
        p = os.path.join(OUT, f"p{i:02d}-{style_id}-{layout}.png")
        render.export_slide(slide, p, 1600)
        paths.append(p)
        log.append(f"P{i} {style_id}/{layout} shapes={info['shape_count']}")
    sheet = render.contact_sheet(paths, os.path.join(OUT, "sheet.png"), cols=2, thumb_w=640)
    log.append(f"sheet={sheet}")
    lint = render.lint_presentation(pres)
    log.append(f"lint: slides={lint['slide_count']} errors={lint['error_count']}")
    for r in lint["reports"]:
        for issue in r["issues"]:
            log.append(f"  P{r['slide_index']} {issue['severity']:5s} {issue['kind']}: {issue['message']}")
    return log


for line in ppt.run(build):
    print(line)
