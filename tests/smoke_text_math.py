"""新能力验证：真标题占位符 / 字符格式 / 缩进 / LaTeX 富文本公式 / formula 版式。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent import render
from ppt_agent.com import PowerPoint
from ppt_agent.tools import Ctx, TOOLS, run_tool

ppt = PowerPoint()
ctx = Ctx(ppt)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)


def call(name, **args):
    r = run_tool(ctx, name, args)
    flag = "OK " if r.get("ok") else "FAIL"
    info = "" if r.get("ok") else r.get("error", "")
    if r.get("ok"):
        info = " ".join(f"{k}={r[k]}" for k in ("slide", "shape_id", "text", "runs", "exists")
                        if k in r)
    print(f"{flag} {name:22s} {info}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return 1


ppt.run(reset)

# 1. 真标题占位符
r = call("add_slide", layout="title_only")
s1 = r["slide"]
call("set_title", slide=s1, text="第三章 求解方法", size=34, color="#12305C", bold=True)
call("get_title", slide=s1)

# 2. 字符格式全开
tb = call("add_textbox", slide=s1, text="字符格式：字距 +2pt，下划线，小型大写 ABC",
          left=1.0, top=2.4, width=9.0, height=0.7, font_size=20, color="#1B2430")
if tb.get("shape_id"):
    call("set_character_format", slide=s1, shape_id=tb["shape_id"], spacing=2.0,
         underline_style="dash", underline_color="#B4552D", small_caps=True, kerning=14)
    call("set_indent", slide=s1, shape_id=tb["shape_id"], left=24, first_line=-24)
    call("set_character_format", slide=s1, shape_id=tb["shape_id"], superscript=False,
         subscript=False)

# 3. 手写公式
formulas = [
    (r"f(x)=\int_0^1 x^2\,dx", 3.2),
    (r"\frac{a+b}{2} \ge \sqrt{ab}", 4.1),
    (r"\sum_{i=1}^{n} a_i = \frac{n(n+1)}{2}", 5.0),
]
for latex, top in formulas:
    call("add_equation", slide=s1, latex=latex, top=top, size=26, color="#1B2430", align="left",
         left=1.0, width=10.0, height=0.7)

# 4. formula 版式
call("apply_style_slide", style="tech-grid", layout="formula",
     content={"title": "误差上界", "kicker": "理论", "latex": r"\|\hat{y}-y\|_2 \le \frac{C}{\sqrt{n}}",
              "note": "样本量 n 增大时误差按 1/√n 收敛"})

p1 = os.path.join(OUT, "text-math-1.png")
p2 = os.path.join(OUT, "text-math-2.png")
ppt.run(lambda: ctx.pres().Slides(1).Export(p1, "PNG", 1600, 900))
ppt.run(lambda: ctx.pres().Slides(2).Export(p2, "PNG", 1600, 900))
print("exported:", p1, p2)
lint = run_tool(ctx, "lint_deck", {})
print("lint slides:", lint.get("slide_count"), "errors:", lint.get("error_count"))
for rep in lint.get("reports", []):
    for issue in rep["issues"]:
        print(f"  P{rep['slide_index']} {issue['severity']} {issue['kind']}: {issue['message']}")
print("工具总数:", len(TOOLS))
