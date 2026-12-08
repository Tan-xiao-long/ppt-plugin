"""工具级验证：add_omml_equation 在真实页面上的效果与耗时。"""
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent.com import PowerPoint
from ppt_agent.tools import Ctx, TOOLS, run_tool

ppt = PowerPoint()
ctx = Ctx(ppt)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")


def call(name, **args):
    t0 = time.perf_counter()
    r = run_tool(ctx, name, args)
    dt = (time.perf_counter() - t0) * 1000
    flag = "OK " if r.get("ok") else "FAIL"
    info = "" if r.get("ok") else r.get("error", "")
    if r.get("ok"):
        info = " ".join(f"{k}={r[k]}" for k in ("slide", "shape_id", "native", "omml_bytes")
                        if k in r)
    print(f"{flag} {name:20s} {dt:6.0f}ms  {info}")
    return r


def reset():
    pres = ctx.pres()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    return 1


ppt.run(reset)

call("apply_style_slide", style="consulting-navy", layout="bullets",
     content={"title": "误差分析", "kicker": "第四章",
              "bullets": [{"text": "训练误差随样本量下降", "detail": "见下方公式"},
                          {"text": "测试误差存在下界", "detail": "由 VC 维决定"}]})

for i, latex in enumerate([
    r"\|\hat{y}-y\|_2 \le \frac{C}{\sqrt{n}}",
    r"\mathbb{E}[\hat{f}] - f = \mathrm{Bias}^2 + \mathrm{Var} + \sigma^2",
    r"\sum_{i=1}^{n}(y_i-\bar{y})^2 = \sum_{i=1}^{n}(\hat{y}_i-\bar{y})^2 + \sum_{i=1}^{n}(y_i-\hat{y}_i)^2",
]):
    call("add_omml_equation", slide=1, latex=latex, top=1.9 + i * 1.55, height=1.2,
         size=26 if i < 2 else 20, width=11.4)

png = os.path.join(OUT, "omml-tool.png")
ppt.run(lambda: ctx.pres().Slides(1).Export(png, "PNG", 1600, 900))
print("exported:", png)
lint = run_tool(ctx, "lint_deck", {})
print("lint errors:", lint.get("error_count"))
print("工具总数:", len(TOOLS))
