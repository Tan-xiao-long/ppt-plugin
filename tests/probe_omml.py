"""验证生成的 OMML pptx 在 PowerPoint 里是否渲染成真公式。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent import omml
from ppt_agent.com import PowerPoint

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)

LATEX = r"f(x)=\int_0^1 x^2\,dx \le \frac{\sqrt{n}}{2}"
print("omml bytes:", len(omml.latex_to_omml(LATEX)))
print("omml:", omml.latex_to_omml(LATEX)[:220], "...")

path = omml.temp_pptx_path()
omml.build_equation_pptx(LATEX, path, width_in=11.0, height_in=1.6, size_pt=32)
print("pptx:", path, os.path.getsize(path), "bytes")

ppt = PowerPoint()


def probe():
    app = ppt.app
    pres = app.Presentations.Open(path, ReadOnly=-1, WithWindow=0)
    log = [f"slides={pres.Slides.Count} shapes={pres.Slides(1).Shapes.Count}"]
    sh = pres.Slides(1).Shapes(1)
    log.append(f"shape: id={sh.Id} type={sh.Type} name={sh.Name!r} hasText={sh.HasTextFrame}")
    try:
        log.append(f"text={sh.TextFrame.TextRange.Text!r}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"text? {type(exc).__name__}")
    png = os.path.join(OUT, "omml-1.png")
    pres.Slides(1).Export(png, "PNG", 1600, 900)
    log.append(f"export {png}")
    pres.Close()
    return log


for line in ppt.run(probe):
    print(line)
