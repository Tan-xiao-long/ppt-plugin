"""验证：把临时 pptx 里的公式形状，拷到正在编辑的文稿中。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_agent import omml
from ppt_agent.com import PowerPoint

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
LATEX = r"\|\hat{y}-y\|_2 \le \frac{C}{\sqrt{n}}"

path = omml.temp_pptx_path()
omml.build_equation_pptx(LATEX, path, width_in=10.0, height_in=1.4, size_pt=34)
ppt = PowerPoint()


def probe():
    log = []
    app = ppt.app
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    slide = pres.Slides.Add(1, 12)

    tmp = app.Presentations.Open(path, ReadOnly=-1, WithWindow=0)
    log.append(f"temp opened shapes={tmp.Slides(1).Shapes.Count}")
    src = tmp.Slides(1).Shapes(1)
    try:
        src.Copy()
        log.append("copy OK")
    except Exception as exc:  # noqa: BLE001
        log.append(f"copy FAIL {str(exc)[:140]}")

    pasted = None
    for attempt in range(3):
        try:
            rng = slide.Shapes.Paste()
            pasted = rng.Item(1) if hasattr(rng, "Item") else rng
            log.append(f"paste OK attempt={attempt} id={pasted.Id} type={pasted.Type}")
            break
        except Exception as exc:  # noqa: BLE001
            log.append(f"paste FAIL attempt={attempt}: {str(exc)[:120]}")
    tmp.Close()

    if pasted is not None:
        try:
            pasted.Left, pasted.Top = 1.0 * 72, 2.6 * 72
            pasted.Width, pasted.Height = 11.0 * 72, 1.4 * 72
            log.append(f"moved: L={pasted.Left:.0f} T={pasted.Top:.0f} W={pasted.Width:.0f}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"move FAIL {str(exc)[:100]}")
        try:
            log.append(f"pasted text={pasted.TextFrame.TextRange.Text!r}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"text? {type(exc).__name__}")

    png = os.path.join(OUT, "omml-pasted.png")
    slide.Export(png, "PNG", 1600, 900)
    log.append(f"export {png}")
    return log


for line in ppt.run(probe):
    print(line)
