"""探测 3：MathZones 原生公式 + Font2/ParagraphFormat2 正确属性名。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ppt_agent.com import PowerPoint

ppt = PowerPoint()
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
os.makedirs(OUT, exist_ok=True)


def probe():
    pres = ppt.presentation()
    while pres.Slides.Count:
        pres.Slides(1).Delete()
    s = pres.Slides.Add(1, 12)
    log = []

    # ---------- A. Font2 真实属性 ----------
    tb = s.Shapes.AddTextbox(1, 60, 40, 600, 60)
    tr2 = tb.TextFrame2.TextRange
    tr2.Text = "字符格式 ABC 123"
    for name, val in (("Spacing", 3.0), ("BaselineOffset", 0.35), ("Allcaps", -1),
                      ("Smallcaps", -1), ("Subscript", -1), ("Superscript", 0),
                      ("Kerning", 12.0), ("Strike", 0)):
        try:
            setattr(tr2.Font, name, val)
            log.append(f"[font2] {name:16s} 写 {val} -> 读 {getattr(tr2.Font, name)}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"[font2] {name:16s} FAIL {type(exc).__name__}: {str(exc)[:60]}")

    pf = tr2.ParagraphFormat
    for name, val in (("LeftIndent", 28.0), ("FirstLineIndent", -28.0), ("RightIndent", 12.0),
                      ("IndentLevel", 1)):
        try:
            setattr(pf, name, val)
            log.append(f"[para2] {name:16s} 写 {val} -> 读 {getattr(pf, name)}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"[para2] {name:16s} FAIL {type(exc).__name__}: {str(exc)[:60]}")

    # ---------- B. MathZones ----------
    for label, text in (
        ("幂与积分", "f(x)=∫_0^1 x^2 dx"),
        ("分式", "a/b + (x+1)/(x-1)"),
        ("根号", "√(a^2+b^2)"),
        ("求和", "∑_(i=1)^n a_i"),
    ):
        box = s.Shapes.AddTextbox(1, 60, 140 + 90 * ["幂与积分", "分式", "根号", "求和"].index(label),
                                  700, 70)
        t2 = box.TextFrame2.TextRange
        t2.Text = text
        t2.Font.Size = 26
        try:
            zones = t2.MathZones
            zone = zones.Add(t2)
            log.append(f"[math] {label}: count={zones.Count} zone_text={zone.TextRange.Text!r}")
        except Exception as exc:  # noqa: BLE001
            log.append(f"[math] {label}: FAIL {type(exc).__name__}: {str(exc)[:110]}")

    p1 = os.path.join(OUT, "probe-mathzones.png")
    s.Export(p1, "PNG", 1600, 900)
    log.append(f"[export] {p1}")
    return log


for line in ppt.run(probe):
    print(line)
