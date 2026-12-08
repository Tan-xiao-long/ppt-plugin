"""专项探测：标题占位符 / 数学公式 / TextRange2 高级字符格式。"""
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
    log = []

    # ---------- 1. 真标题占位符 ----------
    s = pres.Slides.Add(1, 11)  # ppLayoutTitleOnly
    try:
        title = s.Shapes.Title
        log.append(f"[title] Shapes.Title 可用: {title.Name!r} HasTextFrame={title.HasTextFrame}")
        title.TextFrame.TextRange.Text = "这是真标题占位符"
        log.append(f"[title] 写入后读回: {title.TextFrame.TextRange.Text!r}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[title] FAIL {exc}")

    # 空版式上有没有 Title？
    s2 = pres.Slides.Add(2, 12)
    try:
        t2 = s2.Shapes.Title
        log.append(f"[title] 空白版式 Shapes.Title -> {t2!r}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[title] 空白版式无 Title（预期）: {type(exc).__name__}")

    # ---------- 2. TextRange2 高级字符格式 ----------
    tb = s.Shapes.AddTextbox(1, 60, 200, 700, 80)
    tr2 = tb.TextFrame2.TextRange
    tr2.Text = "字符间距 ABC 上下标"
    results = {}
    for name, value in (("Font.Spacing", 4.0), ("Font.BaselineOffset", 0.3),
                        ("Font.Caps", 2), ("Font.SmallCaps", 0)):
        try:
            setattr(tr2.Font, name, value)
            results[name] = "OK"
        except Exception as exc:  # noqa: BLE001
            results[name] = f"FAIL {type(exc).__name__}"
    for name, value in (("ParagraphFormat.LeftIndent", 24.0),
                        ("ParagraphFormat.FirstLineIndent", -24.0)):
        try:
            setattr(tr2.ParagraphFormat, name, value)
            results[name] = "OK"
        except Exception as exc:  # noqa: BLE001
            results[name] = f"FAIL {type(exc).__name__}"
    log.append(f"[textrange2] {results}")

    # ---------- 3. 数学公式：OLE ----------
    ole_ok = False
    for cls in ("Equation.3", "Equation.DSMT4"):
        try:
            shp = s.Shapes.AddOLEObject(ClassType=cls, Left=60, Top=320, Width=200, Height=60)
            log.append(f"[ole] {cls} 成功 id={shp.Id}")
            ole_ok = True
            break
        except Exception as exc:  # noqa: BLE001
            log.append(f"[ole] {cls} 失败: {str(exc)[:110]}")

    # ---------- 4. 数学公式：Ribbon 命令 ----------
    try:
        ppt.app.CommandBars.ExecuteMso("EquationInsert")
        log.append(f"[mso] EquationInsert 调用成功，shapes={s.Shapes.Count}")
    except Exception as exc:  # noqa: BLE001
        log.append(f"[mso] EquationInsert 失败: {str(exc)[:110]}")

    # 新插入的形状是什么
    for i in range(1, s.Shapes.Count + 1):
        shp = s.Shapes(i)
        log.append(f"[shape] id={shp.Id} name={shp.Name!r} type={shp.Type} hasText={shp.HasTextFrame}")

    # ---------- 5. Unicode 数学文本 ----------
    mt = s.Shapes.AddTextbox(1, 60, 420, 800, 100)
    mt.TextFrame.TextRange.Text = "f(x) = ∫₀¹ x² dx  ∑ᵢ₌₁ⁿ aᵢ  √(a²+b²)  α β θ ≤ ≥ ≠ ∞"
    mt.TextFrame.TextRange.Font.NameAscii = "Cambria Math"
    mt.TextFrame.TextRange.Font.Size = 28
    log.append(f"[unicode-math] 写入: {mt.TextFrame.TextRange.Text!r}")

    p1 = os.path.join(OUT, "probe-math.png")
    s.Export(p1, "PNG", 1600, 900)
    log.append(f"[export] {p1}")
    return log


for line in ppt.run(probe):
    print(line)
