"""真 OMML 公式：LaTeX 子集 → OMML → 临时 pptx → 拷进当前文稿。

为什么绕这一圈：PowerPoint 的 COM 接口不暴露公式创建能力
（`TextRange2.MathZones.Add` 对自动化隐藏；OLE 的 Equation.DSMT4 只是空壳）。
但 pptx 包里的 OMML（Office Math Markup Language）是公开格式，所以我们
自己生成一页带公式的 pptx，再把它拷到用户正在编辑的文稿里 —— 得到的是
**原生公式对象**，双击能弹公式工具栏、能改分子分母。

开销：一段公式的 OMML 约 1–3 KB，临时 pptx 约 30 KB，可忽略。
"""
from __future__ import annotations

import os
import tempfile
import uuid
from typing import Any
from xml.sax.saxutils import escape

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "kappa": "κ", "lambda": "λ",
    "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ", "sigma": "σ",
    "tau": "τ", "phi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}

SYMBOLS = {
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "propto": "∝", "infty": "∞",
    "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃",
    "in": "∈", "notin": "∉", "subset": "⊂", "supset": "⊃",
    "cup": "∪", "cap": "∩", "rightarrow": "→", "to": "→",
    "leftarrow": "←", "Rightarrow": "⇒", "Leftrightarrow": "⇔",
    "ldots": "…", "cdots": "⋯", "degree": "°", "prime": "′",
    "emptyset": "∅", "angle": "∠", "perp": "⊥", "parallel": "∥",
}

NARY = {"int": ("∫", "subSup"), "iint": ("∬", "subSup"), "iiint": ("∭", "subSup"),
        "sum": ("∑", "undOvr"), "prod": ("∏", "undOvr"),
        "bigcup": ("⋃", "undOvr"), "bigcap": ("⋂", "undOvr")}

ACCENTS = {"hat": "\u0302", "bar": "\u0304", "tilde": "\u0303",
           "dot": "\u0307", "ddot": "\u0308", "vec": "\u20d7"}


# ---------------------------------------------------------------- 解析
def _read_cmd(s: str, i: int) -> tuple[str, int]:
    j = i
    while j < len(s) and s[j].isalpha():
        j += 1
    if j == i and i < len(s):
        return s[i], i + 1
    return s[i:j], j


def _read_group_raw(s: str, i: int) -> tuple[str, int]:
    if i >= len(s) or s[i] != "{":
        return "", i
    depth, j = 0, i
    while j < len(s):
        if s[j] == "{":
            depth += 1
        elif s[j] == "}":
            depth -= 1
            if depth == 0:
                break
        j += 1
    return s[i + 1:j], j + 1


def _skip_space(s: str, i: int) -> int:
    while i < len(s) and s[i] in " \t":
        i += 1
    return i


def _seq(s: str, i: int) -> tuple[list[Any], int]:
    out: list[Any] = []
    while i < len(s) and s[i] != "}":
        ch = s[i]
        if ch in "^_":
            i += 1
            atom, i = _atom(s, i)
            base = out.pop() if out else ("t", "")
            out.append(_script(base, ch, atom))
        elif ch == "{":
            inner, i = _seq(s, i + 1)
            i += 1
            out.extend(inner)
        elif ch == "\\":
            cmd, i = _read_cmd(s, i + 1)
            if cmd in NARY:
                ch_sym, loc = NARY[cmd]
                sub = sup = None
                i = _skip_space(s, i)
                while i < len(s) and s[i] in "^_":
                    which, i = s[i], i + 1
                    atom, i = _atom(s, i)
                    if which == "^":
                        sup = atom
                    else:
                        sub = atom
                    i = _skip_space(s, i)
                body, i = _seq(s, i)
                out.append(("nary", ch_sym, loc, sub, sup, body))
                return out, i
            node, i = _command(s, cmd, i)
            if node is not None:
                out.append(node)
        elif ch == " ":
            out.append(("t", " "))
            i += 1
        elif ch == "~":
            out.append(("t", " "))
            i += 1
        else:
            out.append(("t", ch))
            i += 1
    return out, i


def _atom(s: str, i: int) -> tuple[list[Any], int]:
    i = _skip_space(s, i)
    if i >= len(s):
        return [("t", "")], i
    if s[i] == "{":
        inner, i = _seq(s, i + 1)
        return inner, i + 1
    if s[i] == "\\":
        cmd, i = _read_cmd(s, i + 1)
        node, i = _command(s, cmd, i)
        return [node] if node else [("t", "")], i
    return [("t", s[i])], i + 1


def _script(base: Any, kind: str, atom: list[Any]) -> Any:
    if base[0] == "sSub" and kind == "^":
        return ("sSubSup", base[1], base[2], atom)
    if base[0] == "sSup" and kind == "_":
        return ("sSubSup", base[1], atom, base[2])
    return ("sSup" if kind == "^" else "sSub", base, atom)


def _command(s: str, cmd: str, i: int) -> tuple[Any, int]:
    if cmd in ("frac", "dfrac", "tfrac"):
        num_raw, i = _read_group_raw(s, i) if i < len(s) and s[i] == "{" else (s[i:i + 1], i + 1)
        den_raw, i = _read_group_raw(s, i) if i < len(s) and s[i] == "{" else (s[i:i + 1], i + 1)
        num, _ = _seq(num_raw, 0)
        den, _ = _seq(den_raw, 0)
        return ("frac", num, den), i
    if cmd == "sqrt":
        raw, i = _read_group_raw(s, i) if i < len(s) and s[i] == "{" else (s[i:i + 1], i + 1)
        body, _ = _seq(raw, 0)
        return ("rad", body), i
    if cmd in ACCENTS:
        raw, i = _read_group_raw(s, i) if i < len(s) and s[i] == "{" else (s[i:i + 1], i + 1)
        body, _ = _seq(raw, 0)
        return ("acc", ACCENTS[cmd], body), i
    if cmd in ("text", "mathrm", "operatorname"):
        raw, i = _read_group_raw(s, i)
        return ("t", raw, "p"), i
    if cmd == "mathbf":
        raw, i = _read_group_raw(s, i)
        return ("t", raw, "b"), i
    if cmd == "mathbb":
        raw, i = _read_group_raw(s, i)
        return ("t", "".join(BB.get(c, c) for c in raw)), i
    if cmd in ("mathcal", "mathscr", "mathit"):
        raw, i = _read_group_raw(s, i)
        return ("t", raw), i
    if cmd in ("left", "right"):
        if i < len(s):
            ch = s[i]
            i += 1
            return (None if ch == "." else ("t", ch)), i
        return None, i
    if cmd in (",", ";", " ", "quad", "qquad"):
        return ("t", " "), i
    if cmd in GREEK:
        return ("t", GREEK[cmd]), i
    if cmd in SYMBOLS:
        return ("t", SYMBOLS[cmd]), i
    return ("t", cmd), i


# ---------------------------------------------------------------- 序列化
BB = {"R": "ℝ", "N": "ℕ", "Z": "ℤ", "Q": "ℚ", "C": "ℂ", "E": "𝔼", "P": "ℙ"}


def _r(text: str, style: str | None = None) -> str:
    rpr = f'<m:rPr><m:sty m:val="{style}"/></m:rPr>' if style else ""
    return f'<m:r>{rpr}<m:t xml:space="preserve">{escape(text)}</m:t></m:r>'


def _ser(nodes: list[Any]) -> str:
    return "".join(_one(n) for n in nodes)


def _one(node: Any) -> str:
    kind = node[0]
    if kind == "t":
        style = node[2] if len(node) > 2 else None
        return _r(node[1], style) if node[1] else ""
    if kind == "frac":
        return f"<m:f><m:num>{_ser(node[1])}</m:num><m:den>{_ser(node[2])}</m:den></m:f>"
    if kind == "sSup":
        return f"<m:sSup><m:e>{_one(node[1])}</m:e><m:sup>{_ser(node[2])}</m:sup></m:sSup>"
    if kind == "sSub":
        return f"<m:sSub><m:e>{_one(node[1])}</m:e><m:sub>{_ser(node[2])}</m:sub></m:sSub>"
    if kind == "sSubSup":
        return (f"<m:sSubSup><m:e>{_one(node[1])}</m:e>"
                f"<m:sub>{_ser(node[2])}</m:sub><m:sup>{_ser(node[3])}</m:sup></m:sSubSup>")
    if kind == "rad":
        return (f"<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr>"
                f"<m:deg/><m:e>{_ser(node[1])}</m:e></m:rad>")
    if kind == "acc":
        return (f"<m:acc><m:accPr><m:chr m:val=\"{node[1]}\"/></m:accPr>"
                f"<m:e>{_ser(node[2])}</m:e></m:acc>")
    if kind == "nary":
        _, ch, loc, sub, sup, body = node
        hide = ""
        if sub is None:
            hide += '<m:subHide m:val="1"/>'
        if sup is None:
            hide += '<m:supHide m:val="1"/>'
        return (f"<m:nary><m:naryPr><m:chr m:val=\"{ch}\"/><m:limLoc m:val=\"{loc}\"/>{hide}</m:naryPr>"
                f"<m:sub>{_ser(sub or [])}</m:sub><m:sup>{_ser(sup or [])}</m:sup>"
                f"<m:e>{_ser(body)}</m:e></m:nary>")
    return ""


def latex_to_omml(latex: str) -> str:
    """返回完整的 <m:oMath> 片段。"""
    nodes, _ = _seq(str(latex), 0)
    return f"<m:oMath>{_ser(nodes)}</m:oMath>"


# ---------------------------------------------------------------- 生成 pptx
def build_equation_pptx(latex: str, out_path: str, width_in: float = 11.0,
                        height_in: float = 1.4, size_pt: float = 32,
                        align: str = "center") -> str:
    """生成一页只有公式的 pptx，供 PowerPoint 拷贝。"""
    from lxml import etree
    from pptx import Presentation
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(0.6), Inches(0.6),
                                   Inches(width_in), Inches(height_in))
    box.fill.background()
    box.line.fill.background()
    tf = box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    try:
        from pptx.enum.text import MSO_AUTO_SIZE
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:  # noqa: BLE001
        pass

    p = tf.paragraphs[0]
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                   "right": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.CENTER)
    p.font.size = Pt(size_pt)

    # 清掉默认 run，塞入 a14:m
    p_el = p._p
    for tag in ("a:r", "a:br", "a:fld"):
        for el in p_el.findall(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag.split(':')[1]}"):
            p_el.remove(el)
    frag = etree.fromstring(
        f'<a14:m xmlns:a14="{A14_NS}" xmlns:m="{M_NS}">{latex_to_omml(latex)}</a14:m>'.encode("utf-8"))
    p_el.append(frag)
    prs.save(out_path)
    return out_path


def temp_pptx_path() -> str:
    d = os.path.join(tempfile.gettempdir(), "ppt_agent_omml")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, f"eq-{uuid.uuid4().hex[:8]}.pptx")
