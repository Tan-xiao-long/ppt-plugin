"""LaTeX 子集 → 富文本公式。

PowerPoint 的原生公式对象（OMML）在 COM 里没有可用的创建接口：
  · TextRange2.MathZones 存在，但 Add 方法对自动化隐藏（晚绑定/早绑定都拿不到）；
  · OLE 的 Equation.DSMT4 能插入，但是空壳，写不进内容。
所以这里走「富文本公式」：把 LaTeX 拆成 正文/上标/下标 三段，用 Font2 的
Superscript / Subscript 真正做上下标，字体用 Cambria Math。
结果仍是一段可编辑文字，能改字、能随主题换色换字号。
"""
from __future__ import annotations

import re
from typing import Any

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ",
    "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ", "chi": "χ",
    "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ",
    "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ",
    "Psi": "Ψ", "Omega": "Ω",
}

SYMBOLS = {
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "propto": "∝", "infty": "∞",
    "partial": "∂", "nabla": "∇", "int": "∫", "iint": "∬", "iiint": "∭",
    "sum": "∑", "prod": "∏", "lim": "lim", "exp": "exp", "log": "log",
    "in": "∈", "notin": "∉", "subset": "⊂", "supset": "⊃", "cup": "∪",
    "cap": "∩", "forall": "∀", "exists": "∃", "emptyset": "∅",
    "rightarrow": "→", "to": "→", "leftarrow": "←", "Rightarrow": "⇒",
    "Leftrightarrow": "⇔", "leftrightarrow": "↔", "vdash": "⊢",
    "ldots": "…", "cdots": "⋯", "degree": "°", "prime": "′",
    "sin": "sin", "cos": "cos", "tan": "tan", "max": "max", "min": "min",
    "arg": "arg", "det": "det", "|": "‖",
}

_RUN = tuple[str, str]  # (text, "n" | "sup" | "sub")


ACCENTS = {
    "hat": "\u0302", "bar": "\u0304", "vec": "\u20d7", "tilde": "\u0303",
    "dot": "\u0307", "ddot": "\u0308", "widehat": "\u0302", "overline": "\u0304",
}


def _read_group(s: str, i: int) -> tuple[list[_RUN], int]:
    """从 i（指向 '{'）读一个分组，返回 (runs, 新的 i)。"""
    if i >= len(s) or s[i] != "{":
        return [], i
    depth, j = 0, i
    while j < len(s):
        if s[j] == "{":
            depth += 1
        elif s[j] == "}":
            depth -= 1
            if depth == 0:
                break
        j += 1
    inner = s[i + 1:j]
    return _parse(inner), j + 1


def _read_raw_group(s: str, i: int) -> tuple[str, int]:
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


def _read_cmd(s: str, i: int) -> tuple[str, int]:
    j = i
    while j < len(s) and (s[j].isalpha() or s[j] == "|"):
        j += 1
    if j == i and i < len(s):
        return s[i], i + 1
    return s[i:j], j


def _script(s: str, i: int, style: str) -> tuple[list[_RUN], int]:
    """处理 ^ 或 _ 之后的一个 token（单字符或分组）。"""
    if i < len(s) and s[i] == "{":
        runs, i = _read_group(s, i)
        return [(t, style if st == "n" else st) for t, st in runs], i
    if i < len(s):
        return [(s[i], style)], i + 1
    return [], i


def _parse(s: str) -> list[_RUN]:
    out: list[_RUN] = []
    i = 0
    while i < len(s):
        c = s[i]
        if c == "\\":
            cmd, i = _read_cmd(s, i + 1)
            if cmd in ("frac", "dfrac", "tfrac"):
                num, i = _read_group(s, i) if i < len(s) and s[i] == "{" else ([(s[i], "n")], i + 1)
                den, i = _read_group(s, i) if i < len(s) and s[i] == "{" else ([(s[i], "n")], i + 1)
                out.append(("(", "n"))
                out.extend(num)
                out.append((")/(", "n"))
                out.extend(den)
                out.append((")", "n"))
            elif cmd == "sqrt":
                body, i = _read_group(s, i) if i < len(s) and s[i] == "{" else ([(s[i], "n")], i + 1)
                out.append(("√(", "n"))
                out.extend(body)
                out.append((")", "n"))
            elif cmd in ("text", "mathrm", "mathbf", "operatorname"):
                text, i = _read_raw_group(s, i)
                out.append((text, "n"))
            elif cmd in ACCENTS:
                body, i = _read_group(s, i) if i < len(s) and s[i] == "{" else ([(s[i], "n")], i + 1)
                mark = ACCENTS[cmd]
                if body:
                    out.extend(body[:-1])
                    last_text, last_style = body[-1]
                    if last_text:
                        out.append((last_text[:-1] + last_text[-1] + mark, last_style))
                    else:
                        out.append((mark, last_style))
                else:
                    out.append((mark, "n"))
            elif cmd in ("left", "right"):
                if i < len(s):
                    ch = s[i]
                    out.append(("" if ch == "." else ch, "n"))
                    i += 1
            elif cmd in (",", ";", " ", "quad", "qquad"):
                out.append((" ", "n"))
            elif cmd in GREEK:
                out.append((GREEK[cmd], "n"))
            elif cmd in SYMBOLS:
                out.append((SYMBOLS[cmd], "n"))
            else:
                out.append((cmd, "n"))
        elif c in "^_":
            style = "sup" if c == "^" else "sub"
            runs, i = _script(s, i + 1, style)
            out.extend(runs)
        elif c in "{}":
            i += 1
        elif c == "~":
            out.append((" ", "n"))
            i += 1
        else:
            out.append((c, "n"))
            i += 1
    return out


def latex_to_runs(latex: str) -> list[_RUN]:
    return _parse(str(latex))


def runs_text(runs: list[_RUN]) -> str:
    return "".join(t for t, _ in runs)


def runs_to_latex_free(runs: list[_RUN]) -> str:
    """带上下标标记的可读文本，用于日志。"""
    parts = []
    for text, style in runs:
        parts.append(f"^{text}^" if style == "sup" else (f"_{text}_" if style == "sub" else text))
    return "".join(parts)


def apply_runs(shape: Any, runs: list[_RUN], size: float, color: str | None = None,
               font: str = "Cambria Math", east_font: str = "微软雅黑") -> None:
    """把 runs 写进文本框，用 Font2 做真正的上下标。

    注意：TextRange2.Characters(start, length) 在 PowerPoint 里会报「不支持集合」，
    所以改用 InsertAfter —— 它返回刚插入那段的 TextRange2，可直接设 Superscript/Subscript。
    """
    from . import colors as colors_mod

    tr = shape.TextFrame2.TextRange
    tr.Text = ""
    written: list[tuple[Any, str]] = []
    try:
        for text, style in runs:
            if not text:
                continue
            rng = tr.InsertAfter(text)
            written.append((rng, style))
    except Exception:  # noqa: BLE001 - 个别形状不支持插入，退回整段写入
        tr.Text = runs_text(runs)
        written = []
    tr.Font.NameAscii = font
    tr.Font.Name = font
    tr.Font.NameFarEast = east_font
    tr.Font.Size = float(size)
    if color:
        tr.Font.Fill.ForeColor.RGB = colors_mod.bgr(color)
    for rng, style in written:
        if style == "sup":
            rng.Font.Subscript = 0
            rng.Font.Superscript = -1
            rng.Font.Size = float(size) * 0.62
        elif style == "sub":
            rng.Font.Superscript = 0
            rng.Font.Subscript = -1
            rng.Font.Size = float(size) * 0.62
