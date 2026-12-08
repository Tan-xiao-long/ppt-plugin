"""逆向版式：从一份参考 PPT 里提取配色、字体、字号层级、页边距，注册成新的风格包。

不是"复制模板"（用 apply_template 就行），而是把参考稿的**设计规律**抽出来，
让 apply_style_slide 能用同样的调性画全新内容。
"""
from __future__ import annotations

import colorsys
import os
from collections import Counter
from typing import Any

from . import colors, styles

MAX_SLIDES = 30


def _bgr_hex(value: int) -> str:
    return colors.from_bgr(int(value))


def _saturation(hex_color: str) -> float:
    rgb = colors.parse(hex_color) or (0, 0, 0)
    h, l, s = colorsys.rgb_to_hls(*(c / 255 for c in rgb))
    return s * (1 - abs(l - 0.5) * 0.9)  # 太亮太暗的都降权


def _collect(pres: Any) -> dict[str, Any]:
    fill_counter: Counter = Counter()
    text_counter: Counter = Counter()
    font_cn: Counter = Counter()
    font_en: Counter = Counter()
    sizes: list[float] = []
    lefts: list[float] = []
    bg_counter: Counter = Counter()
    slide_w = float(pres.PageSetup.SlideWidth)
    slide_h = float(pres.PageSetup.SlideHeight)

    for si in range(1, min(pres.Slides.Count, MAX_SLIDES) + 1):
        slide = pres.Slides(si)
        try:
            bg = _bgr_hex(slide.Background.Fill.ForeColor.RGB)
            if bg.upper() != "#FFFFFF":
                bg_counter[bg] += 1
        except Exception:  # noqa: BLE001
            pass
        for i in range(1, slide.Shapes.Count + 1):
            sh = slide.Shapes(i)
            try:
                if sh.Fill.Visible != 0:
                    fill_counter[_bgr_hex(sh.Fill.ForeColor.RGB)] += 3
            except Exception:  # noqa: BLE001
                pass
            try:
                if not sh.HasTextFrame or not sh.TextFrame.HasText:
                    continue
                tr = sh.TextFrame.TextRange
                text_counter[_bgr_hex(tr.Font.Color.RGB)] += 2
                size = float(tr.Font.Size or 0)
                if size > 0:
                    sizes.append(size)
                cn = str(sh.TextFrame2.TextRange.Font.NameFarEast or "")
                en = str(sh.TextFrame2.TextRange.Font.NameAscii or "")
                if cn:
                    font_cn[cn] += 1
                if en:
                    font_en[en] += 1
                lefts.append(float(sh.Left) / 72.0)
            except Exception:  # noqa: BLE001
                continue

    return {"fills": fill_counter, "texts": text_counter, "bg": bg_counter,
            "font_cn": font_cn, "font_en": font_en, "sizes": sizes, "lefts": lefts,
            "slide": (slide_w, slide_h)}


def _pick_palette(data: dict[str, Any]) -> dict[str, str]:
    bg = data["bg"].most_common(1)[0][0] if data["bg"] else "#FFFFFF"
    text = data["texts"].most_common(1)[0][0] if data["texts"] else "#1A1A1A"
    fills = [c for c, _ in data["fills"].most_common(12) if c.upper() != bg.upper()]
    # 强调色 = 饱和度最高的填充色
    accent = max(fills, key=_saturation) if fills else "#4C8DFF"
    # 主色 = 出现最多且不是强调色的那个
    primary = next((c for c in fills if c != accent), accent)
    muted = colors.mix(text, bg, 0.45)
    line = colors.mix(text, bg, 0.82)
    surface = colors.mix(bg, text, 0.06)
    return {"bg": bg, "surface": surface, "primary": primary, "accent": accent,
            "text": text, "muted": muted, "line": line}


def _pick_type_scale(sizes: list[float]) -> dict[str, float]:
    if not sizes:
        return {"cover": 46, "h1": 30, "h2": 19, "body": 14, "small": 11, "kpi": 40}
    ordered = sorted(sizes)
    biggest = ordered[-1]
    body = ordered[len(ordered) // 3] if len(ordered) > 3 else ordered[0]
    body = max(10.0, min(body, 18.0))
    return {
        "cover": round(min(biggest * 1.05, 64), 0),
        "h1": round(min(max(biggest * 0.62, 22), 40), 0),
        "h2": round(min(max(body * 1.35, 15), 24), 0),
        "body": round(body, 0),
        "small": round(max(body * 0.75, 9), 0),
        "kpi": round(min(biggest * 0.9, 56), 0),
    }


def extract_style(ppt: Any, path: str, name: str | None = None) -> dict[str, Any]:
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    app = ppt.app
    pres = app.Presentations.Open(os.path.abspath(path), ReadOnly=-1, WithWindow=0)
    try:
        data = _collect(pres)
        slide_count = int(pres.Slides.Count)
    finally:
        try:
            pres.Close()
        except Exception:  # noqa: BLE001
            pass

    palette = _pick_palette(data)
    scale = _pick_type_scale(data["sizes"])
    cn = data["font_cn"].most_common(1)[0][0] if data["font_cn"] else "Microsoft YaHei"
    en = data["font_en"].most_common(1)[0][0] if data["font_en"] else "Segoe UI"
    margins = sorted(data["lefts"])[:max(1, len(data["lefts"]) // 4)] if data["lefts"] else [0.85]
    margin_in = round(max(0.4, min(sum(margins) / len(margins), 1.6)), 2)

    slug = os.path.splitext(os.path.basename(path))[0]
    style_id = "x-" + "".join(c if c.isalnum() else "-" for c in slug.lower())[:24].strip("-")
    pack = {
        "name": name or f"提取自 {slug}",
        "description": f"从 {os.path.basename(path)} 提取：{slide_count} 页参考稿的配色与字号规律",
        "colors": palette,
        "fonts": {"title": cn, "body": cn, "latin_title": en, "latin_body": en},
        "type": scale,
        "radius": 0.06,
        "margin_in": margin_in,
    }
    styles.STYLES[style_id] = pack
    return {"style_id": style_id, "pack": pack, "slides_sampled": slide_count,
            "margin_in": margin_in}
