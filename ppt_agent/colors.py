"""颜色工具。

PowerPoint COM 的 Color.RGB 是 BGR 字节序（VBA RGB() 的返回值），
即 0xBBGGRR。这里统一用 "#RRGGBB" 作为外部表示，出入都转换。
"""
from __future__ import annotations

import re

NAMED = {
    "black": "#000000", "white": "#FFFFFF", "red": "#FF0000", "green": "#00A650",
    "blue": "#0066FF", "yellow": "#FFD400", "orange": "#FF7A00", "purple": "#7B4DFF",
    "pink": "#FF5C9E", "gray": "#808080", "grey": "#808080", "silver": "#C0C0C0",
    "navy": "#0B2545", "teal": "#008C8C", "gold": "#D4AF37", "brown": "#8B5E3C",
    "transparent": "none", "none": "none",
}

_HEX = re.compile(r"^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$")
_RGB = re.compile(r"^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)")


class ColorError(ValueError):
    pass


def parse(value: str | None, default: str = "none") -> tuple[int, int, int] | None:
    """'#1F3A93' / '1F3A93' / '#fff' / 'rgb(31,58,147)' / 'navy' -> (r,g,b)；'none' -> None。"""
    if value is None:
        value = default
    v = str(value).strip().lower()
    if v in ("", "none", "transparent", "null"):
        return None
    if v in NAMED:
        v = NAMED[v]
        if v == "none":
            return None
    m = _HEX.match(v)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    m = _RGB.match(v)
    if m:
        return tuple(min(255, int(x)) for x in m.groups())  # type: ignore[return-value]
    raise ColorError(f"无法识别的颜色: {value!r}（用 #RRGGBB）")


def to_bgr(rgb: tuple[int, int, int]) -> int:
    r, g, b = rgb
    return (b << 16) | (g << 8) | r


def from_bgr(value: int) -> str:
    v = int(value)
    return f"#{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"


def bgr(value: str | None, default: str = "none") -> int | None:
    """外部颜色 -> COM 可用的 BGR 整数。"""
    rgb = parse(value, default)
    return None if rgb is None else to_bgr(rgb)


def hexstr(value: str | None, default: str = "none") -> str | None:
    rgb = parse(value, default)
    return None if rgb is None else "#{:02X}{:02X}{:02X}".format(*rgb)


# ---------- 亮度 / 对比度 ----------
def _srgb_to_lin(c: float) -> float:
    c = c / 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def luminance(rgb: tuple[int, int, int]) -> float:
    r, g, b = (_srgb_to_lin(x) for x in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a: tuple[int, int, int], b: tuple[int, int, int]) -> float:
    la, lb = luminance(a), luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def readable_on(bg: str, light: str = "#FFFFFF", dark: str = "#111111") -> str:
    """在给定背景上返回对比度更高的前景色。"""
    bg_rgb = parse(bg, "#FFFFFF") or (255, 255, 255)
    return light if contrast(bg_rgb, parse(light, "#FFFFFF") or (255, 255, 255)) >= contrast(
        bg_rgb, parse(dark, "#111111") or (17, 17, 17)) else dark


def mix(a: str, b: str, t: float) -> str:
    ca, cb = parse(a), parse(b)
    if ca is None or cb is None:
        raise ColorError("mix 不支持 none")
    t = max(0.0, min(1.0, t))
    return "#{:02X}{:02X}{:02X}".format(*(round(x + (y - x) * t) for x, y in zip(ca, cb)))


def lighten(color: str, amount: float = 0.15) -> str:
    return mix(color, "#FFFFFF", amount)


def darken(color: str, amount: float = 0.15) -> str:
    return mix(color, "#000000", amount)


def tint(color: str, amount: float = 0.9) -> str:
    """向背景色靠拢，用于浅色卡片。"""
    return mix(color, "#FFFFFF", amount)


def with_alpha(color: str) -> tuple[str, float]:
    """'#RRGGBBAA' -> ('#RRGGBB', alpha)。"""
    v = color.strip().lstrip("#")
    if len(v) == 8:
        return "#" + v[:6], int(v[6:], 16) / 255.0
    return color, 1.0
