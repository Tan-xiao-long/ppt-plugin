"""单位与几何。

PPT 内部长度单位是「磅」(pt)：1 英寸 = 72 pt，1 cm = 28.35 pt。
对外统一用英寸写布局，脚本里可读性最好。
"""
from __future__ import annotations

import re

PT_PER_INCH = 72.0
PT_PER_CM = 72.0 / 2.54

_NUM = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*([a-z%]*)\s*$", re.I)


def to_pt(value: float | int | str, unit: str = "pt") -> float:
    """支持 24 / '24' / '24pt' / '1.5in' / '3cm' / '0.5' (默认单位由 unit 指定)。"""
    if isinstance(value, (int, float)):
        return float(value) * (PT_PER_INCH if unit == "in" else PT_PER_CM if unit == "cm" else 1.0)
    m = _NUM.match(str(value))
    if not m:
        raise ValueError(f"无法解析长度: {value!r}")
    num, suffix = float(m.group(1)), (m.group(2) or unit).lower()
    if suffix in ("in", "inch", '"'):
        return num * PT_PER_INCH
    if suffix in ("cm",):
        return num * PT_PER_CM
    if suffix in ("mm",):
        return num * PT_PER_CM / 10.0
    return num  # pt / px 都当磅处理


def inches_to_pt(value: float) -> float:
    return value * PT_PER_INCH


def rect(x: float, y: float, w: float, h: float) -> tuple[float, float, float, float]:
    return float(x), float(y), float(w), float(h)


def contains(box: tuple[float, float, float, float], x: float, y: float) -> bool:
    bx, by, bw, bh = box
    return bx <= x <= bx + bw and by <= y <= by + bh


def overlap_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    dx = min(ax + aw, bx + bw) - max(ax, bx)
    dy = min(ay + ah, by + bh) - max(ay, by)
    return max(0.0, dx) * max(0.0, dy)
