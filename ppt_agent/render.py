"""把幻灯片渲染成图片，并做「版面体检」。

两件事：
1. 导出 PNG —— 回传给多模态模型做视觉校准，也给侧边栏做缩略图。
2. 版面体检 —— 越界、文字溢出、重叠、字号过小、对比度不足。
   纯文本模型看不到图，但能读懂这份结构化报告，比盲目重排更可靠。
"""
from __future__ import annotations

import math
import os
import tempfile
from typing import Any

from PIL import Image, ImageDraw

from . import colors

RENDER_DIR = os.path.join(tempfile.gettempdir(), "ppt_agent_render")
os.makedirs(RENDER_DIR, exist_ok=True)

# 中英混排的平均字宽系数（相对字号）
_ASCII_W = 0.52
_CJK_W = 1.0


def _text_width_pt(text: str, size: float) -> float:
    width = 0.0
    for ch in text:
        width += size * (_CJK_W if ord(ch) > 0x2E7F else _ASCII_W)
    return width


def export_slide(slide: Any, path: str, width: int = 1600) -> str:
    """导出单页为 PNG，返回路径。"""
    os.makedirs(os.path.dirname(path) or RENDER_DIR, exist_ok=True)
    height = int(round(width * 9 / 16))
    slide.Export(path, "PNG", width, height)
    return path


def slide_png_path(presentation_key: str, index: int) -> str:
    safe = "".join(c if c.isalnum() or c in "-_" else "_" for c in presentation_key)[:40]
    return os.path.join(RENDER_DIR, f"{safe}-{index}.png")


def contact_sheet(paths: list[str], out_path: str, cols: int = 3, thumb_w: int = 520) -> str:
    """把多页缩略图拼成一张总览图。"""
    if not paths:
        raise ValueError("没有可拼的页面")
    thumb_h = int(thumb_w * 9 / 16)
    gap, pad, label_h = 16, 24, 26
    rows = math.ceil(len(paths) / cols)
    W = pad * 2 + cols * thumb_w + (cols - 1) * gap
    H = pad * 2 + rows * (thumb_h + label_h) + (rows - 1) * gap
    sheet = Image.new("RGB", (W, H), "#1A1A1A")
    draw = ImageDraw.Draw(sheet)
    for i, p in enumerate(paths):
        r, c = divmod(i, cols)
        x = pad + c * (thumb_w + gap)
        y = pad + r * (thumb_h + label_h + gap)
        try:
            img = Image.open(p).convert("RGB").resize((thumb_w, thumb_h), Image.LANCZOS)
            sheet.paste(img, (x, y))
        except Exception:  # noqa: BLE001 - 单页导出失败不该中断整张图
            draw.rectangle([x, y, x + thumb_w, y + thumb_h], fill="#333333")
        draw.text((x + 4, y + thumb_h + 6), f"P{i + 1}", fill="#CCCCCC")
    sheet.save(out_path, "PNG")
    return out_path


# ---------- 版面体检 ----------

def _shape_fill_rgb(shape: Any) -> tuple[int, int, int] | None:
    try:
        if shape.Fill.Visible == 0:
            return None
        if shape.Fill.Type == 1:  # msoFillSolid
            return colors.parse(colors.from_bgr(shape.Fill.ForeColor.RGB))
    except Exception:  # noqa: BLE001
        return None
    return None


def lint_slide(slide: Any, slide_width: float, slide_height: float) -> dict[str, Any]:
    """返回结构化版面问题报告（全部为普通 Python 数据）。"""
    issues: list[dict[str, Any]] = []
    boxes: list[tuple[int, str, tuple[float, float, float, float], bool]] = []
    text_chars = 0

    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes(i)
        try:
            left, top = float(sh.Left), float(sh.Top)
            width, height = float(sh.Width), float(sh.Height)
        except Exception:  # noqa: BLE001 - 占位符未定位时会抛错
            continue
        box = (left, top, width, height)
        has_text = False
        try:
            has_text = bool(sh.HasTextFrame) and bool(sh.TextFrame.HasText)
        except Exception:  # noqa: BLE001
            has_text = False
        boxes.append((int(sh.Id), str(sh.Name), box, has_text))
        if not has_text:
            continue

        tr = sh.TextFrame.TextRange
        text = str(tr.Text or "")
        text_chars += len(text.strip())
        size = float(tr.Font.Size or 18)
        if size < 9:
            issues.append({"kind": "tiny_text", "severity": "warn", "shape_id": int(sh.Id),
                           "message": f"字号 {size}pt 过小，投影上会看不清"})

        # 文字溢出估算
        try:
            tf2 = sh.TextFrame2
            usable = width - float(tf2.MarginLeft) - float(tf2.MarginRight)
            usable = max(usable, 1.0)
            usable_h = height - float(tf2.MarginTop) - float(tf2.MarginBottom)
        except Exception:  # noqa: BLE001
            usable, usable_h = max(width - 14.4, 1.0), max(height - 7.2, 1.0)

        lines = 0
        for para in text.split("\n"):
            lines += max(1, math.ceil(_text_width_pt(para, size) / usable))
        needed_h = lines * size * 1.32
        if needed_h > usable_h * 1.06 and len(text.strip()) > 0:
            issues.append({
                "kind": "text_overflow", "severity": "error", "shape_id": int(sh.Id),
                "message": (f"文字可能溢出：约 {lines} 行、需要 {needed_h:.0f}pt 高，"
                            f"形状只有 {usable_h:.0f}pt"),
                "suggestion": "缩小字号 / 加大文本框 / 精简文案",
            })

        # 对比度
        bg = _shape_fill_rgb(sh)
        if bg:
            fg = colors.parse(colors.from_bgr(tr.Font.Color.RGB))
            if fg and colors.contrast(fg, bg) < 3.0:
                issues.append({"kind": "low_contrast", "severity": "warn", "shape_id": int(sh.Id),
                               "message": f"文字与底色对比度仅 {colors.contrast(fg, bg):.1f}:1"})

        # 越界
        if left < -2 or top < -2 or left + width > slide_width + 2 or top + height > slide_height + 2:
            issues.append({"kind": "out_of_bounds", "severity": "error", "shape_id": int(sh.Id),
                           "message": "形状超出画布边缘"})

    # 文字块重叠
    text_boxes = [b for b in boxes if b[3]]
    for i in range(len(text_boxes)):
        for j in range(i + 1, len(text_boxes)):
            id_a, name_a, box_a, _ = text_boxes[i]
            id_b, name_b, box_b, _ = text_boxes[j]
            ax, ay, aw, ah = box_a
            bx, by, bw, bh = box_b
            dx = min(ax + aw, bx + bw) - max(ax, bx)
            dy = min(ay + ah, by + bh) - max(ay, by)
            if dx <= 0 or dy <= 0:
                continue
            inter = dx * dy
            smaller = max(1.0, min(aw * ah, bw * bh))
            if inter / smaller > 0.18:
                issues.append({
                    "kind": "text_overlap", "severity": "warn",
                    "shape_id": id_a, "other_shape_id": id_b,
                    "message": f"文字块 {name_a} 与 {name_b} 重叠 {inter / smaller:.0%}",
                })

    if text_chars == 0:
        issues.append({"kind": "empty_slide", "severity": "warn", "message": "这一页没有任何文字"})

    return {
        "slide_index": int(slide.SlideIndex),
        "shape_count": len(boxes),
        "text_chars": text_chars,
        "issue_count": len(issues),
        "has_error": any(i["severity"] == "error" for i in issues),
        "issues": issues,
        "canvas": {"width_pt": round(slide_width, 1), "height_pt": round(slide_height, 1)},
    }


def lint_presentation(presentation: Any) -> dict[str, Any]:
    w = float(presentation.PageSetup.SlideWidth)
    h = float(presentation.PageSetup.SlideHeight)
    reports = [lint_slide(presentation.Slides(i), w, h) for i in range(1, presentation.Slides.Count + 1)]
    return {
        "slide_count": len(reports),
        "error_count": sum(1 for r in reports if r["has_error"]),
        "reports": reports,
    }
