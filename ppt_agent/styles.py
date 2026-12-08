"""模板风格包 + 按版式直接绘制。

设计要点：不让模型猜坐标。模型只输出「版式 + 内容 + 风格 id」，
几何由这里的版式函数算好，结果稳定、可复现、看起来像人排的。
"""
from __future__ import annotations

from typing import Any

from . import colors
from .units import PT_PER_INCH

# ----------------------------- 风格包 -----------------------------
STYLES: dict[str, dict[str, Any]] = {
    "midnight-executive": {
        "name": "午夜商务",
        "description": "深蓝底 + 金色强调，适合融资路演、年度汇报",
        "colors": {
            "bg": "#0B1220", "surface": "#151E32", "primary": "#4C8DFF",
            "accent": "#F2C14E", "text": "#EAF0FA", "muted": "#93A1B8", "line": "#26334D",
        },
        "fonts": {"title": "Microsoft YaHei", "body": "Microsoft YaHei",
                  "latin_title": "Segoe UI Semibold", "latin_body": "Segoe UI"},
        "type": {"cover": 48, "h1": 30, "h2": 19, "body": 14, "small": 11, "kpi": 40},
        "radius": 0.08,
    },
    "swiss-paper": {
        "name": "瑞士纸感",
        "description": "白底黑字 + 一抹正红，极简、留白多、信息密度低",
        "colors": {
            "bg": "#FBFBF9", "surface": "#F1F1EE", "primary": "#111111",
            "accent": "#D8261C", "text": "#111111", "muted": "#6B6B66", "line": "#D8D8D2",
        },
        "fonts": {"title": "Microsoft YaHei", "body": "Microsoft YaHei",
                  "latin_title": "Arial", "latin_body": "Arial"},
        "type": {"cover": 46, "h1": 28, "h2": 18, "body": 13, "small": 10, "kpi": 38},
        "radius": 0.0,
    },
    "apple-keynote": {
        "name": "发布会黑",
        "description": "纯黑 + 大字 + 渐变点缀，模仿 Apple Keynote 的信息节奏",
        "colors": {
            "bg": "#050506", "surface": "#131316", "primary": "#F5F5F7",
            "accent": "#2997FF", "text": "#F5F5F7", "muted": "#8E8E93", "line": "#2A2A2E",
        },
        "fonts": {"title": "Microsoft YaHei", "body": "Microsoft YaHei",
                  "latin_title": "Segoe UI", "latin_body": "Segoe UI"},
        "type": {"cover": 56, "h1": 34, "h2": 20, "body": 15, "small": 11, "kpi": 44},
        "radius": 0.16,
    },
    "consulting-navy": {
        "name": "咨询藏蓝",
        "description": "白底 + 藏蓝标题条 + 数据卡，麦肯锡式汇报骨架",
        "colors": {
            "bg": "#FFFFFF", "surface": "#F4F6FA", "primary": "#12305C",
            "accent": "#C9A227", "text": "#1B2430", "muted": "#6F7B8C", "line": "#DDE3EC",
        },
        "fonts": {"title": "Microsoft YaHei", "body": "Microsoft YaHei",
                  "latin_title": "Arial", "latin_body": "Arial"},
        "type": {"cover": 44, "h1": 27, "h2": 18, "body": 13, "small": 10, "kpi": 36},
        "radius": 0.04,
    },
    "warm-editorial": {
        "name": "暖调杂志",
        "description": "米色纸感 + 衬线标题 + 赤陶色强调，适合品牌与内容分享",
        "colors": {
            "bg": "#F7F2E9", "surface": "#EFE6D8", "primary": "#2F2A24",
            "accent": "#B4552D", "text": "#2F2A24", "muted": "#7A6E5F", "line": "#DCCFBB",
        },
        "fonts": {"title": "SimSun", "body": "Microsoft YaHei",
                  "latin_title": "Georgia", "latin_body": "Segoe UI"},
        "type": {"cover": 50, "h1": 30, "h2": 19, "body": 14, "small": 10, "kpi": 40},
        "radius": 0.02,
    },
    "tech-grid": {
        "name": "科技青",
        "description": "深石墨 + 青绿高亮，适合技术方案与产品架构图",
        "colors": {
            "bg": "#0A1414", "surface": "#122020", "primary": "#25D0B0",
            "accent": "#FFB020", "text": "#E6F5F2", "muted": "#7FA39C", "line": "#1E3532",
        },
        "fonts": {"title": "Microsoft YaHei", "body": "Microsoft YaHei",
                  "latin_title": "Consolas", "latin_body": "Microsoft YaHei"},
        "type": {"cover": 46, "h1": 28, "h2": 18, "body": 13, "small": 10, "kpi": 38},
        "radius": 0.06,
    },
}

LAYOUTS = ["cover", "section", "agenda", "bullets", "cards", "kpi", "two_col",
           "image_text", "quote", "timeline", "table", "chart", "process", "formula", "closing"]


class Canvas:
    """把英寸坐标 + 风格色板包成好用的绘图 API。"""

    def __init__(self, slide: Any, style: dict[str, Any], width_pt: float, height_pt: float):
        self.slide = slide
        self.style = style
        self.W = width_pt
        self.H = height_pt
        self.WI = width_pt / PT_PER_INCH
        self.HI = height_pt / PT_PER_INCH
        self.margin = 0.85 if self.WI > 10 else 0.6
        self.c = style["colors"]
        self.f = style["fonts"]
        self.t = style["type"]

    # ---- 颜色/字体小工具 ----
    def col(self, key: str) -> str:
        return self.c[key]

    def _font(self, tr: Any, size: float, color: str, bold: bool = False,
              latin: str | None = None, italic: bool = False, cjk: str | None = None) -> None:
        tr.Font.Size = float(size)
        tr.Font.Bold = -1 if bold else 0
        tr.Font.Italic = -1 if italic else 0
        tr.Font.NameFarEast = cjk or self.f["body"]
        tr.Font.NameAscii = latin or self.f["latin_body"]
        tr.Font.Name = latin or self.f["latin_body"]
        tr.Font.Color.RGB = colors.bgr(color)

    def text(self, text: str, x: float, y: float, w: float, h: float, size: float,
             color: str | None = None, bold: bool = False, align: str = "left",
             anchor: str = "top", spacing: float = 1.18, latin: str | None = None,
             italic: bool = False, margins: float = 0.0, cjk: str | None = None) -> Any:
        """在英寸坐标处放一段文字。"""
        shape = self.slide.Shapes.AddTextbox(1, x * PT_PER_INCH, y * PT_PER_INCH,
                                             w * PT_PER_INCH, h * PT_PER_INCH)
        # 必须最先关掉自动调整：先设 WordWrap/边距会触发 PowerPoint 把高度压成一行
        try:
            shape.TextFrame2.AutoSize = 0
        except Exception:  # noqa: BLE001
            pass
        tf = shape.TextFrame
        tf.WordWrap = -1
        tf.MarginLeft = tf.MarginRight = margins * PT_PER_INCH
        tf.MarginTop = tf.MarginBottom = 0
        tf.VerticalAnchor = {"top": 1, "middle": 3, "bottom": 4}[anchor]
        tr = tf.TextRange
        tr.Text = text
        self._font(tr, size, color or self.c["text"], bold, latin, italic, cjk)
        tr.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[align]
        tr.ParagraphFormat.LineRuleWithin = -1
        tr.ParagraphFormat.SpaceWithin = spacing
        shape.Line.Visible = 0
        return shape

    def rect(self, x: float, y: float, w: float, h: float, fill: str | None,
             line: str | None = None, line_w: float = 1.0, radius: float = 0.0,
             transparency: float = 0.0) -> Any:
        kind = 5 if radius > 0 else 1  # msoShapeRoundedRectangle / Rectangle
        shape = self.slide.Shapes.AddShape(kind, x * PT_PER_INCH, y * PT_PER_INCH,
                                           w * PT_PER_INCH, h * PT_PER_INCH)
        if radius > 0:
            try:
                shape.Adjustments[1] = min(0.5, radius / max(min(w, h), 0.01))
            except Exception:  # noqa: BLE001 - 部分形状没有调整柄
                pass
        if fill:
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = colors.bgr(fill)
            shape.Fill.Transparency = transparency
        else:
            shape.Fill.Visible = 0
        if line:
            shape.Line.Visible = -1
            shape.Line.ForeColor.RGB = colors.bgr(line)
            shape.Line.Weight = line_w
        else:
            shape.Line.Visible = 0
        try:
            if shape.HasTextFrame:
                shape.TextFrame.TextRange.Text = ""
        except Exception:  # noqa: BLE001
            pass
        return shape

    def line(self, x1: float, y1: float, x2: float, y2: float, color: str,
             width: float = 1.0, dash: int = 1, transparency: float = 0.0) -> Any:
        shape = self.slide.Shapes.AddLine(x1 * PT_PER_INCH, y1 * PT_PER_INCH,
                                          x2 * PT_PER_INCH, y2 * PT_PER_INCH)
        shape.Line.ForeColor.RGB = colors.bgr(color)
        shape.Line.Weight = width
        shape.Line.DashStyle = dash
        shape.Line.Transparency = transparency
        return shape

    def picture(self, path: str, x: float, y: float, w: float, h: float) -> Any:
        return self.slide.Shapes.AddPicture(path, 0, -1, x * PT_PER_INCH, y * PT_PER_INCH,
                                            w * PT_PER_INCH, h * PT_PER_INCH)

    def page_footer(self, index: int | None, total: int | None, label: str = "") -> None:
        if index is None:
            return
        y = self.HI - 0.52
        if label:
            self.text(label, self.margin, y, self.WI - 2 * self.margin - 1.0, 0.3,
                      self.t["small"], self.c["muted"])
        self.text(f"{index:02d}", self.WI - self.margin - 0.9, y, 0.9, 0.3,
                  self.t["small"], self.c["muted"], align="right")


# ----------------------------- 版式 -----------------------------

def _accent_rule(c: Canvas, x: float, y: float, w: float = 0.9, thick: float = 0.045) -> None:
    c.rect(x, y, w, thick, c.c["accent"])


def _title_block(c: Canvas, title: str, kicker: str | None = None) -> float:
    y = c.margin * 0.85
    if kicker:
        c.text(kicker.upper(), c.margin, y, c.WI - 2 * c.margin, 0.3,
               c.t["small"], c.c["accent"], bold=True)
        y += 0.34
    c.text(title, c.margin, y, c.WI - 2 * c.margin, 0.9, c.t["h1"], c.c["text"], bold=True,
           latin=c.f["latin_title"], spacing=1.06)
    _accent_rule(c, c.margin, y + 0.98, 0.62, 0.04)
    return y + 1.28


def layout_cover(c: Canvas, d: dict[str, Any]) -> None:
    # 右侧装饰：两层半透明圆
    r = 3.1
    c.rect(c.WI - r - 0.55, c.HI - r - 0.35, r, r, c.c["primary"], radius=r / 2, transparency=0.86)
    c.rect(c.WI - r - 1.55, 0.35 - 0.0, r * 0.62, r * 0.62, c.c["accent"], radius=r, transparency=0.72)

    kicker = d.get("kicker") or ""
    if kicker:
        c.text(kicker.upper(), c.margin, 1.42, 8.4, 0.34, c.t["small"] + 1, c.c["accent"], bold=True)
    c.text(d.get("title", "标题"), c.margin, 1.86, 8.6, 1.9, c.t["cover"], c.c["text"], bold=True,
           latin=c.f["latin_title"], spacing=1.02)
    _accent_rule(c, c.margin, 3.92, 0.95, 0.055)
    if d.get("subtitle"):
        c.text(d["subtitle"], c.margin, 4.22, 7.9, 1.0, c.t["body"] + 2, c.c["muted"], spacing=1.35)
    if d.get("footnote"):
        c.text(d["footnote"], c.margin, c.HI - 0.95, 9.0, 0.4, c.t["small"], c.c["muted"])
    return None


def layout_section(c: Canvas, d: dict[str, Any]) -> None:
    c.slide.Background.Fill.Solid()
    c.slide.Background.Fill.ForeColor.RGB = colors.bgr(c.c["surface"])
    num = str(d.get("number", ""))
    if num:
        c.text(num, c.margin - 0.06, 1.05, 4.0, 2.0, 110, colors.lighten(c.c["surface"], 0.10),
               bold=True, latin=c.f["latin_title"])
    c.text(d.get("title", ""), c.margin, 3.05, c.WI - 2 * c.margin, 1.2, 40, c.c["text"], bold=True,
           latin=c.f["latin_title"])
    _accent_rule(c, c.margin, 4.22, 1.1, 0.05)
    if d.get("subtitle"):
        c.text(d["subtitle"], c.margin, 4.52, 8.6, 0.9, c.t["body"] + 2, c.c["muted"])


def layout_agenda(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", "目录"), d.get("kicker"))
    items = d.get("items") or []
    row_h = min(0.92, (c.HI - y0 - c.margin) / max(len(items), 1))
    for i, item in enumerate(items):
        y = y0 + i * row_h
        c.text(f"{i + 1:02d}", c.margin, y, 0.7, row_h * 0.8, c.t["h2"], c.c["accent"], bold=True,
               latin=c.f["latin_title"], anchor="middle")
        c.text(str(item), c.margin + 0.78, y, c.WI - 2 * c.margin - 0.9, row_h * 0.8,
               c.t["body"] + 3, c.c["text"], anchor="middle")
        c.line(c.margin, y + row_h * 0.86, c.WI - c.margin, y + row_h * 0.86, c.c["line"], 0.75)


def _bullet_list(c: Canvas, items: list[Any], x: float, y: float, w: float, h: float,
                 size: float, color: str, bullet_color: str, spacing: float = 1.5) -> None:
    if not items:
        return
    shape = c.slide.Shapes.AddTextbox(1, x * PT_PER_INCH, y * PT_PER_INCH, w * PT_PER_INCH, h * PT_PER_INCH)
    try:
        shape.TextFrame2.AutoSize = 0
    except Exception:  # noqa: BLE001
        pass
    tf = shape.TextFrame
    tf.WordWrap = -1
    tf.MarginLeft = tf.MarginRight = 0
    tf.MarginTop = tf.MarginBottom = 0
    lines: list[str] = []
    for it in items:
        if isinstance(it, dict):
            lines.append(str(it.get("text", "")))
            if it.get("detail"):
                lines.append("    " + str(it["detail"]))
        else:
            lines.append(str(it))
    tr = tf.TextRange
    tr.Text = "\r".join(lines)
    c._font(tr, size, color)
    for i in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.LineRuleWithin = -1
        p.ParagraphFormat.SpaceWithin = spacing if i % 2 == 1 else 1.2
        p.ParagraphFormat.SpaceAfter = 6
        txt = str(p.Text)
        is_detail = txt.startswith("    ")
        p.ParagraphFormat.Bullet.Visible = 0 if is_detail else -1
        if not is_detail:
            p.ParagraphFormat.Bullet.Character = 8226
            p.ParagraphFormat.Bullet.RelativeSize = 0.85
            p.ParagraphFormat.Bullet.Font.Color.RGB = colors.bgr(bullet_color)
        else:
            pass
    shape.Line.Visible = 0


def layout_bullets(c: Canvas, d: dict[str, Any]) -> None:
    y = _title_block(c, d.get("title", ""), d.get("kicker"))
    _bullet_list(c, d.get("bullets") or [], c.margin, y + 0.12,
                 c.WI - 2 * c.margin, c.HI - y - c.margin - 0.2,
                 c.t["body"] + 3, c.c["text"], c.c["accent"])


def layout_cards(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    items = d.get("items") or []
    n = max(len(items), 1)
    cols = 2 if n <= 4 else 3
    rows = (n + cols - 1) // cols
    gap = 0.32
    cw = (c.WI - 2 * c.margin - gap * (cols - 1)) / cols
    ch = (c.HI - y0 - c.margin - gap * (rows - 1)) / rows
    for i, item in enumerate(items):
        r, col = divmod(i, cols)
        x = c.margin + col * (cw + gap)
        y = y0 + r * (ch + gap)
        c.rect(x, y, cw, ch, c.c["surface"], line=c.c["line"], line_w=1.0, radius=c.style["radius"])
        c.rect(x, y, 0.055, ch, c.c["accent"], radius=0)
        c.text(str(item.get("title", "")), x + 0.34, y + 0.3, cw - 0.6, 0.6,
               c.t["h2"], c.c["text"], bold=True)
        if item.get("text"):
            c.text(str(item["text"]), x + 0.34, y + 0.92, cw - 0.6, ch - 1.1,
                   c.t["body"] - 1, c.c["muted"], spacing=1.42)


def layout_kpi(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    items = d.get("items") or []
    n = max(len(items), 1)
    gap = 0.3
    cw = (c.WI - 2 * c.margin - gap * (n - 1)) / n
    ch = min(3.0, c.HI - y0 - c.margin - 0.6)
    for i, item in enumerate(items):
        x = c.margin + i * (cw + gap)
        y = y0 + 0.2
        c.rect(x, y, cw, ch, c.c["surface"], line=c.c["line"], line_w=1.0, radius=c.style["radius"])
        c.text(str(item.get("value", "")), x + 0.32, y + 0.42, cw - 0.55, 1.15,
               c.t["kpi"], c.c["accent"], bold=True, latin=c.f["latin_title"], spacing=1.0)
        c.text(str(item.get("label", "")), x + 0.32, y + 1.62, cw - 0.55, 0.7,
               c.t["body"], c.c["text"], spacing=1.3)
        if item.get("note"):
            c.text(str(item["note"]), x + 0.32, y + ch - 0.62, cw - 0.55, 0.5,
                   c.t["small"], c.c["muted"])


def layout_two_col(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    colw = (c.WI - 2 * c.margin - 0.8) / 2
    mid = c.margin + colw + 0.4
    c.line(mid, y0 + 0.1, mid, c.HI - c.margin - 0.2, c.c["line"], 0.75)
    for side, x in (("left", c.margin), ("right", mid + 0.4)):
        block = d.get(side) or {}
        yy = y0 + 0.1
        if block.get("heading"):
            c.text(str(block["heading"]), x, yy, colw, 0.5, c.t["h2"], c.c["accent"], bold=True)
            yy += 0.62
        _bullet_list(c, block.get("bullets") or [], x, yy, colw,
                     c.HI - yy - c.margin - 0.2, c.t["body"] + 1, c.c["text"], c.c["accent"], 1.45)


def layout_image_text(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    side = d.get("side", "right")
    iw = 5.5
    ih = min(c.HI - y0 - c.margin, iw * 9 / 16)
    ix = c.WI - c.margin - iw if side == "right" else c.margin
    tx = c.margin if side == "right" else c.margin + iw + 0.5
    tw = c.WI - 2 * c.margin - iw - 0.5
    if d.get("image"):
        try:
            c.picture(d["image"], ix, y0 + 0.12, iw, ih)
        except Exception:  # noqa: BLE001
            d = {**d, "image": None}
    if not d.get("image"):
        c.rect(ix, y0 + 0.12, iw, ih, c.c["surface"], line=c.c["line"], radius=c.style["radius"])
        c.text("[ 图片占位 ]", ix, y0 + 0.12 + ih / 2 - 0.2, iw, 0.4, c.t["body"],
               c.c["muted"], align="center")
    _bullet_list(c, d.get("bullets") or [], tx, y0 + 0.12, tw,
                 c.HI - y0 - c.margin - 0.2, c.t["body"] + 1, c.c["text"], c.c["accent"], 1.5)


def layout_quote(c: Canvas, d: dict[str, Any]) -> None:
    c.slide.Background.Fill.Solid()
    c.slide.Background.Fill.ForeColor.RGB = colors.bgr(c.c["surface"])
    c.text("“", c.margin, 0.35, 2.0, 2.0, 96, colors.lighten(c.c["surface"], 0.16),
           bold=True, latin="Georgia")
    c.text(d.get("quote", ""), c.margin + 0.3, 2.0, c.WI - 2 * c.margin - 0.6, 2.7,
           28, c.c["text"], spacing=1.32, latin=c.f["latin_title"])
    c.line(c.margin + 0.3, 5.05, c.margin + 1.15, 5.05, c.c["accent"], 2.0)
    if d.get("author"):
        c.text(d["author"], c.margin + 0.3, 5.22, 6.0, 0.4, c.t["body"] + 1, c.c["text"], bold=True)
    if d.get("role"):
        c.text(d["role"], c.margin + 0.3, 5.6, 6.0, 0.4, c.t["small"], c.c["muted"])


def layout_timeline(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    items = d.get("items") or []
    n = max(len(items), 1)
    axis_y = y0 + 1.55
    pad = 0.85
    left, right = c.margin + pad, c.WI - c.margin - pad
    span = right - left
    c.line(left, axis_y, right, axis_y, c.c["line"], 1.5)
    for i, item in enumerate(items):
        x = left + (i * span / max(n - 1, 1) if n > 1 else span / 2)
        c.rect(x - 0.075, axis_y - 0.075, 0.15, 0.15, c.c["accent"], radius=0.075)
        c.text(str(item.get("time", "")), x - 0.7, axis_y - 0.62, 1.4, 0.36,
               c.t["h2"] - 2, c.c["accent"], bold=True, align="center", latin=c.f["latin_title"])
        c.text(str(item.get("title", "")), x - pad, axis_y + 0.3, pad * 2, 0.5,
               c.t["body"] + 1, c.c["text"], bold=True, align="center")
        if item.get("text"):
            c.text(str(item["text"]), x - pad, axis_y + 0.82, pad * 2, 1.1,
                   c.t["small"], c.c["muted"], align="center", spacing=1.35)


def layout_table(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    headers = [str(h) for h in (d.get("headers") or [])]
    rows = d.get("rows") or []
    if not headers or not rows:
        c.text("缺少表格数据", c.margin, y0, 6, 0.5, c.t["body"], c.c["muted"])
        return
    nrows, ncols = len(rows) + 1, len(headers)
    w = c.WI - 2 * c.margin
    h = min(c.HI - y0 - c.margin, 0.52 * nrows + 0.2)
    shape = c.slide.Shapes.AddTable(nrows, ncols, c.margin * PT_PER_INCH, y0 * PT_PER_INCH,
                                    w * PT_PER_INCH, h * PT_PER_INCH)
    table = shape.Table
    for j, head in enumerate(headers):
        cell = table.Cell(1, j)
        cell.Shape.Fill.ForeColor.RGB = colors.bgr(c.c["primary"])
        tr = cell.Shape.TextFrame.TextRange
        tr.Text = head
        c._font(tr, c.t["body"], c.c["bg"] if c.c["primary"] != "#FFFFFF" else "#FFFFFF", bold=True)
        cell.Shape.TextFrame.MarginLeft = 10
    for i, row in enumerate(rows, start=2):
        for j in range(ncols):
            cell = table.Cell(i, j)
            cell.Shape.Fill.ForeColor.RGB = colors.bgr(c.c["surface"] if i % 2 == 0 else c.c["bg"])
            tr = cell.Shape.TextFrame.TextRange
            tr.Text = str(row[j]) if j < len(row) else ""
            c._font(tr, c.t["body"] - 1, c.c["text"])
            cell.Shape.TextFrame.MarginLeft = 10


def layout_chart(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    chart = d.get("chart") or {}
    cats = [str(x) for x in (chart.get("categories") or [])]
    series = chart.get("series") or []
    if not cats or not series:
        c.text("缺少图表数据", c.margin, y0, 6, 0.5, c.t["body"], c.c["muted"])
        return
    values = [float(v) for v in series[0].get("values", [])]
    vmax = max(values) if values and max(values) > 0 else 1.0
    plot_x, plot_w = c.margin + 0.35, c.WI - 2 * c.margin - 1.4
    base_y = c.HI - c.margin - 0.85
    top_y = y0 + 0.35
    plot_h = base_y - top_y
    c.line(c.margin, base_y, c.WI - c.margin - 0.45, base_y, c.c["line"], 1.0)
    for gy in range(1, 4):
        y = base_y - plot_h * gy / 4
        c.line(c.margin, y, c.WI - c.margin - 0.45, y, c.c["line"], 0.5, transparency=0.6)
        c.text(f"{vmax * gy / 4:,.0f}", c.WI - c.margin - 0.4, y - 0.13, 0.55, 0.26,
               c.t["small"] - 1, c.c["muted"], align="right")
    bw = plot_w / len(cats) * 0.56
    step = plot_w / len(cats)
    for i, (cat, val) in enumerate(zip(cats, values)):
        bh = max(0.02, plot_h * val / vmax)
        x = plot_x + i * step + (step - bw) / 2
        c.rect(x, base_y - bh, bw, bh, c.c["primary"], radius=c.style["radius"] * 0.4)
        c.text(f"{val:,.0f}", x - 0.2, base_y - bh - 0.34, bw + 0.4, 0.3,
               c.t["small"], c.c["text"], align="center")
        c.text(cat, x - 0.35, base_y + 0.12, bw + 0.7, 0.5, c.t["small"],
               c.c["muted"], align="center", spacing=1.1)
    if series[0].get("name"):
        c.text(str(series[0]["name"]), c.WI - c.margin - 2.4, top_y - 0.06, 2.4, 0.3,
               c.t["small"], c.c["muted"], align="right")


def layout_process(c: Canvas, d: dict[str, Any]) -> None:
    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    steps = d.get("steps") or []
    n = max(len(steps), 1)
    gap = 0.36
    cw = (c.WI - 2 * c.margin - gap * (n - 1)) / n
    for i, step in enumerate(steps):
        x = c.margin + i * (cw + gap)
        y = y0 + 0.25
        c.text(f"{i + 1}", x, y, 0.9, 0.9, 34, c.c["accent"], bold=True, latin=c.f["latin_title"])
        c.line(x, y + 0.98, x + cw - 0.2, y + 0.98, c.c["line"], 0.75)
        c.text(str(step.get("title", "")), x, y + 1.14, cw, 0.6, c.t["h2"], c.c["text"], bold=True)
        if step.get("text"):
            c.text(str(step["text"]), x, y + 1.78, cw - 0.1, 1.5, c.t["body"] - 1,
                   c.c["muted"], spacing=1.4)


def layout_closing(c: Canvas, d: dict[str, Any]) -> None:
    c.slide.Background.Fill.Solid()
    c.slide.Background.Fill.ForeColor.RGB = colors.bgr(c.c["primary"] if c.c["primary"] != "#F5F5F7" else "#111114")
    fg = colors.readable_on(c.c["primary"] if c.c["primary"] != "#F5F5F7" else "#111114")
    c.text(d.get("title", "谢谢"), c.margin, 2.5, c.WI - 2 * c.margin, 1.4, 46, fg, bold=True,
           latin=c.f["latin_title"])
    _accent_rule(c, c.margin, 4.0, 1.0, 0.05)
    if d.get("subtitle"):
        c.text(d["subtitle"], c.margin, 4.3, 8.5, 0.9, c.t["body"] + 2, fg, spacing=1.35)
    if d.get("contact"):
        c.text(d["contact"], c.margin, c.HI - 0.95, 9.0, 0.4, c.t["small"], fg)


def layout_formula(c: Canvas, d: dict[str, Any]) -> None:
    """公式页：标题 + 居中公式 + 说明。公式是富文本（真上下标），不是图片。"""
    from . import mathfmt

    y0 = _title_block(c, d.get("title", ""), d.get("kicker"))
    box = c.slide.Shapes.AddTextbox(1, c.margin * PT_PER_INCH, (y0 + 0.75) * PT_PER_INCH,
                                    (c.WI - 2 * c.margin) * PT_PER_INCH, 1.9 * PT_PER_INCH)
    try:
        box.TextFrame2.AutoSize = 0
    except Exception:  # noqa: BLE001
        pass
    box.TextFrame.WordWrap = -1
    box.TextFrame.VerticalAnchor = 3
    box.Line.Visible = 0
    mathfmt.apply_runs(box, mathfmt.latex_to_runs(d.get("latex", "")),
                       size=float(d.get("size", 36)),
                       color=d.get("color") or c.c["text"])
    box.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    if d.get("note"):
        c.text(str(d["note"]), c.margin, y0 + 3.0, c.WI - 2 * c.margin, 0.9,
               c.t["body"], c.c["muted"], align="center", spacing=1.4)


_LAYOUT_FN = {
    "cover": layout_cover, "section": layout_section, "agenda": layout_agenda,
    "bullets": layout_bullets, "cards": layout_cards, "kpi": layout_kpi,
    "two_col": layout_two_col, "image_text": layout_image_text, "quote": layout_quote,
    "timeline": layout_timeline, "table": layout_table, "chart": layout_chart,
    "process": layout_process, "formula": layout_formula, "closing": layout_closing,
}


def apply_background(c: Canvas) -> None:
    try:
        c.slide.FollowMasterBackground = 0
        c.slide.Background.Fill.Solid()
        c.slide.Background.Fill.ForeColor.RGB = colors.bgr(c.c["bg"])
    except Exception:  # noqa: BLE001
        pass


def draw_slide(ppt: Any, slide: Any, style_id: str, layout: str, data: dict[str, Any],
               width_pt: float, height_pt: float) -> dict[str, Any]:
    """把一页按风格 + 版式画出来。返回结构化结果。"""
    if style_id not in STYLES:
        raise ValueError(f"未知风格 {style_id!r}，可选：{', '.join(STYLES)}")
    if layout not in _LAYOUT_FN:
        raise ValueError(f"未知版式 {layout!r}，可选：{', '.join(LAYOUTS)}")
    style = STYLES[style_id]
    c = Canvas(slide, style, width_pt, height_pt)
    apply_background(c)
    _LAYOUT_FN[layout](c, data)
    if layout not in ("cover", "closing", "section") and data.get("footer_index") is not None:
        c.page_footer(int(data["footer_index"]), None, str(data.get("footer_label", "")))
    return {
        "style": style_id,
        "layout": layout,
        "shape_count": slide.Shapes.Count,
        "slide_index": int(slide.SlideIndex),
    }
