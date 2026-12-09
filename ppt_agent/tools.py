"""全量 PowerPoint 工具层。

每个工具 = JSON Schema（给模型看）+ handler（在 STA 线程里跑）。
handler 只返回普通 Python 数据，绝不把 COM 对象带出线程。
"""
from __future__ import annotations

import base64
import json
import os
import tempfile
import time
from typing import Any, Callable

from . import colors, render, styles
from .com import (
    ANIM_EFFECTS, ANIM_TRIGGERS, SHAPE_TYPES, TRANSITIONS, XL_CHART_TYPES, ComError,
)

TMP = os.path.join(tempfile.gettempdir(), "ppt_agent_files")
os.makedirs(TMP, exist_ok=True)


class ToolError(RuntimeError):
    pass


# ---------------------------------------------------------------- schema 助手
def p(name: str, type_: str, desc: str, required: bool = False,
      enum: list[str] | None = None, default: Any = None) -> dict[str, Any]:
    d: dict[str, Any] = {"type": type_, "description": desc}
    if enum:
        d["enum"] = enum
    if default is not None:
        d["default"] = default
    if required:
        d["x-required"] = True
    return {"name": name, **d}


TOOLS: dict[str, dict[str, Any]] = {}


def tool(name: str, desc: str, params: list[dict[str, Any]] | None = None):
    def deco(fn: Callable[..., Any]) -> Callable[..., Any]:
        props, required = {}, []
        for item in params or []:
            item = dict(item)
            key = item.pop("name")
            if item.pop("x-required", False):
                required.append(key)
            props[key] = item
        TOOLS[name] = {
            "name": name,
            "description": desc,
            "parameters": {"type": "object", "properties": props, "required": required,
                           "additionalProperties": False},
            "handler": fn,
        }
        return fn
    return deco


def openai_tools() -> list[dict[str, Any]]:
    return [{"type": "function", "function": {k: v for k, v in t.items() if k != "handler"}}
            for t in TOOLS.values()]


# ---------------------------------------------------------------- 内部助手
class Ctx:
    def __init__(self, ppt: Any) -> None:
        self.ppt = ppt

    def caps(self) -> Any:
        from .caps import caps_for
        return caps_for(self.ppt)

    def require(self, feature: str, hint: str = "") -> None:
        c = self.caps()
        if not c.supports(feature):
            info = c.get()
            raise ToolError(
                f"当前 PowerPoint {info['edition']}（{info['version']}）不支持该功能"
                f"（需要 {feature}）。{hint}".strip())

    def pres(self) -> Any:
        return self.ppt.presentation()

    def slide(self, index: int | None) -> Any:
        pres = self.pres()
        if index is None:
            try:
                return self.ppt.app.ActiveWindow.View.Slide
            except Exception:  # noqa: BLE001
                return pres.Slides(pres.Slides.Count)
        return self.ppt.find_slide(pres, int(index))

    def shape(self, slide: Any, ref: Any) -> Any:
        return self.ppt.find_shape(slide, ref)

    def size(self) -> tuple[float, float]:
        ps = self.pres().PageSetup
        return float(ps.SlideWidth), float(ps.SlideHeight)


def _safe(fn: Callable[[], Any], default: Any = None) -> Any:
    try:
        return fn()
    except Exception:  # noqa: BLE001 - 读取展示字段时容忍个别属性缺失
        return default


def _in(v: float) -> float:
    return round(float(v) / 72.0, 3)


def _pt(v: float) -> float:
    return round(float(v), 1)


def _text_of(shape: Any, limit: int = 400) -> str:
    try:
        if not shape.HasTextFrame or not shape.TextFrame.HasText:
            return ""
        t = str(shape.TextFrame.TextRange.Text).replace("\r", "\n").strip()
        return t[:limit]
    except Exception:  # noqa: BLE001
        return ""


def _shape_info(shape: Any, with_text: bool = True) -> dict[str, Any]:
    info: dict[str, Any] = {
        "id": int(shape.Id),
        "name": str(shape.Name),
        "type": int(_safe(lambda: shape.Type, 0)),
        "left_in": _in(shape.Left), "top_in": _in(shape.Top),
        "width_in": _in(shape.Width), "height_in": _in(shape.Height),
        "rotation": round(float(_safe(lambda: shape.Rotation, 0.0)), 1),
    }
    fill = _safe(lambda: colors.from_bgr(shape.Fill.ForeColor.RGB) if shape.Fill.Visible else None)
    if fill:
        info["fill"] = fill
    line_c = _safe(lambda: colors.from_bgr(shape.Line.ForeColor.RGB) if shape.Line.Visible else None)
    if line_c:
        info["line_color"] = line_c
        info["line_width"] = round(float(_safe(lambda: shape.Line.Weight, 0.0)), 2)
    if with_text:
        txt = _text_of(shape)
        if txt:
            tr = shape.TextFrame.TextRange
            info["text"] = txt
            info["font"] = {
                "size": round(float(_safe(lambda: tr.Font.Size, 0) or 0), 1),
                "name": _safe(lambda: str(tr.Font.NameFarEast), ""),
                "latin": _safe(lambda: str(tr.Font.NameAscii), ""),
                "bold": bool(_safe(lambda: tr.Font.Bold == -1, False)),
                "color": _safe(lambda: colors.from_bgr(tr.Font.Color.RGB), "#000000"),
                "align": int(_safe(lambda: tr.ParagraphFormat.Alignment, 1)),
            }
    return info


def _set_font(tr: Any, *, name: str | None = None, latin: str | None = None, size: float | None = None,
              bold: bool | None = None, italic: bool | None = None, underline: bool | None = None,
              color: str | None = None, spacing: float | None = None) -> None:
    font = tr.Font
    if name:
        font.NameFarEast = name
    if latin:
        font.NameAscii = latin
        font.Name = latin
    if size is not None:
        font.Size = float(size)
    if bold is not None:
        font.Bold = -1 if bold else 0
    if italic is not None:
        font.Italic = -1 if italic else 0
    if underline is not None:
        font.Underline = -1 if underline else 0
    if color:
        font.Color.RGB = colors.bgr(color)
    if spacing is not None:
        # 老 Font 接口没有 Spacing；调用方需改用 TextFrame2（见 t_set_font）
        pass


def _apply_fill(shape: Any, spec: dict[str, Any] | None) -> None:
    if not spec:
        return
    kind = spec.get("type", "solid")
    fill = shape.Fill
    if kind == "none":
        fill.Visible = 0
        return
    fill.Visible = -1
    if kind == "solid":
        fill.Solid()
        fill.ForeColor.RGB = colors.bgr(spec.get("color", "#FFFFFF"))
        fill.Transparency = float(spec.get("transparency", 0.0))
    elif kind == "gradient":
        stops = spec.get("colors") or ["#FFFFFF", "#000000"]
        fill.TwoColorGradient(1, 1)  # msoGradientHorizontal, variant1
        fill.ForeColor.RGB = colors.bgr(stops[0])
        fill.BackColor.RGB = colors.bgr(stops[1])
        angle = spec.get("angle")
        if angle is not None:
            try:
                fill.GradientAngle = float(angle)
            except Exception:  # noqa: BLE001
                pass
        fill.Transparency = float(spec.get("transparency", 0.0))
    elif kind == "picture":
        path = _materialize(spec.get("path") or spec.get("base64"), spec.get("filename", "fill.png"))
        fill.UserPicture(path)
    elif kind == "pattern":
        fill.Patterned()
        fill.Pattern = int(spec.get("pattern", 1))


def _apply_line(shape: Any, spec: dict[str, Any] | None) -> None:
    if not spec:
        return
    line = shape.Line
    if spec.get("visible") is False or spec.get("type") == "none":
        line.Visible = 0
        return
    line.Visible = -1
    if spec.get("color"):
        line.ForeColor.RGB = colors.bgr(spec["color"])
    if spec.get("width") is not None:
        line.Weight = float(spec["width"])
    if spec.get("dash"):
        line.DashStyle = {"solid": 1, "square_dot": 2, "round_dot": 3, "dash": 4,
                          "dash_dot": 5, "dash_dot_dot": 6, "long_dash": 7,
                          "long_dash_dot": 8}.get(str(spec["dash"]), 1)
    if spec.get("transparency") is not None:
        line.Transparency = float(spec["transparency"])
    for key, attr in (("begin_arrow", "BeginArrowheadStyle"), ("end_arrow", "EndArrowheadStyle")):
        if spec.get(key):
            setattr(line, attr, {"none": 1, "triangle": 2, "open": 3, "stealth": 4,
                                 "diamond": 5, "oval": 6}.get(str(spec[key]), 1))


def _materialize(path_or_b64: str | None, filename: str = "asset.png") -> str:
    """把绝对路径或 data URL / base64 落成本地文件。"""
    if not path_or_b64:
        raise ToolError("缺少图片内容")
    s = str(path_or_b64)
    if s.startswith("data:"):
        s = s.split(",", 1)[1]
        raw = base64.b64decode(s)
        out = os.path.join(TMP, filename)
        with open(out, "wb") as fh:
            fh.write(raw)
        return out
    if os.path.exists(s):
        return os.path.abspath(s)
    if len(s) > 200 and "," not in s:
        try:
            raw = base64.b64decode(s)
            out = os.path.join(TMP, filename)
            with open(out, "wb") as fh:
                fh.write(raw)
            return out
        except Exception:  # noqa: BLE001
            pass
    raise ToolError(f"找不到图片文件：{s[:80]}")


def _new_textbox(slide: Any, x: float, y: float, w: float, h: float) -> Any:
    shape = slide.Shapes.AddTextbox(1, x * 72, y * 72, w * 72, h * 72)
    try:
        shape.TextFrame2.AutoSize = 0   # 必须先关，否则后续设置会把高度压扁
    except Exception:  # noqa: BLE001
        pass
    return shape


# ================================================================ 读取类
@tool("get_deck_info", "读取当前演示文稿概况：页数、画布尺寸、当前页、文件名。", [])
def t_deck_info(ctx: Ctx) -> dict[str, Any]:
    pres = ctx.pres()
    w, h = ctx.size()
    return {"ok": True, "file": str(_safe(lambda: pres.FullName, "")),
            "slide_count": int(pres.Slides.Count),
            "canvas_in": {"width": _in(w), "height": _in(h)},
            "aspect": "16:9" if abs(w / h - 16 / 9) < 0.05 else ("4:3" if abs(w / h - 4 / 3) < 0.05 else "custom"),
            "current_slide": int(_safe(lambda: ctx.ppt.app.ActiveWindow.View.Slide.SlideIndex, 1))}


@tool("list_slides", "列出所有页的索引、标题首行、形状数量。做全局规划时先调它。", [])
def t_list_slides(ctx: Ctx) -> dict[str, Any]:
    pres = ctx.pres()
    out = []
    for i in range(1, pres.Slides.Count + 1):
        slide = pres.Slides(i)
        title = ""
        for j in range(1, slide.Shapes.Count + 1):
            t = _text_of(slide.Shapes(j), 80)
            if t:
                title = t.split("\n")[0]
                break
        out.append({"index": i, "title": title, "shapes": int(slide.Shapes.Count),
                    "layout": _safe(lambda: str(slide.CustomLayout.Name), "")})
    return {"ok": True, "count": len(out), "slides": out}


@tool("get_slide", "读取一页的完整结构：每个形状的 id、名称、位置尺寸、文字、字体、填充、线条。",
      [p("slide", "integer", "页码，从 1 开始", True),
       p("max_shapes", "integer", "最多返回多少个形状", default=80)])
def t_get_slide(ctx: Ctx, slide: int, max_shapes: int = 80) -> dict[str, Any]:
    s = ctx.slide(slide)
    shapes = [_shape_info(s.Shapes(i)) for i in range(1, min(s.Shapes.Count, int(max_shapes)) + 1)]
    return {"ok": True, "slide": int(slide), "shape_count": int(s.Shapes.Count),
            "background": _safe(lambda: colors.from_bgr(s.Background.Fill.ForeColor.RGB), None),
            "shapes": shapes}


@tool("get_shape", "读取单个形状的详细信息（含文字、字体、填充、线条、旋转）。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True)])
def t_get_shape(ctx: Ctx, slide: int, shape_id: int) -> dict[str, Any]:
    return {"ok": True, "shape": _shape_info(ctx.shape(ctx.slide(slide), shape_id))}


@tool("get_notes", "读取某页的演讲者备注。", [p("slide", "integer", "页码", True)])
def t_get_notes(ctx: Ctx, slide: int) -> dict[str, Any]:
    s = ctx.slide(slide)
    txt = _safe(lambda: str(s.NotesPage.Shapes(2).TextFrame.TextRange.Text), "")
    return {"ok": True, "slide": int(slide), "notes": txt.strip()}


# ================================================================ 页面管理
@tool("add_slide",
      "插入新页。layout=blank 空白；title_only 带真标题占位符；title_and_content 标题+正文占位符。"
      "用占位符建页，大纲视图和朗读功能才能识别标题。",
      [p("position", "integer", "插入到第几页（1 起），默认末尾"),
       p("layout", "string", "版式", enum=["blank", "title_only", "title_and_content"], default="blank"),
       p("activate", "boolean", "插入后切换过去", default=True)])
def t_add_slide(ctx: Ctx, position: int | None = None, layout: str = "blank",
                activate: bool = True) -> dict[str, Any]:
    pres = ctx.pres()
    idx = int(position) if position else pres.Slides.Count + 1
    kind = {"blank": 12, "title_only": 11, "title_and_content": 2}.get(str(layout), 12)
    slide = pres.Slides.Add(idx, kind)
    if activate:
        try:
            pres.Windows(1).View.GotoSlide(idx)
        except Exception:  # noqa: BLE001
            pass
    has_title = False
    try:
        has_title = slide.Shapes.Title is not None
    except Exception:  # noqa: BLE001
        has_title = False
    return {"ok": True, "slide": int(slide.SlideIndex), "count": int(pres.Slides.Count),
            "layout": layout, "has_title_placeholder": has_title}


@tool("set_title", "写标题占位符（真标题，不是普通文本框）。需要页面有 Title 占位符。",
      [p("slide", "integer", "页码", True), p("text", "string", "标题文字", True),
       p("size", "number", "字号（磅）"), p("color", "string", "颜色 #RRGGBB"),
       p("name", "string", "中文字体"), p("bold", "boolean", "加粗")])
def t_set_title(ctx: Ctx, slide: int, text: str, size: float | None = None,
                color: str | None = None, name: str | None = None,
                bold: bool | None = None) -> dict[str, Any]:
    s = ctx.slide(slide)
    try:
        title = s.Shapes.Title
    except Exception:  # noqa: BLE001
        raise ToolError("这一页没有标题占位符；先用 add_slide(layout='title_only') 建页") from None
    tr = title.TextFrame.TextRange
    tr.Text = str(text)
    _set_font(tr, name=name, size=size, color=color, bold=bold)
    return {"ok": True, "slide": int(slide), "shape_id": int(title.Id), "title": str(text)}


@tool("get_title", "读取标题占位符的文字；没有占位符时返回 exists=false。",
      [p("slide", "integer", "页码", True)])
def t_get_title(ctx: Ctx, slide: int) -> dict[str, Any]:
    s = ctx.slide(slide)
    try:
        title = s.Shapes.Title
        return {"ok": True, "slide": int(slide), "exists": True,
                "text": _text_of(title), "shape_id": int(title.Id)}
    except Exception:  # noqa: BLE001
        return {"ok": True, "slide": int(slide), "exists": False, "text": ""}


@tool("delete_slide", "删除指定页。", [p("slide", "integer", "页码", True)])
def t_delete_slide(ctx: Ctx, slide: int) -> dict[str, Any]:
    pres = ctx.pres()
    ctx.slide(slide).Delete()
    return {"ok": True, "deleted": int(slide), "count": int(pres.Slides.Count)}


@tool("duplicate_slide", "复制一页到指定位置（默认紧随其后）。返回新页索引。",
      [p("slide", "integer", "要复制的页", True),
       p("position", "integer", "放到第几页")])
def t_duplicate_slide(ctx: Ctx, slide: int, position: int | None = None) -> dict[str, Any]:
    pres = ctx.pres()
    src = ctx.slide(slide)
    before = pres.Slides.Count
    src.Copy()
    target = int(position) if position else int(slide) + 1
    pres.Slides.Paste(target)
    new_idx = target if pres.Slides.Count > before else pres.Slides.Count
    return {"ok": True, "slide": int(new_idx), "count": int(pres.Slides.Count)}


@tool("move_slide", "把一页移动到新位置。",
      [p("slide", "integer", "页码", True), p("to", "integer", "目标位置", True)])
def t_move_slide(ctx: Ctx, slide: int, to: int) -> dict[str, Any]:
    pres = ctx.pres()
    ctx.slide(slide).MoveTo(int(to))
    return {"ok": True, "slide": int(to), "count": int(pres.Slides.Count)}


@tool("set_slide_size", "设置画布尺寸：16:9 / 4:3 / 或自定义英寸。",
      [p("preset", "string", "16:9 或 4:3", enum=["16:9", "4:3", "custom"]),
       p("width_in", "number", "宽度（英寸），preset=custom 时必填"),
       p("height_in", "number", "高度（英寸）")])
def t_set_slide_size(ctx: Ctx, preset: str = "16:9", width_in: float | None = None,
                     height_in: float | None = None) -> dict[str, Any]:
    ps = ctx.pres().PageSetup
    if preset == "16:9":
        ps.SlideWidth, ps.SlideHeight = 960.0, 540.0
    elif preset == "4:3":
        ps.SlideWidth, ps.SlideHeight = 720.0, 540.0
    else:
        if not width_in or not height_in:
            raise ToolError("custom 需要 width_in 和 height_in")
        ps.SlideWidth, ps.SlideHeight = float(width_in) * 72, float(height_in) * 72
    w, h = ctx.size()
    return {"ok": True, "canvas_in": {"width": _in(w), "height": _in(h)}}


@tool("set_background", "设置某页背景：纯色或渐变。",
      [p("slide", "integer", "页码", True),
       p("color", "string", "纯色背景，如 #0B1220"),
       p("gradient", "array", "渐变两端颜色，如 [\"#0B1220\",\"#1B2A4A\"]"),
       p("angle", "number", "渐变角度", default=90)])
def t_set_background(ctx: Ctx, slide: int, color: str | None = None,
                     gradient: list[str] | None = None, angle: float = 90) -> dict[str, Any]:
    s = ctx.slide(slide)
    s.FollowMasterBackground = 0
    if gradient:
        s.Background.Fill.TwoColorGradient(1, 1)
        s.Background.Fill.ForeColor.RGB = colors.bgr(gradient[0])
        s.Background.Fill.BackColor.RGB = colors.bgr(gradient[1])
    else:
        s.Background.Fill.Solid()
        s.Background.Fill.ForeColor.RGB = colors.bgr(color or "#FFFFFF")
    return {"ok": True, "slide": int(slide)}


@tool("set_notes", "写入演讲者备注。",
      [p("slide", "integer", "页码", True), p("text", "string", "备注内容", True)])
def t_set_notes(ctx: Ctx, slide: int, text: str) -> dict[str, Any]:
    s = ctx.slide(slide)
    s.NotesPage.Shapes(2).TextFrame.TextRange.Text = text
    return {"ok": True, "slide": int(slide), "chars": len(text)}


@tool("go_to_slide", "把编辑视图切到指定页（不改内容）。", [p("slide", "integer", "页码", True)])
def t_go_to_slide(ctx: Ctx, slide: int) -> dict[str, Any]:
    pres = ctx.pres()
    pres.Windows(1).View.GotoSlide(int(slide))
    return {"ok": True, "slide": int(slide)}


@tool("set_transition", "设置翻页切换效果与时长为秒。",
      [p("slide", "integer", "页码", True),
       p("effect", "string", "切换效果", enum=list(TRANSITIONS), default="fade"),
       p("duration", "number", "时长（秒）", default=0.6)])
def t_set_transition(ctx: Ctx, slide: int, effect: str = "fade", duration: float = 0.6) -> dict[str, Any]:
    s = ctx.slide(slide)
    t = s.SlideShowTransition
    want = TRANSITIONS.get(str(effect), 0)
    try:
        t.EntryEffect = want
        t.Duration = float(duration)
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"设置切换失败：{exc}") from None
    actual = int(_safe(lambda: t.EntryEffect, want))
    return {"ok": True, "slide": int(slide), "effect": str(effect),
            "applied": actual, "verified": actual == want}


@tool("add_animation", "给形状加进入动画。",
      [p("slide", "integer", "页码", True),
       p("shape_id", "integer", "形状 id", True),
       p("effect", "string", "动画效果", enum=list(ANIM_EFFECTS), default="fade"),
       p("kind", "string", "动画类别：进入 / 退出 / 强调", enum=["entrance", "exit", "emphasis"], default="entrance"),
       p("trigger", "string", "触发方式", enum=list(ANIM_TRIGGERS), default="on_click"),
       p("duration", "number", "时长（秒）", default=0.5)])
def t_add_animation(ctx: Ctx, slide: int, shape_id: int, effect: str = "fade", kind: str = "entrance",
                    trigger: str = "on_click", duration: float = 0.5) -> dict[str, Any]:
    s = ctx.slide(slide)
    sh = ctx.shape(s, shape_id)
    seq = s.TimeLine.MainSequence
    try:
        eff = seq.AddEffect(sh, ANIM_EFFECTS.get(str(effect), 10))
        eff.Timing.TriggerType = ANIM_TRIGGERS.get(str(trigger), 1)
        eff.Timing.Duration = float(duration)
        if kind == "exit":
            eff.Exit = -1
        elif kind == "entrance":
            eff.Exit = 0
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"加动画失败：{exc}") from None
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "effect": str(effect), "kind": kind, "animations": int(seq.Count)}


# ================================================================ 形状创建
@tool("add_textbox", "插入文本框。坐标与尺寸单位是英寸；坐标可省略，省略时按当前页中心排布。",
      [p("slide", "integer", "页码", True),
       p("text", "string", "文字内容，\\n 换行", True),
       p("left", "number", "左边距（英寸）", default=1.0),
       p("top", "number", "上边距（英寸）", default=1.0),
       p("width", "number", "宽度（英寸）", default=6.0),
       p("height", "number", "高度（英寸）", default=1.0),
       p("font_size", "number", "字号（磅）", default=18),
       p("font_name", "string", "中文字体", default="微软雅黑"),
       p("latin_font", "string", "西文字体", default="Segoe UI"),
       p("bold", "boolean", "加粗", default=False),
       p("italic", "boolean", "斜体", default=False),
       p("color", "string", "文字颜色 #RRGGBB", default="#1A1A1A"),
       p("align", "string", "对齐", enum=["left", "center", "right"], default="left"),
       p("anchor", "string", "垂直对齐", enum=["top", "middle", "bottom"], default="top"),
       p("line_spacing", "number", "行距倍数", default=1.2),
       p("fill", "object", "填充：{type:'solid',color:'#FFF'}"),
       p("line", "object", "描边：{color:'#000',width:1}")])
def t_add_textbox(ctx: Ctx, slide: int, text: str, left: float = 1.0, top: float = 1.0,
                  width: float = 6.0, height: float = 1.0, font_size: float = 18,
                  font_name: str = "微软雅黑", latin_font: str = "Segoe UI",
                  bold: bool = False, italic: bool = False, color: str = "#1A1A1A",
                  align: str = "left", anchor: str = "top", line_spacing: float = 1.2,
                  fill: dict[str, Any] | None = None, line: dict[str, Any] | None = None) -> dict[str, Any]:
    s = ctx.slide(slide)
    sh = _new_textbox(s, float(left), float(top), float(width), float(height))
    sh.TextFrame.WordWrap = -1
    sh.TextFrame.MarginLeft = sh.TextFrame.MarginRight = 7.2
    sh.TextFrame.VerticalAnchor = {"top": 1, "middle": 3, "bottom": 4}[anchor]
    tr = sh.TextFrame.TextRange
    tr.Text = text
    _set_font(tr, name=font_name, latin=latin_font, size=float(font_size), bold=bold,
              italic=italic, color=color)
    tr.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[align]
    tr.ParagraphFormat.LineRuleWithin = -1
    tr.ParagraphFormat.SpaceWithin = float(line_spacing)
    sh.Line.Visible = 0
    _apply_fill(sh, fill)
    _apply_line(sh, line)
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id), "name": str(sh.Name)}


@tool("add_shape", "插入几何形状（矩形/圆角矩形/圆形/三角形/箭头/五角星等），可带文字。",
      [p("slide", "integer", "页码", True),
       p("shape", "string", "形状类型", enum=list(SHAPE_TYPES), default="rounded_rectangle"),
       p("left", "number", "左边距（英寸）", default=1.0),
       p("top", "number", "上边距（英寸）", default=1.0),
       p("width", "number", "宽度（英寸）", default=2.0),
       p("height", "number", "高度（英寸）", default=1.2),
       p("fill", "object", "填充：{type:'solid'|'gradient'|'none',color:'#RRGGBB',transparency:0}"),
       p("line", "object", "描边：{color,width,dash,transparency}"),
       p("text", "string", "形状内文字"),
       p("font_size", "number", "字号", default=14),
       p("color", "string", "文字颜色", default="#FFFFFF"),
       p("bold", "boolean", "加粗", default=True),
       p("align", "string", "水平对齐", enum=["left", "center", "right"], default="center"),
       p("radius_in", "number", "圆角半径（英寸）", default=0.08)])
def t_add_shape(ctx: Ctx, slide: int, shape: str = "rounded_rectangle", left: float = 1.0,
                top: float = 1.0, width: float = 2.0, height: float = 1.2,
                fill: dict[str, Any] | None = None, line: dict[str, Any] | None = None,
                text: str | None = None, font_size: float = 14, color: str = "#FFFFFF",
                bold: bool = True, align: str = "center", radius_in: float = 0.08) -> dict[str, Any]:
    s = ctx.slide(slide)
    kind = SHAPE_TYPES.get(str(shape), 5)
    sh = s.Shapes.AddShape(kind, float(left) * 72, float(top) * 72,
                           float(width) * 72, float(height) * 72)
    try:
        sh.TextFrame2.AutoSize = 0
    except Exception:  # noqa: BLE001
        pass
    if radius_in and kind == 5:
        try:
            sh.Adjustments[1] = min(0.5, float(radius_in) / max(min(width, height), 0.01))
        except Exception:  # noqa: BLE001
            pass
    _apply_fill(sh, fill or {"type": "solid", "color": "#1F3A93"})
    if line:
        _apply_line(sh, line)
    else:
        sh.Line.Visible = 0
    if text:
        tr = sh.TextFrame.TextRange
        tr.Text = text
        _set_font(tr, name="微软雅黑", latin="Segoe UI", size=float(font_size), bold=bold, color=color)
        tr.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[align]
        try:
            sh.TextFrame.VerticalAnchor = 3
            sh.TextFrame.MarginLeft = sh.TextFrame.MarginRight = 8
            sh.TextFrame.WordWrap = -1
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id), "shape": shape}


@tool("add_picture", "插入图片。参数传本地绝对路径，或 data:image/... 形式的 base64。",
      [p("slide", "integer", "页码", True),
       p("path", "string", "本地路径或 data URL", True),
       p("left", "number", "左边距（英寸）", default=1.0),
       p("top", "number", "上边距（英寸）", default=1.0),
       p("width", "number", "宽度（英寸）", default=4.0),
       p("height", "number", "高度（英寸）", default=2.25)])
def t_add_picture(ctx: Ctx, slide: int, path: str, left: float = 1.0, top: float = 1.0,
                  width: float = 4.0, height: float = 2.25) -> dict[str, Any]:
    s = ctx.slide(slide)
    fp = _materialize(path, "pic.png")
    sh = s.Shapes.AddPicture(fp, 0, -1, float(left) * 72, float(top) * 72,
                             float(width) * 72, float(height) * 72)
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id)}


@tool("add_line", "画直线/连接线，可设颜色、粗细、虚线、箭头。",
      [p("slide", "integer", "页码", True),
       p("x1", "number", "起点 x（英寸）", True), p("y1", "number", "起点 y", True),
       p("x2", "number", "终点 x（英寸）", True), p("y2", "number", "终点 y", True),
       p("color", "string", "颜色", default="#888888"),
       p("width", "number", "线宽（磅）", default=1.5),
       p("dash", "string", "线型", enum=["solid", "square_dot", "round_dot", "dash", "dash_dot", "long_dash"], default="solid"),
       p("begin_arrow", "string", "起点箭头", enum=["none", "triangle", "open", "stealth", "diamond", "oval"]),
       p("end_arrow", "string", "终点箭头", enum=["none", "triangle", "open", "stealth", "diamond", "oval"])])
def t_add_line(ctx: Ctx, slide: int, x1: float, y1: float, x2: float, y2: float,
               color: str = "#888888", width: float = 1.5, dash: str = "solid",
               begin_arrow: str | None = None, end_arrow: str | None = None) -> dict[str, Any]:
    s = ctx.slide(slide)
    sh = s.Shapes.AddLine(float(x1) * 72, float(y1) * 72, float(x2) * 72, float(y2) * 72)
    _apply_line(sh, {"color": color, "width": width, "dash": dash,
                     "begin_arrow": begin_arrow, "end_arrow": end_arrow})
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id)}


@tool("add_table", "插入表格，自动套用当前风格的表头与斑马纹。",
      [p("slide", "integer", "页码", True),
       p("headers", "array", "表头文字数组", True),
       p("rows", "array", "二维数组的行数据", True),
       p("left", "number", "左边距（英寸）", default=0.9),
       p("top", "number", "上边距（英寸）", default=1.8),
       p("width", "number", "总宽（英寸）", default=11.5),
       p("height", "number", "总高（英寸）", default=4.0),
       p("header_fill", "string", "表头底色", default="#12305C"),
       p("header_color", "string", "表头文字色", default="#FFFFFF"),
       p("body_fill", "string", "正文底色", default="#F4F6FA"),
       p("font_size", "number", "字号", default=12)])
def t_add_table(ctx: Ctx, slide: int, headers: list[Any], rows: list[list[Any]],
                left: float = 0.9, top: float = 1.8, width: float = 11.5, height: float = 4.0,
                header_fill: str = "#12305C", header_color: str = "#FFFFFF",
                body_fill: str = "#F4F6FA", font_size: float = 12) -> dict[str, Any]:
    s = ctx.slide(slide)
    nrows, ncols = len(rows) + 1, len(headers)
    sh = s.Shapes.AddTable(nrows, ncols, float(left) * 72, float(top) * 72,
                           float(width) * 72, float(height) * 72)
    table = sh.Table
    for j, head in enumerate(headers, start=1):
        cell = table.Cell(1, j)
        cell.Shape.Fill.Solid()
        cell.Shape.Fill.ForeColor.RGB = colors.bgr(header_fill)
        tr = cell.Shape.TextFrame.TextRange
        tr.Text = str(head)
        _set_font(tr, name="微软雅黑", latin="Segoe UI", size=float(font_size), bold=True,
                  color=header_color)
        tr.ParagraphFormat.Alignment = 2
        cell.Shape.TextFrame.VerticalAnchor = 3
    for i, row in enumerate(rows, start=2):
        for j in range(1, ncols + 1):
            cell = table.Cell(i, j)
            cell.Shape.Fill.Solid()
            cell.Shape.Fill.ForeColor.RGB = colors.bgr(body_fill if i % 2 == 0 else "#FFFFFF")
            tr = cell.Shape.TextFrame.TextRange
            tr.Text = str(row[j - 1]) if j - 1 < len(row) else ""
            _set_font(tr, name="微软雅黑", latin="Segoe UI", size=float(font_size) - 1,
                      color="#1B2430")
            tr.ParagraphFormat.Alignment = 1 if j == 1 else 2
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id),
            "rows": nrows, "cols": ncols}


@tool("add_chart", "插入原生 PowerPoint 图表（需本机安装 Excel 以写入数据）。",
      [p("slide", "integer", "页码", True),
       p("chart_type", "string", "图表类型", enum=list(XL_CHART_TYPES), default="column_clustered"),
       p("categories", "array", "分类轴标签", True),
       p("series", "array", "系列：[{name, values:[...]}]", True),
       p("left", "number", "左边距（英寸）", default=0.9),
       p("top", "number", "上边距（英寸）", default=1.8),
       p("width", "number", "宽度（英寸）", default=8.0),
       p("height", "number", "高度（英寸）", default=4.2),
       p("title", "string", "图表标题")])
def t_add_chart(ctx: Ctx, slide: int, categories: list[Any], series: list[dict[str, Any]],
                chart_type: str = "column_clustered", left: float = 0.9, top: float = 1.8,
                width: float = 8.0, height: float = 4.2, title: str | None = None) -> dict[str, Any]:
    s = ctx.slide(slide)
    xl_type = XL_CHART_TYPES.get(str(chart_type), 51)
    try:
        sh = s.Shapes.AddChart2(-1, xl_type, float(left) * 72, float(top) * 72,
                                float(width) * 72, float(height) * 72)
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"插入原生图表失败（多半是本机没有 Excel）：{exc}") from None
    chart = sh.Chart
    try:
        _chart_write(chart, categories, series)
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"写入图表数据失败（需要 Excel）：{exc}") from None
    if title:
        try:
            chart.HasTitle = -1
            chart.ChartTitle.Text = str(title)
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, "slide": int(slide), "shape_id": int(sh.Id), "chart_type": chart_type}


# ================================================================ 形状编辑
@tool("delete_shape", "删除形状。", [p("slide", "integer", "页码", True),
                                    p("shape_id", "integer", "形状 id", True)])
def t_delete_shape(ctx: Ctx, slide: int, shape_id: int) -> dict[str, Any]:
    s = ctx.slide(slide)
    ctx.shape(s, shape_id).Delete()
    return {"ok": True, "slide": int(slide), "deleted": int(shape_id)}


@tool("duplicate_shape", "原位复制形状（可带偏移），返回新形状 id。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("dx", "number", "x 偏移（英寸）", default=0.3),
       p("dy", "number", "y 偏移（英寸）", default=0.3)])
def t_duplicate_shape(ctx: Ctx, slide: int, shape_id: int, dx: float = 0.3,
                      dy: float = 0.3) -> dict[str, Any]:
    s = ctx.slide(slide)
    src = ctx.shape(s, shape_id)
    dup = src.Duplicate()
    try:
        new = dup.Item(1)
    except Exception:  # noqa: BLE001 - 个别版本直接返回 Shape
        new = dup
    new.Left = float(new.Left) + float(dx) * 72
    new.Top = float(new.Top) + float(dy) * 72
    return {"ok": True, "slide": int(slide), "shape_id": int(new.Id)}


@tool("set_position", "移动形状到指定英寸坐标。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("left", "number", "左（英寸）"), p("top", "number", "上（英寸）")])
def t_set_position(ctx: Ctx, slide: int, shape_id: int, left: float | None = None,
                   top: float | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    if left is not None:
        sh.Left = float(left) * 72
    if top is not None:
        sh.Top = float(top) * 72
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "left_in": _in(sh.Left), "top_in": _in(sh.Top)}


@tool("set_size", "设置形状宽高（英寸）。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("width", "number", "宽（英寸）"), p("height", "number", "高（英寸）")])
def t_set_size(ctx: Ctx, slide: int, shape_id: int, width: float | None = None,
               height: float | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    if width is not None:
        sh.Width = float(width) * 72
    if height is not None:
        sh.Height = float(height) * 72
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "width_in": _in(sh.Width), "height_in": _in(sh.Height)}


@tool("set_rotation", "旋转形状（角度，顺时针）。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("angle", "number", "角度", True)])
def t_set_rotation(ctx: Ctx, slide: int, shape_id: int, angle: float) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    sh.Rotation = float(angle) % 360
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "rotation": float(angle)}


@tool("set_zorder", "调整层级：bring_to_front / send_to_back / bring_forward / send_backward。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("action", "string", "层级动作",
         enum=["bring_to_front", "send_to_back", "bring_forward", "send_backward"], default="bring_to_front")])
def t_set_zorder(ctx: Ctx, slide: int, shape_id: int, action: str = "bring_to_front") -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    sh.ZOrder({"bring_to_front": 0, "send_to_back": 1,
               "bring_forward": 2, "send_backward": 3}[action])
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "zorder": action}


def _index_of(slide: Any, shape_id: int) -> int:
    for i in range(1, slide.Shapes.Count + 1):
        if int(slide.Shapes(i).Id) == int(shape_id):
            return i
    raise ToolError(f"形状 {shape_id} 不在第 {slide.SlideIndex} 页")


@tool("align_shapes", "让一组形状互相对齐（左/中/右/上/中/下）。",
      [p("slide", "integer", "页码", True),
       p("shape_ids", "array", "形状 id 数组", True),
       p("alignment", "string", "对齐方式",
         enum=["left", "center", "right", "top", "middle", "bottom"], default="left")])
def t_align_shapes(ctx: Ctx, slide: int, shape_ids: list[int], alignment: str = "left") -> dict[str, Any]:
    s = ctx.slide(slide)
    idx = [_index_of(s, int(i)) for i in shape_ids]
    rng = s.Shapes.Range(idx)
    rng.Align({"left": 0, "center": 1, "right": 2, "top": 3, "middle": 4, "bottom": 5}[alignment], 0)
    return {"ok": True, "slide": int(slide), "count": len(idx), "alignment": alignment}


@tool("distribute_shapes", "等距分布一组形状（水平或垂直）。",
      [p("slide", "integer", "页码", True), p("shape_ids", "array", "形状 id 数组", True),
       p("direction", "string", "方向", enum=["horizontal", "vertical"], default="horizontal")])
def t_distribute_shapes(ctx: Ctx, slide: int, shape_ids: list[int],
                        direction: str = "horizontal") -> dict[str, Any]:
    s = ctx.slide(slide)
    idx = [_index_of(s, int(i)) for i in shape_ids]
    s.Shapes.Range(idx).Distribute(0 if direction == "horizontal" else 1, 0)
    return {"ok": True, "slide": int(slide), "count": len(idx), "direction": direction}


@tool("group_shapes", "把多个形状编组。",
      [p("slide", "integer", "页码", True), p("shape_ids", "array", "形状 id 数组", True)])
def t_group_shapes(ctx: Ctx, slide: int, shape_ids: list[int]) -> dict[str, Any]:
    s = ctx.slide(slide)
    idx = [_index_of(s, int(i)) for i in shape_ids]
    grp = s.Shapes.Range(idx).Group()
    return {"ok": True, "slide": int(slide), "shape_id": int(grp.Id)}


@tool("set_shape_name", "给形状改名，便于后续按名字引用。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("name", "string", "新名称", True)])
def t_set_shape_name(ctx: Ctx, slide: int, shape_id: int, name: str) -> dict[str, Any]:
    ctx.shape(ctx.slide(slide), shape_id).Name = str(name)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "name": name}


@tool("set_hyperlink", "给形状加点击超链接。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("url", "string", "链接地址", True)])
def t_set_hyperlink(ctx: Ctx, slide: int, shape_id: int, url: str) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    sh.ActionSettings(1).Hyperlink.Address = str(url)  # ppMouseClick
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "url": url}


# ================================================================ 文字与格式
@tool("set_text", "替换或追加形状里的文字，保留原有字体与段落格式。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("text", "string", "新文字", True),
       p("mode", "string", "替换还是追加", enum=["replace", "append"], default="replace")])
def t_set_text(ctx: Ctx, slide: int, shape_id: int, text: str, mode: str = "replace") -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    tr = sh.TextFrame.TextRange
    tr.Text = text if mode == "replace" else (str(tr.Text) + text)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "chars": len(str(tr.Text))}


@tool("set_font", "设置字体、字号、粗斜体、下划线、颜色、字距。作用于整个形状。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("name", "string", "中文字体，如 微软雅黑 / 思源黑体 / 宋体"),
       p("latin", "string", "西文字体，如 Segoe UI / Arial"),
       p("size", "number", "字号（磅）"),
       p("bold", "boolean", "加粗"), p("italic", "boolean", "斜体"),
       p("underline", "boolean", "下划线"),
       p("color", "string", "颜色 #RRGGBB"),
       p("spacing", "number", "字距（磅）")])
def t_set_font(ctx: Ctx, slide: int, shape_id: int, name: str | None = None,
               latin: str | None = None, size: float | None = None, bold: bool | None = None,
               italic: bool | None = None, underline: bool | None = None,
               color: str | None = None, spacing: float | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    tr = sh.TextFrame.TextRange
    _set_font(tr, name=name, latin=latin, size=size, bold=bold, italic=italic,
              underline=underline, color=color)
    if spacing is not None:
        sh.TextFrame2.TextRange.Font.Spacing = float(spacing)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "font": _shape_info(sh).get("font")}


@tool("set_paragraph", "设置段落格式：对齐、行距、段前段后、项目符号。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("align", "string", "对齐", enum=["left", "center", "right", "justify"]),
       p("line_spacing", "number", "行距倍数"),
       p("space_before", "number", "段前（磅）"), p("space_after", "number", "段后（磅）"),
       p("bullet", "boolean", "是否显示项目符号"),
       p("bullet_type", "string", "列表类型：无 / 项目符号 / 编号", enum=["none", "bullet", "number"]),
       p("bullet_char", "string", "项目符号字符，如 •")])
def t_set_paragraph(ctx: Ctx, slide: int, shape_id: int, align: str | None = None,
                    line_spacing: float | None = None, space_before: float | None = None,
                    space_after: float | None = None, bullet: bool | None = None,
                    bullet_type: str | None = None, bullet_char: str | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    tr = sh.TextFrame.TextRange
    for i in range(1, tr.Paragraphs().Count + 1):
        para = tr.Paragraphs(i)
        fmt = para.ParagraphFormat
        if align:
            fmt.Alignment = {"left": 1, "center": 2, "right": 3, "justify": 4}[align]
        if line_spacing is not None:
            fmt.LineRuleWithin = -1
            fmt.SpaceWithin = float(line_spacing)
        if space_before is not None:
            fmt.SpaceBefore = float(space_before)
        if space_after is not None:
            fmt.SpaceAfter = float(space_after)
        if bullet is not None:
            fmt.Bullet.Visible = -1 if bullet else 0
            if bullet and bullet_char:
                fmt.Bullet.Character = ord(bullet_char[0])
        if bullet_type:
            if bullet_type == "none":
                fmt.Bullet.Visible = 0
            else:
                fmt.Bullet.Visible = -1
                fmt.Bullet.Type = 1 if bullet_type == "bullet" else 2  # 1=符号 2=编号
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("add_paragraph", "在形状末尾追加一个段落。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("text", "string", "段落文字", True),
       p("size", "number", "字号"), p("color", "string", "颜色"),
       p("bullet", "boolean", "加项目符号", default=False)])
def t_add_paragraph(ctx: Ctx, slide: int, shape_id: int, text: str, size: float | None = None,
                    color: str | None = None, bullet: bool = False) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    tr = sh.TextFrame.TextRange
    last = tr.Paragraphs(tr.Paragraphs().Count)
    last.InsertAfter("\r" + text)
    newp = tr.Paragraphs(tr.Paragraphs().Count)
    if size:
        newp.Font.Size = float(size)
    if color:
        newp.Font.Color.RGB = colors.bgr(color)
    newp.ParagraphFormat.Bullet.Visible = -1 if bullet else 0
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("set_text_frame", "设置文本框内边距、垂直对齐、自动缩放、自动换行。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("anchor", "string", "垂直对齐", enum=["top", "middle", "bottom"]),
       p("margin_left", "number", "左内边距（磅）"), p("margin_top", "number", "上内边距（磅）"),
       p("margin_right", "number", "右内边距（磅）"), p("margin_bottom", "number", "下内边距（磅）"),
       p("autosize", "string", "自动缩放", enum=["none", "shape_to_fit_text", "text_to_fit_shape"]),
       p("word_wrap", "boolean", "自动换行")])
def t_set_text_frame(ctx: Ctx, slide: int, shape_id: int, anchor: str | None = None,
                     margin_left: float | None = None, margin_top: float | None = None,
                     margin_right: float | None = None, margin_bottom: float | None = None,
                     autosize: str | None = None, word_wrap: bool | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    if autosize:
        try:
            sh.TextFrame2.AutoSize = {"none": 0, "shape_to_fit_text": 1, "text_to_fit_shape": 2}[autosize]
        except Exception:  # noqa: BLE001
            pass
    if word_wrap is not None:
        sh.TextFrame.WordWrap = -1 if word_wrap else 0
    if anchor:
        sh.TextFrame.VerticalAnchor = {"top": 1, "middle": 3, "bottom": 4}[anchor]
    for value, attr in ((margin_left, "MarginLeft"), (margin_top, "MarginTop"),
                        (margin_right, "MarginRight"), (margin_bottom, "MarginBottom")):
        if value is not None:
            setattr(sh.TextFrame, attr, float(value))
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("set_character_format",
      "字符级格式：字距、基线偏移、全部大写/小型大写、上标/下标、字偶距、删除线、下划线样式。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("spacing", "number", "字距（磅），负值收紧"),
       p("baseline", "number", "基线偏移（磅），正值抬高"),
       p("all_caps", "boolean", "全部大写"), p("small_caps", "boolean", "小型大写"),
       p("superscript", "boolean", "上标"), p("subscript", "boolean", "下标"),
       p("kerning", "number", "字偶距（磅）"),
       p("strike", "boolean", "删除线"), p("double_strike", "boolean", "双删除线"),
       p("underline_style", "string", "下划线样式",
         enum=["none", "single", "double", "heavy", "dotted", "dash", "dash_long", "wave"]),
       p("underline_color", "string", "下划线颜色 #RRGGBB")])
def t_set_character_format(ctx: Ctx, slide: int, shape_id: int, spacing: float | None = None,
                           baseline: float | None = None, all_caps: bool | None = None,
                           small_caps: bool | None = None, superscript: bool | None = None,
                           subscript: bool | None = None, kerning: float | None = None,
                           strike: bool | None = None, double_strike: bool | None = None,
                           underline_style: str | None = None,
                           underline_color: str | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    f2 = sh.TextFrame2.TextRange.Font
    if spacing is not None:
        f2.Spacing = float(spacing)
    if baseline is not None:
        f2.BaselineOffset = float(baseline)
    if all_caps is not None:
        f2.Allcaps = -1 if all_caps else 0
    if small_caps is not None:
        f2.Smallcaps = -1 if small_caps else 0
    if superscript is not None:
        f2.Subscript = 0
        f2.Superscript = -1 if superscript else 0
    if subscript is not None:
        f2.Superscript = 0
        f2.Subscript = -1 if subscript else 0
    if kerning is not None:
        f2.Kerning = float(kerning)
    if strike is not None:
        f2.Strike = -1 if strike else 0
    if double_strike is not None:
        f2.DoubleStrikeThrough = -1 if double_strike else 0
    if underline_style:
        f2.UnderlineStyle = {"none": 0, "single": 1, "double": 3, "heavy": 4,
                             "dotted": 5, "dash": 7, "dash_long": 9, "wave": 13}.get(
            str(underline_style), 1)
    if underline_color:
        f2.UnderlineColor.RGB = colors.bgr(underline_color)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("set_indent", "段落缩进：左缩进、首行缩进（负值=悬挂缩进）、右缩进、大纲级别。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("left", "number", "左缩进（磅）"), p("first_line", "number", "首行缩进（磅）"),
       p("right", "number", "右缩进（磅）"),
       p("level", "integer", "大纲级别 1-5（做多级列表）")])
def t_set_indent(ctx: Ctx, slide: int, shape_id: int, left: float | None = None,
                 first_line: float | None = None, right: float | None = None,
                 level: int | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    pf = sh.TextFrame2.TextRange.ParagraphFormat
    if left is not None:
        pf.LeftIndent = float(left)
    if first_line is not None:
        pf.FirstLineIndent = float(first_line)
    if right is not None:
        pf.RightIndent = float(right)
    if level is not None:
        pf.IndentLevel = int(level)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("add_equation",
      "插入 LaTeX 公式（富文本，可编辑，支持真上下标）。"
      "支持 \\frac{}{} \\sqrt{} \\int_0^1 \\sum_{i=1}^n \\alpha \\le 等常用语法。",
      [p("slide", "integer", "页码", True), p("latex", "string", "LaTeX 公式，如 f(x)=\\int_0^1 x^2 dx", True),
       p("left", "number", "左边距（英寸）", default=1.0),
       p("top", "number", "上边距（英寸）", default=2.2),
       p("width", "number", "宽度（英寸）", default=11.3),
       p("height", "number", "高度（英寸）", default=1.6),
       p("size", "number", "字号（磅）", default=32),
       p("color", "string", "颜色 #RRGGBB"),
       p("align", "string", "对齐", enum=["left", "center", "right"], default="center")])
def t_add_equation(ctx: Ctx, slide: int, latex: str, left: float = 1.0, top: float = 2.2,
                   width: float = 11.3, height: float = 1.6, size: float = 32,
                   color: str | None = None, align: str = "center") -> dict[str, Any]:
    from . import mathfmt

    s = ctx.slide(slide)
    box = _new_textbox(s, float(left), float(top), float(width), float(height))
    box.TextFrame.WordWrap = -1
    box.TextFrame.VerticalAnchor = 3
    box.Line.Visible = 0
    runs = mathfmt.latex_to_runs(latex)
    mathfmt.apply_runs(box, runs, size=float(size), color=color)
    box.TextFrame2.TextRange.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[align]
    return {"ok": True, "slide": int(slide), "shape_id": int(box.Id),
            "text": mathfmt.runs_text(runs), "runs": len(runs)}


# ================================================================ 填充 / 线条 / 效果
@tool("set_fill", "设置填充：纯色、渐变、图片或无填充。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("type", "string", "填充类型", enum=["solid", "gradient", "picture", "none"], default="solid"),
       p("color", "string", "纯色颜色"), p("colors", "array", "渐变两端颜色"),
       p("angle", "number", "渐变角度", default=90), p("transparency", "number", "透明度 0-1", default=0),
       p("path", "string", "图片填充的本地路径")])
def t_set_fill(ctx: Ctx, slide: int, shape_id: int, type: str = "solid", color: str | None = None,
               colors_: list[str] | None = None, angle: float = 90, transparency: float = 0.0,
               path: str | None = None, **kw: Any) -> dict[str, Any]:
    spec = {"type": type, "color": color, "colors": colors_ or kw.get("colors"),
            "angle": angle, "transparency": transparency, "path": path}
    sh = ctx.shape(ctx.slide(slide), shape_id)
    _apply_fill(sh, spec)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "type": type}


@tool("set_line", "设置描边：颜色、粗细、虚线、透明度、箭头，或隐藏。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("color", "string", "颜色"), p("width", "number", "线宽（磅）"),
       p("dash", "string", "线型", enum=["solid", "square_dot", "round_dot", "dash", "dash_dot", "long_dash"]),
       p("transparency", "number", "透明度 0-1"),
       p("begin_arrow", "string", "起点箭头", enum=["none", "triangle", "open", "stealth", "diamond", "oval"]),
       p("end_arrow", "string", "终点箭头", enum=["none", "triangle", "open", "stealth", "diamond", "oval"]),
       p("visible", "boolean", "是否显示描边")])
def t_set_line(ctx: Ctx, slide: int, shape_id: int, color: str | None = None,
               width: float | None = None, dash: str | None = None,
               transparency: float | None = None, begin_arrow: str | None = None,
               end_arrow: str | None = None, visible: bool | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    _apply_line(sh, {"color": color, "width": width, "dash": dash, "transparency": transparency,
                     "begin_arrow": begin_arrow, "end_arrow": end_arrow, "visible": visible})
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


@tool("set_effects", "设置阴影 / 发光 / 倒影。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "形状 id", True),
       p("shadow", "boolean", "开阴影"),
       p("shadow_color", "string", "阴影颜色"), p("shadow_blur", "number", "阴影模糊（磅）"),
       p("shadow_offset", "number", "阴影距离（磅）"), p("shadow_angle", "number", "阴影角度", default=45),
       p("shadow_transparency", "number", "阴影透明度 0-1", default=0.6),
       p("glow", "boolean", "开发光"), p("glow_color", "string", "发光颜色"),
       p("glow_radius", "number", "发光半径（磅）", default=8),
       p("reflection", "boolean", "开倒影")])
def t_set_effects(ctx: Ctx, slide: int, shape_id: int, shadow: bool | None = None,
                  shadow_color: str | None = None, shadow_blur: float | None = None,
                  shadow_offset: float | None = None, shadow_angle: float = 45,
                  shadow_transparency: float = 0.6, glow: bool | None = None,
                  glow_color: str | None = None, glow_radius: float = 8,
                  reflection: bool | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    if shadow is not None:
        sh.Shadow.Visible = -1 if shadow else 0
        if shadow:
            sh.Shadow.Type = 2
            if shadow_blur is not None:
                sh.Shadow.Blur = float(shadow_blur)
            if shadow_offset is not None:
                sh.Shadow.OffsetX = float(shadow_offset) * 0.7
                sh.Shadow.OffsetY = float(shadow_offset) * 0.7
            sh.Shadow.Transparency = float(shadow_transparency)
            if shadow_color:
                sh.Shadow.ForeColor.RGB = colors.bgr(shadow_color)
    if glow is not None:
        try:
            sh.Glow.Visible = -1 if glow else 0
            if glow:
                sh.Glow.Radius = float(glow_radius)
                if glow_color:
                    sh.Glow.Color.RGB = colors.bgr(glow_color)
        except Exception:  # noqa: BLE001
            pass
    if reflection is not None:
        try:
            sh.Reflection.Visible = -1 if reflection else 0
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


# ================================================================ 表格
@tool("set_table_cell", "设置单元格文字与底色。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "表格形状 id", True),
       p("row", "integer", "行号（1 起）", True), p("col", "integer", "列号（1 起）", True),
       p("text", "string", "文字"), p("fill", "string", "底色 #RRGGBB"),
       p("color", "string", "文字颜色"), p("size", "number", "字号"), p("bold", "boolean", "加粗")])
def t_set_table_cell(ctx: Ctx, slide: int, shape_id: int, row: int, col: int,
                     text: str | None = None, fill: str | None = None, color: str | None = None,
                     size: float | None = None, bold: bool | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    cell = sh.Table.Cell(int(row), int(col))
    if fill:
        cell.Shape.Fill.Solid()
        cell.Shape.Fill.ForeColor.RGB = colors.bgr(fill)
    tr = cell.Shape.TextFrame.TextRange
    if text is not None:
        tr.Text = str(text)
    _set_font(tr, size=size, color=color, bold=bold)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id), "row": row, "col": col}


@tool("merge_table_cells", "合并表格单元格。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "表格形状 id", True),
       p("start_row", "integer", "起始行", True), p("start_col", "integer", "起始列", True),
       p("end_row", "integer", "结束行", True), p("end_col", "integer", "结束列", True)])
def t_merge_table_cells(ctx: Ctx, slide: int, shape_id: int, start_row: int, start_col: int,
                        end_row: int, end_col: int) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    cell = sh.Table.Cell(int(start_row), int(start_col))
    cell.Merge(sh.Table.Cell(int(end_row), int(end_col)))
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id)}


# ================================================================ 模板绘制
@tool("apply_style_slide",
      "按模板风格 + 版式直接生成一整页（推荐用它出页，比手工摆坐标稳）。版式见 list_styles。",
      [p("style", "string", "风格 id，见 list_styles", True),
       p("layout", "string", "版式名，见 list_styles", True),
       p("content", "object", "版式数据，例如 {title, kicker, bullets:[...]}", True),
       p("slide", "integer", "画到第几页；不传则新建一页"),
       p("position", "integer", "新建页插入位置（默认末尾）")])
def t_apply_style_slide(ctx: Ctx, style: str, layout: str, content: dict[str, Any],
                        slide: int | None = None, position: int | None = None) -> dict[str, Any]:
    pres = ctx.pres()
    w, h = ctx.size()
    if slide is None:
        idx = int(position) if position else pres.Slides.Count + 1
        target = pres.Slides.Add(idx, 12)
    else:
        target = ctx.slide(slide)
        for i in range(target.Shapes.Count, 0, -1):
            target.Shapes(i).Delete()
    data = dict(content)
    data.setdefault("footer_index", int(target.SlideIndex))
    data.setdefault("footer_label", styles.STYLES.get(style, {}).get("name", ""))
    info = styles.draw_slide(ctx.ppt, target, style, layout, data, w, h)
    return {"ok": True, "slide": int(target.SlideIndex), **info}


@tool("add_omml_equation",
      "插入**原生 OMML 公式**：真分式、真积分上下限，双击可编辑。比 add_equation 更像排版稿，"
      "代价是一次磁盘往返（约 300–600ms）并会占用剪贴板。复杂公式优先用它。",
      [p("slide", "integer", "页码", True), p("latex", "string", "LaTeX 公式", True),
       p("left", "number", "左边距（英寸）", default=0.85),
       p("top", "number", "上边距（英寸）", default=2.2),
       p("width", "number", "宽度（英寸）", default=11.6),
       p("height", "number", "高度（英寸）", default=1.4),
       p("size", "number", "字号（磅）", default=32),
       p("align", "string", "对齐", enum=["left", "center", "right"], default="center")])
def t_add_omml_equation(ctx: Ctx, slide: int, latex: str, left: float = 0.85, top: float = 2.2,
                        width: float = 11.6, height: float = 1.4, size: float = 32,
                        align: str = "center") -> dict[str, Any]:
    import time as _time

    from . import omml

    s = ctx.slide(slide)
    pres = ctx.pres()
    app = ctx.ppt.app
    path = omml.temp_pptx_path()
    omml.build_equation_pptx(latex, path, width_in=float(width), height_in=float(height),
                             size_pt=float(size), align=align)
    tmp = None
    try:
        tmp = app.Presentations.Open(path, ReadOnly=-1, WithWindow=0)
        tmp.Slides(1).Shapes(1).Copy()
        pasted = None
        for _ in range(3):
            try:
                rng = s.Shapes.Paste()
                pasted = rng.Item(1) if hasattr(rng, "Item") else rng
                break
            except Exception:  # noqa: BLE001 - 剪贴板偶发占用
                _time.sleep(0.3)
        if pasted is None:
            raise ToolError("剪贴板被占用，粘贴失败；请稍后重试或改用 add_equation")
        pasted.Left = float(left) * 72
        pasted.Top = float(top) * 72
        pasted.Width = float(width) * 72
        pasted.Height = float(height) * 72
        shape_id = int(pasted.Id)
    except ToolError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"插入原生公式失败：{exc}") from None
    finally:
        if tmp is not None:
            try:
                tmp.Close()
            except Exception:  # noqa: BLE001
                pass
        try:
            os.remove(path)
        except OSError:
            pass
    return {"ok": True, "slide": int(slide), "shape_id": shape_id, "native": True,
            "omml_bytes": len(omml.latex_to_omml(latex))}


@tool("list_styles", "列出可用的模板风格与版式（含每种版式需要哪些字段）。", [])
def t_list_styles(ctx: Ctx) -> dict[str, Any]:
    return {"ok": True,
            "styles": [{"id": k, "name": v["name"], "description": v["description"]}
                       for k, v in styles.STYLES.items()],
            "layouts": styles.LAYOUTS,
            "layout_fields": {
                "cover": ["kicker", "title", "subtitle", "footnote"],
                "section": ["number", "title", "subtitle"],
                "agenda": ["title", "items"],
                "bullets": ["title", "kicker", "bullets:[{text,detail}]"],
                "cards": ["title", "items:[{title,text}]"],
                "kpi": ["title", "items:[{value,label,note}]"],
                "two_col": ["title", "left:{heading,bullets}", "right:{heading,bullets}"],
                "image_text": ["title", "image(本地路径)", "bullets", "side:left|right"],
                "quote": ["quote", "author", "role"],
                "timeline": ["title", "items:[{time,title,text}]"],
                "table": ["title", "headers", "rows"],
                "chart": ["title", "chart:{categories,series:[{name,values}]}"],
                "process": ["title", "steps:[{title,text}]"],
                "formula": ["title", "latex", "note", "size"],
                "closing": ["title", "subtitle", "contact"],
            }}


# ================================================================ 渲染 / 校验
@tool("render_slide", "把某页导出 PNG 并做版面体检（越界/溢出/重叠/对比度）。改完务必调它复查。",
      [p("slide", "integer", "页码", True),
       p("width", "integer", "导出像素宽", default=1600)])
def t_render_slide(ctx: Ctx, slide: int, width: int = 1600) -> dict[str, Any]:
    pres = ctx.pres()
    s = ctx.slide(slide)
    key = str(_safe(lambda: pres.Name, "deck"))
    path = render.slide_png_path(key, int(slide))
    render.export_slide(s, path, int(width))
    w, h = ctx.size()
    report = render.lint_slide(s, w, h)
    return {"ok": True, "slide": int(slide), "image": path, **report}


@tool("render_deck", "导出全部页并拼成一张总览图，用于整体检查节奏与风格一致性。",
      [p("width", "integer", "单页像素宽", default=960),
       p("cols", "integer", "拼图列数", default=3)])
def t_render_deck(ctx: Ctx, width: int = 960, cols: int = 3) -> dict[str, Any]:
    pres = ctx.pres()
    key = str(_safe(lambda: pres.Name, "deck"))
    paths = []
    for i in range(1, pres.Slides.Count + 1):
        p_ = render.slide_png_path(key, i)
        render.export_slide(pres.Slides(i), p_, int(width))
        paths.append(p_)
    sheet = os.path.join(render.RENDER_DIR, f"{key.replace(' ', '_')}-sheet.png")
    render.contact_sheet(paths, sheet, cols=int(cols))
    return {"ok": True, "image": sheet, "slides": len(paths)}


@tool("lint_deck", "对全部页面做版面体检，返回问题清单（不导出图片）。", [])
def t_lint_deck(ctx: Ctx) -> dict[str, Any]:
    return {"ok": True, **render.lint_presentation(ctx.pres())}


# ================================================================ 模板 / 母版 / 节
@tool("get_capabilities", "探测当前 PowerPoint 版本与可用功能。换机器或换版本时先调它。", [])
def t_capabilities(ctx: Ctx) -> dict[str, Any]:
    info = ctx.caps().summary()
    return {"ok": True, **info, "tool_count": len(TOOLS)}


@tool("list_layouts", "列出当前母版里的所有版式（名称+序号）。套用企业模板时先看这个。", [])
def t_list_layouts(ctx: Ctx) -> dict[str, Any]:
    ctx.require("layouts")
    pres = ctx.pres()
    m = pres.SlideMaster
    out = []
    for i in range(1, m.CustomLayouts.Count + 1):
        lay = m.CustomLayouts(i)
        out.append({"index": i, "name": str(lay.Name),
                    "placeholders": int(_safe(lambda: lay.Shapes.Count, 0))})
    return {"ok": True, "count": len(out), "layouts": out,
            "master_name": str(_safe(lambda: m.Name, ""))}


@tool("set_layout", "把某一页套用指定版式（母版里的版式名或序号）。这会重置该页占位符。",
      [p("slide", "integer", "页码", True),
       p("layout", "string", "版式名称（可部分匹配）或序号", True)])
def t_set_layout(ctx: Ctx, slide: int, layout: str) -> dict[str, Any]:
    ctx.require("layout_assign")
    s = ctx.slide(slide)
    m = ctx.pres().SlideMaster
    target = None
    for i in range(1, m.CustomLayouts.Count + 1):
        lay = m.CustomLayouts(i)
        if str(lay.Name) == str(layout) or (str(layout).isdigit() and int(layout) == i):
            target = lay
            break
    if target is None:
        key = str(layout).lower()
        for i in range(1, m.CustomLayouts.Count + 1):
            lay = m.CustomLayouts(i)
            if key in str(lay.Name).lower():
                target = lay
                break
    if target is None:
        raise ToolError(f"找不到版式 {layout!r}；先调 list_layouts 看可用名称")
    s.CustomLayout = target
    return {"ok": True, "slide": int(slide), "layout": str(target.Name)}


@tool("apply_template", "套用外部模板文件（.potx / .pot / .pptx），把母版、配色、字体整体换掉。",
      [p("path", "string", "模板文件绝对路径", True)])
def t_apply_template(ctx: Ctx, path: str) -> dict[str, Any]:
    if not os.path.exists(path):
        raise ToolError(f"模板文件不存在：{path}")
    pres = ctx.pres()
    pres.ApplyTemplate(os.path.abspath(path))
    return {"ok": True, "template": os.path.basename(path),
            "layouts": int(_safe(lambda: pres.SlideMaster.CustomLayouts.Count, 0))}


@tool("add_section", "新增一个节（幻灯片分组），便于长文档管理。",
      [p("name", "string", "节名称", True),
       p("before", "integer", "插到第几个节之前，默认末尾")])
def t_add_section(ctx: Ctx, name: str, before: int | None = None) -> dict[str, Any]:
    ctx.require("sections")
    pres = ctx.pres()
    idx = int(before) if before else pres.SectionProperties.Count + 1
    pres.SectionProperties.AddSection(idx, str(name))
    return {"ok": True, "sections": int(pres.SectionProperties.Count), "name": str(name)}


@tool("set_slide_hidden", "隐藏/显示某页（放映时跳过，编辑时仍在）。",
      [p("slide", "integer", "页码", True), p("hidden", "boolean", "是否隐藏", default=True)])
def t_set_slide_hidden(ctx: Ctx, slide: int, hidden: bool = True) -> dict[str, Any]:
    s = ctx.slide(slide)
    s.Hidden = -1 if hidden else 0
    return {"ok": True, "slide": int(slide), "hidden": bool(hidden)}


# ================================================================ SmartArt / 连接符 / 裁剪
@tool("add_smartart", "插入 SmartArt（流程图/层级图/循环图等，134 种版式），并填入节点文字。",
      [p("slide", "integer", "页码", True),
       p("layout", "string", "版式名（可部分匹配，如 基本流程 / 层次结构）", default="基本列表"),
       p("items", "array", "节点文字数组", True),
       p("left", "number", "左边距（英寸）", default=1.0),
       p("top", "number", "上边距（英寸）", default=2.0),
       p("width", "number", "宽度（英寸）", default=6.0),
       p("height", "number", "高度（英寸）", default=3.0)])
def t_add_smartart(ctx: Ctx, slide: int, items: list[Any], layout: str = "基本列表",
                   left: float = 1.0, top: float = 2.0, width: float = 6.0,
                   height: float = 3.0) -> dict[str, Any]:
    ctx.require("smartart", "老版本或 WPS 可能没有 SmartArt 对象模型")
    s = ctx.slide(slide)
    app = ctx.ppt.app
    target = None
    for i in range(1, app.SmartArtLayouts.Count + 1):
        lay = app.SmartArtLayouts(i)
        if str(lay.Name) == str(layout):
            target = lay
            break
    if target is None:
        key = str(layout).lower()
        for i in range(1, app.SmartArtLayouts.Count + 1):
            lay = app.SmartArtLayouts(i)
            if key in str(lay.Name).lower():
                target = lay
                break
    if target is None:
        target = app.SmartArtLayouts(1)
    shp = s.Shapes.AddSmartArt(target, float(left) * 72, float(top) * 72,
                               float(width) * 72, float(height) * 72)
    sa = shp.SmartArt
    nodes = sa.Nodes
    for i, text in enumerate(items):
        node = nodes.Item(i + 1) if i + 1 <= nodes.Count else nodes.Add()
        node.TextFrame2.TextRange.Text = str(text)
    return {"ok": True, "slide": int(slide), "shape_id": int(shp.Id),
            "layout": str(target.Name), "nodes": len(items)}


@tool("add_connector", "画连接符（直线/肘形/曲线），可挂到形状上，随形状移动。",
      [p("slide", "integer", "页码", True),
       p("kind", "string", "类型", enum=["straight", "elbow", "curve"], default="elbow"),
       p("x1", "number", "起点 x（英寸）", True), p("y1", "number", "起点 y", True),
       p("x2", "number", "终点 x（英寸）", True), p("y2", "number", "终点 y", True),
       p("color", "string", "颜色", default="#888888"),
       p("width", "number", "线宽（磅）", default=1.5),
       p("dash", "string", "线型", enum=["solid", "dash", "dash_dot", "round_dot"], default="solid"),
       p("end_arrow", "string", "终点箭头", enum=["none", "triangle", "open", "stealth"], default="triangle"),
       p("begin_shape", "integer", "起点吸附的形状 id"),
       p("end_shape", "integer", "终点吸附的形状 id")])
def t_add_connector(ctx: Ctx, slide: int, x1: float, y1: float, x2: float, y2: float,
                    kind: str = "elbow", color: str = "#888888", width: float = 1.5,
                    dash: str = "solid", end_arrow: str = "triangle",
                    begin_shape: int | None = None, end_shape: int | None = None) -> dict[str, Any]:
    ctx.require("connector")
    s = ctx.slide(slide)
    shp = s.Shapes.AddConnector({"straight": 1, "elbow": 2, "curve": 3}.get(str(kind), 2),
                                float(x1) * 72, float(y1) * 72, float(x2) * 72, float(y2) * 72)
    _apply_line(shp, {"color": color, "width": width, "dash": dash, "end_arrow": end_arrow})
    attached = []
    for ref, attr in ((begin_shape, "BeginConnect"), (end_shape, "EndConnect")):
        if ref is None:
            continue
        try:
            target = ctx.shape(s, int(ref))
            getattr(shp.ConnectorFormat, attr)(target, 1)
            attached.append(int(ref))
        except Exception:  # noqa: BLE001 - 吸附失败不影响连线本身
            pass
    return {"ok": True, "slide": int(slide), "shape_id": int(shp.Id),
            "kind": kind, "attached": attached}


@tool("crop_picture", "裁剪图片（按比例裁掉四边），用于把图片塞进固定版式。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "图片形状 id", True),
       p("left", "number", "左侧裁掉比例 0-1", default=0.0),
       p("right", "number", "右侧裁掉比例 0-1", default=0.0),
       p("top", "number", "上方裁掉比例 0-1", default=0.0),
       p("bottom", "number", "下方裁掉比例 0-1", default=0.0)])
def t_crop_picture(ctx: Ctx, slide: int, shape_id: int, left: float = 0.0, right: float = 0.0,
                   top: float = 0.0, bottom: float = 0.0) -> dict[str, Any]:
    ctx.require("crop")
    sh = ctx.shape(ctx.slide(slide), shape_id)
    pf = sh.PictureFormat
    pf.CropLeft = float(left)
    pf.CropRight = float(right)
    pf.CropTop = float(top)
    pf.CropBottom = float(bottom)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "crop": {"left": left, "right": right, "top": top, "bottom": bottom}}


@tool("set_table_layout", "设置表格行高与列宽（磅）。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "表格 id", True),
       p("row_heights", "array", "每行高度（磅）"),
       p("col_widths", "array", "每列宽度（磅）")])
def t_set_table_layout(ctx: Ctx, slide: int, shape_id: int,
                       row_heights: list[float] | None = None,
                       col_widths: list[float] | None = None) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    table = sh.Table
    if row_heights:
        for i, h in enumerate(row_heights, start=1):
            if i <= table.Rows.Count:
                table.Rows(i).Height = float(h)
    if col_widths:
        for j, w in enumerate(col_widths, start=1):
            if j <= table.Columns.Count:
                table.Columns(j).Width = float(w)
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "rows": int(table.Rows.Count), "cols": int(table.Columns.Count)}


# ================================================================ 导出
@tool("export_pdf", "把当前演示文稿导出为 PDF（不影响正在编辑的文件）。",
      [p("path", "string", "输出 PDF 路径；不传则放到临时目录")])
def t_export_pdf(ctx: Ctx, path: str | None = None) -> dict[str, Any]:
    ctx.require("pdf")
    import uuid
    pres = ctx.pres()
    app = ctx.ppt.app
    out = path or os.path.join(TMP, f"export-{uuid.uuid4().hex[:6]}.pdf")
    tmp = os.path.join(TMP, f"snap-{uuid.uuid4().hex[:6]}.pptx")
    pres.SaveCopyAs(tmp, 24)          # 先快照，避免 SaveAs 改掉用户当前文件
    copy = None
    try:
        copy = app.Presentations.Open(tmp, ReadOnly=-1, WithWindow=0)
        copy.SaveAs(out, 32)          # ppSaveAsPDF
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"导出 PDF 失败：{exc}") from None
    finally:
        if copy is not None:
            try:
                copy.Close()
            except Exception:  # noqa: BLE001
                pass
        for f in (tmp, tmp + ".pdf"):
            try:
                os.remove(f)
            except OSError:
                pass
    return {"ok": True, "path": out, "bytes": os.path.getsize(out) if os.path.exists(out) else 0}


@tool("save_as", "另存为（会切换当前编辑的文件）。",
      [p("path", "string", "目标文件绝对路径", True),
       p("format", "string", "格式", enum=["pptx", "ppt", "potx", "pdf"], default="pptx")])
def t_save_as(ctx: Ctx, path: str, format: str = "pptx") -> dict[str, Any]:
    pres = ctx.pres()
    fmt = {"pptx": 24, "ppt": 1, "potx": 26, "pdf": 32}.get(str(format), 24)
    out = os.path.abspath(path)
    pres.SaveAs(out, fmt)
    return {"ok": True, "path": out, "format": format}


# ================================================================ 图表编辑
def _col_letter(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _chart_write(chart: Any, categories: list[Any], series: list[dict[str, Any]]) -> None:
    """重写图表数据。

    踩过的坑（都验证过）：
    · 必须先 Activate 再取 Workbook，否则 Excel 对象失效；
    · 用 Range.ClearContents 而不是 Cells.Clear（后者会把图表缓存扔掉）；
    · SetSourceData 必须传**字符串**地址，传 Range 对象会跨进程封送失败、甚至搞崩 Excel；
    · 必须以 Close(SaveChanges=True) 结束，否则改动不会写回嵌入数据。
    """
    cd = chart.ChartData
    cd.Activate()
    time.sleep(0.6)                     # 等 Excel 进程起来
    wb = cd.Workbook
    ws = wb.Worksheets(1)
    sheet = str(ws.Name)
    ws.Range("A1:Z100").ClearContents()
    for i, cat in enumerate(categories, start=2):
        ws.Cells(i, 1).Value = str(cat)
    for k, ser in enumerate(series, start=2):
        ws.Cells(1, k).Value = str(ser.get("name", f"系列{k - 1}"))
        for i, val in enumerate(ser.get("values", []), start=2):
            ws.Cells(i, k).Value = float(val)
    last_col = _col_letter(len(series) + 1)
    last_row = len(categories) + 1
    try:
        chart.SetSourceData(f"'{sheet}'!$A$1:${last_col}${last_row}")
    except Exception:  # noqa: BLE001 - 源区域设不上也不影响已写入的数据
        pass
    wb.Close(SaveChanges=True)


@tool("update_chart_data", "改写已有图表的数据（分类与系列），自动重设数据源。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "图表 id", True),
       p("categories", "array", "分类轴标签", True),
       p("series", "array", "系列：[{name, values:[...]}]", True)])
def t_update_chart_data(ctx: Ctx, slide: int, shape_id: int, categories: list[Any],
                        series: list[dict[str, Any]]) -> dict[str, Any]:
    sh = ctx.shape(ctx.slide(slide), shape_id)
    chart = sh.Chart
    try:
        _chart_write(chart, categories, series)
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"写图表数据失败（需要本机安装 Excel）：{exc}") from None
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "categories": len(categories), "series": len(series)}


@tool("set_chart_style",
      "调整图表外观：类型、图例位置、标题、数据标签、系列配色、系列名。",
      [p("slide", "integer", "页码", True), p("shape_id", "integer", "图表 id", True),
       p("chart_type", "string", "图表类型", enum=list(XL_CHART_TYPES)),
       p("legend", "string", "图例位置", enum=["none", "bottom", "top", "left", "right", "corner"]),
       p("title", "string", "图表标题；传空字符串则去掉标题"),
       p("data_labels", "boolean", "显示数据标签"),
       p("colors", "array", "每个系列的颜色 #RRGGBB，按顺序"),
       p("series_names", "array", "重命名系列"),
       p("font_size", "number", "图表内文字字号")])
def t_set_chart_style(ctx: Ctx, slide: int, shape_id: int, chart_type: str | None = None,
                      legend: str | None = None, title: str | None = None,
                      data_labels: bool | None = None, colors_: list[str] | None = None,
                      series_names: list[str] | None = None, font_size: float | None = None,
                      **kw: Any) -> dict[str, Any]:
    colors_list = colors_ or kw.get("colors")
    sh = ctx.shape(ctx.slide(slide), shape_id)
    chart = sh.Chart
    if chart_type:
        chart.ChartType = XL_CHART_TYPES.get(str(chart_type), 51)
    if legend is not None:
        if legend == "none":
            chart.HasLegend = 0
        else:
            chart.HasLegend = -1
            chart.Legend.Position = {"bottom": -4107, "top": -4160, "left": -4131,
                                     "right": -4152, "corner": 2}.get(str(legend), -4107)
    if title is not None:
        if title == "":
            chart.HasTitle = 0
        else:
            chart.HasTitle = -1
            chart.ChartTitle.Text = str(title)
    if data_labels is not None:
        for i in range(1, chart.SeriesCollection().Count + 1):
            chart.SeriesCollection(i).HasDataLabels = -1 if data_labels else 0
    if series_names:
        for i, name in enumerate(series_names, start=1):
            if i <= chart.SeriesCollection().Count:
                chart.SeriesCollection(i).Name = str(name)
    if colors_list:
        for i, color in enumerate(colors_list, start=1):
            if i <= chart.SeriesCollection().Count:
                ser = chart.SeriesCollection(i)
                ser.Format.Fill.Solid()
                ser.Format.Fill.ForeColor.RGB = colors.bgr(color)
                try:
                    ser.Format.Line.ForeColor.RGB = colors.bgr(color)
                except Exception:  # noqa: BLE001
                    pass
    if font_size:
        try:
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Size = float(font_size)
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, "slide": int(slide), "shape_id": int(shape_id),
            "series": int(chart.SeriesCollection().Count)}


# ================================================================ 占位符语义填充
PH_TYPES = {1: "title", 2: "body", 3: "center_title", 4: "subtitle", 5: "vertical_title",
            6: "vertical_body", 7: "object", 8: "chart", 9: "bitmap", 10: "media_clip"}


@tool("list_placeholders", "列出某页的占位符（类型+文字）。往模板里填内容前先看它。",
      [p("slide", "integer", "页码", True)])
def t_list_placeholders(ctx: Ctx, slide: int) -> dict[str, Any]:
    s = ctx.slide(slide)
    out = []
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        try:
            code = int(sh.PlaceholderFormat.Type)
        except Exception:  # noqa: BLE001
            continue
        out.append({"shape_index": i, "shape_id": int(sh.Id), "name": str(sh.Name),
                    "type": PH_TYPES.get(code, str(code)), "type_code": code,
                    "text": _text_of(sh, 120)})
    return {"ok": True, "slide": int(slide), "count": len(out), "placeholders": out}


@tool("fill_placeholder",
      "往占位符里填文字（标题/正文等），保留占位符原有字体与位置。这是套模板的正确姿势。",
      [p("slide", "integer", "页码", True),
       p("text", "string", "要填的文字，\\n 分段", True),
       p("type", "string", "占位符类型", enum=list(PH_TYPES.values())),
       p("shape_index", "integer", "占位符在 Shapes 里的序号（优先于 type）"),
       p("font_size", "number", "字号（磅）"), p("color", "string", "文字颜色"),
       p("bold", "boolean", "加粗")])
def t_fill_placeholder(ctx: Ctx, slide: int, text: str, type: str | None = None,
                       shape_index: int | None = None, font_size: float | None = None,
                       color: str | None = None, bold: bool | None = None) -> dict[str, Any]:
    s = ctx.slide(slide)
    target = None
    if shape_index is not None:
        if 1 <= int(shape_index) <= s.Shapes.Count:
            target = s.Shapes(int(shape_index))
    else:
        want = str(type or "body")
        for i in range(1, s.Shapes.Count + 1):
            sh = s.Shapes(i)
            try:
                code = int(sh.PlaceholderFormat.Type)
            except Exception:  # noqa: BLE001
                continue
            if PH_TYPES.get(code) == want:
                target = sh
                break
    if target is None:
        raise ToolError("这一页没有匹配的占位符；先调 list_placeholders，或 add_slide(layout='title_and_content')")
    try:
        target.TextFrame2.AutoSize = 0
    except Exception:  # noqa: BLE001
        pass
    tr = target.TextFrame.TextRange
    tr.Text = str(text)
    _set_font(tr, size=font_size, color=color, bold=bold)
    return {"ok": True, "slide": int(slide), "shape_id": int(target.Id),
            "type": PH_TYPES.get(int(_safe(lambda: target.PlaceholderFormat.Type, 0)), "?")}


# ================================================================ 母版 / 字体 / 快照
@tool("set_master_background", "改母版背景色（影响所有页，慎用；建议先 snapshot）。",
      [p("color", "string", "颜色 #RRGGBB", True),
       p("all_layouts", "boolean", "同时改所有版式背景", default=True)])
def t_set_master_background(ctx: Ctx, color: str, all_layouts: bool = True) -> dict[str, Any]:
    pres = ctx.pres()
    m = pres.SlideMaster
    m.Background.Fill.Solid()
    m.Background.Fill.ForeColor.RGB = colors.bgr(color)
    n = 0
    if all_layouts:
        for i in range(1, m.CustomLayouts.Count + 1):
            try:
                lay = m.CustomLayouts(i)
                lay.Background.Fill.Solid()
                lay.Background.Fill.ForeColor.RGB = colors.bgr(color)
                n += 1
            except Exception:  # noqa: BLE001
                pass
    return {"ok": True, "color": color, "layouts_updated": n}


@tool("replace_fonts", "全册替换字体（含母版与版式），用于套品牌字体。",
      [p("old", "string", "原字体名", True), p("new", "string", "新字体名", True),
       p("scope", "string", "范围", enum=["all", "slides", "master"], default="all")])
def t_replace_fonts(ctx: Ctx, old: str, new: str, scope: str = "all") -> dict[str, Any]:
    pres = ctx.pres()
    old_l, new_l = str(old).lower(), str(new)
    count = 0

    def _walk(shapes: Any) -> None:
        nonlocal count
        for i in range(1, shapes.Count + 1):
            sh = shapes(i)
            try:
                if not sh.HasTextFrame or not sh.TextFrame.HasText:
                    continue
                font = sh.TextFrame.TextRange.Font
                for attr in ("NameFarEast", "NameAscii", "Name"):
                    if str(getattr(font, attr) or "").lower() == old_l:
                        setattr(font, attr, new_l)
                        count += 1
            except Exception:  # noqa: BLE001
                continue

    if scope in ("all", "slides"):
        for i in range(1, pres.Slides.Count + 1):
            _walk(pres.Slides(i).Shapes)
    if scope in ("all", "master"):
        _walk(pres.SlideMaster.Shapes)
        for i in range(1, pres.SlideMaster.CustomLayouts.Count + 1):
            _walk(pres.SlideMaster.CustomLayouts(i).Shapes)
    return {"ok": True, "replaced": count, "old": old, "new": new}


SNAP_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "snapshots")
SNAP_INDEX = os.path.join(SNAP_DIR, "index.json")


def _snap_index() -> list[dict[str, Any]]:
    if os.path.exists(SNAP_INDEX):
        try:
            with open(SNAP_INDEX, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except Exception:  # noqa: BLE001
            return []
    return []


def _snap_save(items: list[dict[str, Any]]) -> None:
    os.makedirs(SNAP_DIR, exist_ok=True)
    with open(SNAP_INDEX, "w", encoding="utf-8") as fh:
        json.dump(items, fh, ensure_ascii=False, indent=2)


@tool("snapshot", "给当前文稿拍快照（存到 snapshots/），大改之前先拍一张。",
      [p("label", "string", "快照说明，如 改母版前", default="manual")])
def t_snapshot(ctx: Ctx, label: str = "manual") -> dict[str, Any]:
    import time as _t
    pres = ctx.pres()
    os.makedirs(SNAP_DIR, exist_ok=True)
    ts = _t.strftime("%Y%m%d-%H%M%S")
    sid = f"{ts}-{abs(hash(label)) % 1000:03d}"
    path = os.path.join(SNAP_DIR, f"{sid}.pptx")
    pres.SaveCopyAs(path, 24)
    items = _snap_index()
    items.insert(0, {"id": sid, "label": str(label), "file": path, "ts": ts,
                     "slides": int(pres.Slides.Count), "source": str(_safe(lambda: pres.Name, ""))})
    _snap_save(items[:60])
    return {"ok": True, "id": sid, "path": path, "slides": int(pres.Slides.Count)}


@tool("list_snapshots", "列出已有快照。", [])
def t_list_snapshots(ctx: Ctx) -> dict[str, Any]:
    items = _snap_index()
    return {"ok": True, "count": len(items),
            "snapshots": [{k: v for k, v in it.items() if k != "file"} for it in items]}


@tool("open_snapshot", "把快照打开成只读窗口做对照，不影响当前文件。",
      [p("id", "string", "快照 id", True)])
def t_open_snapshot(ctx: Ctx, id: str) -> dict[str, Any]:
    import time as _t
    for it in _snap_index():
        if it["id"] == str(id):
            if not os.path.exists(it["file"]):
                raise ToolError("快照文件已丢失")
            orig = ctx.pres()
            ctx.ppt.app.Presentations.Open(os.path.abspath(it["file"]), ReadOnly=-1, WithWindow=-1)
            # 别让新打开的只读窗口抢走 ActivePresentation
            try:
                orig.Windows(1).Activate()
            except Exception:  # noqa: BLE001
                pass
            _t.sleep(0.2)
            return {"ok": True, "id": it["id"], "label": it["label"], "opened_readonly": True}
    raise ToolError(f"找不到快照 {id}")


@tool("restore_snapshot",
      "用快照覆盖当前文稿。**会丢弃当前未保存的修改**；必须由用户明确要求时才 confirm=true。",
      [p("id", "string", "快照 id", True),
       p("confirm", "boolean", "确认执行（丢弃未保存修改）", default=False)])
def t_restore_snapshot(ctx: Ctx, id: str, confirm: bool = False) -> dict[str, Any]:
    item = next((it for it in _snap_index() if it["id"] == str(id)), None)
    if item is None:
        raise ToolError(f"找不到快照 {id}")
    if not confirm:
        return {"ok": False, "error": "回滚会丢弃未保存的修改；确认请再调用一次并传 confirm=true",
                "id": item["id"], "label": item["label"]}
    import shutil
    import uuid
    pres = ctx.pres()
    original = str(_safe(lambda: pres.FullName, ""))
    tmp = os.path.join(TMP, f"restore-{uuid.uuid4().hex[:6]}.pptx")
    shutil.copy2(item["file"], tmp)
    ctx.ppt.app.DisplayAlerts = 1
    pres.Close()
    restored = ctx.ppt.app.Presentations.Open(tmp)
    if original and original.lower().endswith(".pptx") and os.path.isdir(os.path.dirname(original)):
        try:
            restored.SaveAs(original, 24)
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, "id": item["id"], "name": str(restored.Name),
            "slides": int(restored.Slides.Count)}


# ================================================================ 放映 / 媒体
@tool("start_slideshow", "从指定页开始放映。",
      [p("from_slide", "integer", "起始页", default=1),
       p("fullscreen", "boolean", "全屏放映", default=True)])
def t_start_slideshow(ctx: Ctx, from_slide: int = 1, fullscreen: bool = True) -> dict[str, Any]:
    pres = ctx.pres()
    st = pres.SlideShowSettings
    st.StartingSlide = int(from_slide)
    st.ShowType = 1 if fullscreen else 2  # 1=speaker 2=window
    st.Run()
    app = ctx.ppt.app
    ready = 0
    for _ in range(30):  # 放映窗口是异步起来的
        ready = int(_safe(lambda: app.SlideShowWindows.Count, 0))
        if ready > 0:
            break
        time.sleep(0.1)
    result: dict[str, Any] = {"ok": True, "from_slide": int(from_slide), "windows": ready}
    if ready == 0:
        result["warning"] = ("放映未真正起来：当前会话可能不是交互式桌面。"
                             "在用户自己的桌面会话里调用通常正常。")
    return result


@tool("goto_show_slide", "放映中跳页。", [p("slide", "integer", "目标页", True)])
def t_goto_show_slide(ctx: Ctx, slide: int) -> dict[str, Any]:
    app = ctx.ppt.app
    for _ in range(20):
        try:
            if app.SlideShowWindows.Count > 0:
                break
        except Exception:  # noqa: BLE001
            pass
        time.sleep(0.1)
    if _safe(lambda: app.SlideShowWindows.Count, 0) == 0:
        raise ToolError("当前不在放映状态")
    app.SlideShowWindows(1).View.GotoSlide(int(slide))
    return {"ok": True, "slide": int(slide)}


@tool("end_slideshow", "结束放映。", [])
def t_end_slideshow(ctx: Ctx) -> dict[str, Any]:
    app = ctx.ppt.app
    if app.SlideShowWindows.Count == 0:
        return {"ok": True, "note": "本来就没在放映"}
    app.SlideShowWindows(1).View.Exit()
    return {"ok": True}


@tool("add_media", "插入视频/音频，可设置自动播放与循环。",
      [p("slide", "integer", "页码", True), p("path", "string", "媒体文件绝对路径", True),
       p("left", "number", "左边距（英寸）", default=3.0),
       p("top", "number", "上边距（英寸）", default=2.0),
       p("width", "number", "宽度（英寸）", default=7.0),
       p("height", "number", "高度（英寸）", default=4.0),
       p("autoplay", "boolean", "进入页面自动播放", default=True),
       p("loop", "boolean", "循环播放", default=False)])
def t_add_media(ctx: Ctx, slide: int, path: str, left: float = 3.0, top: float = 2.0,
                width: float = 7.0, height: float = 4.0, autoplay: bool = True,
                loop: bool = False) -> dict[str, Any]:
    ctx.require("media")
    if not os.path.exists(path):
        raise ToolError(f"媒体文件不存在：{path}")
    s = ctx.slide(slide)
    shp = s.Shapes.AddMediaObject2(os.path.abspath(path), 0, -1,
                                   float(left) * 72, float(top) * 72,
                                   float(width) * 72, float(height) * 72)
    try:
        ps = shp.AnimationSettings.PlaySettings
        ps.PlayOnEntry = -1 if autoplay else 0
        ps.LoopUntilStopped = -1 if loop else 0
    except Exception:  # noqa: BLE001
        pass
    return {"ok": True, "slide": int(slide), "shape_id": int(shp.Id)}


# ================================================================ 逆向版式 / 外部能力
@tool("extract_style",
      "从一份参考 PPT 提取配色、字体、字号层级、页边距，生成新风格；之后可用 apply_style_slide 直接套它。",
      [p("path", "string", "参考 PPT/模板的绝对路径", True),
       p("name", "string", "风格显示名")])
def t_extract_style(ctx: Ctx, path: str, name: str | None = None) -> dict[str, Any]:
    from . import extract

    if not os.path.exists(path):
        raise ToolError(f"参考文件不存在：{path}")
    orig = ctx.pres()
    try:
        info = extract.extract_style(ctx.ppt, path, name)
    except Exception as exc:  # noqa: BLE001
        raise ToolError(f"提取失败：{exc}") from None
    finally:
        try:
            orig.Windows(1).Activate()
        except Exception:  # noqa: BLE001
            pass
    return {"ok": True, **info}


@tool("web_search", "联网搜索（需要在 config.json 配 search.provider）。返回标题/链接/摘要。",
      [p("query", "string", "搜索词", True), p("count", "integer", "条数", default=5)])
def t_web_search(ctx: Ctx, query: str, count: int = 5) -> dict[str, Any]:
    from . import integrations

    try:
        result = integrations.web_search(str(query), int(count))
    except integrations.IntegrationError as exc:
        raise ToolError(str(exc)) from None
    return {"ok": True, **result}


@tool("generate_image",
      "AI 生图（需在 config.json 配 image.provider）。出图后可直接插进某页。",
      [p("prompt", "string", "画面描述", True),
       p("width", "integer", "宽（像素）", default=1280),
       p("height", "integer", "高（像素）", default=720),
       p("insert_slide", "integer", "要插入的页码；不传只出图"),
       p("left", "number", "插入位置左（英寸）", default=1.0),
       p("top", "number", "插入位置上（英寸）", default=1.8),
       p("size", "number", "插入宽度（英寸）", default=8.0)])
def t_generate_image(ctx: Ctx, prompt: str, width: int = 1280, height: int = 720,
                     insert_slide: int | None = None, left: float = 1.0, top: float = 1.8,
                     size: float = 8.0) -> dict[str, Any]:
    from . import integrations

    try:
        result = integrations.generate_image(str(prompt), int(width), int(height))
    except integrations.IntegrationError as exc:
        raise ToolError(str(exc)) from None
    out: dict[str, Any] = {"ok": True, **result}
    if insert_slide:
        s = ctx.slide(int(insert_slide))
        h = float(size) * float(height) / max(1, float(width))
        shp = s.Shapes.AddPicture(result["path"], 0, -1, float(left) * 72, float(top) * 72,
                                  float(size) * 72, h * 72)
        out.update({"slide": int(insert_slide), "shape_id": int(shp.Id)})
    return out


# ================================================================ 调度
def schema_text() -> str:
    """给系统提示用的紧凑工具清单。"""
    lines = []
    for t in TOOLS.values():
        req = ", ".join(t["parameters"].get("required", []))
        lines.append(f"- {t['name']}({req}): {t['description']}")
    return "\n".join(lines)


def run_tool(ctx: Ctx, name: str, args: dict[str, Any]) -> dict[str, Any]:
    if name not in TOOLS:
        return {"ok": False, "error": f"未知工具 {name}"}
    try:
        result = ctx.ppt.run(lambda: TOOLS[name]["handler"](ctx, **args))
        return result if isinstance(result, dict) else {"ok": True, "result": result}
    except (ToolError, ComError) as exc:
        msg = str(exc)
        if any(tag in msg for tag in ("0x800706BA", "0x800706BE", "0x80010108", "RPC")):
            msg += "（PowerPoint 连接已断开：点侧边栏右上角『重连』，或重新打开 PowerPoint）"
        return {"ok": False, "error": msg}
    except TypeError as exc:
        return {"ok": False, "error": f"参数不对：{exc}"}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
