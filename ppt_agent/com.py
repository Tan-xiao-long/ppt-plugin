"""PowerPoint COM 内核。

所有 COM 调用都被封送到同一个 STA 工作线程，避免跨线程 apartment 崩溃；
对 PowerPoint 忙碌时的 RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER 做退避重试。
"""
from __future__ import annotations

import queue
import threading
import time
from concurrent.futures import Future
from typing import Any, Callable

import pythoncom
import pywintypes
from win32com.client import Dispatch

# --- 常用 MsoTriState / 枚举常量（用裸整数，避免 makepy 依赖） ---
MsoTrue = -1
MsoFalse = 0

msoAlignLeft, msoAlignCenter, msoAlignRight = 0, 1, 2
msoAlignTop, msoAlignMiddle, msoAlignBottom = 3, 4, 5
msoDistributeHorizontally, msoDistributeVertically = 0, 1

msoBringToFront, msoSendToBack, msoBringForward, msoSendBackward = 0, 1, 2, 3

msoAnchorTop, msoAnchorMiddle, msoAnchorBottom = 1, 3, 4
msoAutoSizeNone, msoAutoSizeShapeToFitText, msoAutoSizeTextToFitShape = 0, 1, 2

ppAlignLeft, ppAlignCenter, ppAlignRight, ppAlignJustify, ppAlignDistribute = 1, 2, 3, 4, 5
ppLayoutBlank = 12

msoLineSolid, msoLineSquareDot, msoLineRoundDot = 1, 2, 3
msoLineDash, msoLineDashDot, msoLineDashDotDot = 4, 5, 6
msoLineLongDash, msoLineLongDashDot = 7, 8

msoArrowheadNone, msoArrowheadTriangle, msoArrowheadOpen = 1, 2, 3
msoArrowheadStealth, msoArrowheadDiamond, msoArrowheadOval = 4, 5, 6

msoGradientHorizontal, msoGradientVertical, msoGradientDiagonalUp = 1, 2, 3

XL_CHART_TYPES = {
    "bar_clustered": 57, "bar_stacked": 58, "column_clustered": 51, "column_stacked": 52,
    "line": 4, "line_markers": 65, "pie": 5, "doughnut": -4120, "area": 1,
    "scatter": -4169, "radar": -4151,
}

# PpEntryEffect 只收录确认过的值，其余在运行时用读回校验兜底
TRANSITIONS = {
    "none": 0, "cut": 257, "fade": 1793, "dissolve": 1537,
    "blinds_horizontal": 769, "blinds_vertical": 770,
    "checkerboard_across": 1025, "checkerboard_down": 1026,
    "cover_down": 1281, "cover_left": 1282, "cover_right": 1283, "cover_up": 1284,
    "push_down": 3841, "push_left": 3842, "push_right": 3843, "push_up": 3844,
    "wipe_down": 2561, "wipe_left": 2562, "wipe_right": 2563, "wipe_up": 2564,
    "zoom": 4353, "random": 513,
}

ANIM_EFFECTS = {
    "appear": 1, "fly": 2, "blinds": 3, "box": 4, "checkerboard": 5, "circle": 6,
    "crawl": 7, "diamond": 8, "dissolve": 9, "fade": 10, "flash": 11, "peek": 12,
    "plus": 13, "random_bars": 14, "spiral": 15, "split": 16, "stretch": 17,
    "strips": 18, "swivel": 19, "wedge": 20, "wheel": 21, "wipe": 22, "zoom": 23,
    "bounce": 26, "float": 30, "grow_turn": 31, "zoom_rotate": 33,
}
ANIM_TRIGGERS = {"on_click": 1, "with_previous": 2, "after_previous": 3}

SHAPE_TYPES = {
    "rectangle": 1, "parallelogram": 2, "trapezoid": 3, "diamond": 4, "rounded_rectangle": 5,
    "octagon": 6, "triangle": 7, "right_triangle": 8, "oval": 9, "hexagon": 10,
    "cross": 11, "heart": 21, "right_arrow": 33, "left_arrow": 34, "up_arrow": 35,
    "down_arrow": 36, "left_right_arrow": 37, "up_down_arrow": 38, "pentagon": 51,
    "chevron": 52, "star5": 92, "cloud": 179, "line": 20,
}

# PPT 内部长度单位是磅（1 英寸 = 72 磅）
EMU_PER_PT = 12700
EMU_PER_INCH = 914400

BUSY_ERRORS = {-2147418111, -2147417851}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
# PowerPoint 被关掉/崩溃/重启后，旧代理会一直报这些错，必须重新 Dispatch
DISCONNECTED_ERRORS = {
    -2147023174,  # 0x800706BA RPC_S_SERVER_UNAVAILABLE
    -2147023170,  # 0x800706BE RPC_S_CALL_FAILED
    -2147417848,  # 0x80010108 RPC_E_DISCONNECTED
    -2147417847,  # 0x80010109 RPC_E_SERVER_DIED_DNE
    -2147023178,  # 0x800706B6
}


def _is_busy(exc: Exception) -> bool:
    if isinstance(exc, pywintypes.com_error):
        code = exc.args[0]
        # 低 16 位为错误码，高位是 severity/facility
        return (code & 0xFFFFFFFF) in {e & 0xFFFFFFFF for e in BUSY_ERRORS}
    return False


def _is_disconnected(exc: Exception) -> bool:
    if isinstance(exc, pywintypes.com_error):
        return (exc.args[0] & 0xFFFFFFFF) in {e & 0xFFFFFFFF for e in DISCONNECTED_ERRORS}
    return False


class ComError(RuntimeError):
    pass


class PowerPoint:
    """串行化的 PowerPoint 会话。"""

    def __init__(self, visible: bool = True) -> None:
        self._q: queue.Queue = queue.Queue()
        self._thread = threading.Thread(target=self._loop, name="ppt-com", daemon=True)
        self._thread.start()
        self.visible = visible
        self.app: Any = None
        try:
            self.run(self._connect)
        except Exception:  # noqa: BLE001 - PowerPoint 没装/没起来时不要炸掉整个服务
            self.app = None

    # ---------- 基础设施 ----------
    def _loop(self) -> None:
        pythoncom.CoInitialize()
        while True:
            item = self._q.get()
            if item is None:
                break
            fn, args, kwargs, fut, allow_reconnect = item
            try:
                if not fut.set_running_or_notify_cancel():
                    continue
                fut.set_result(self._exec(fn, args, kwargs, allow_reconnect))
            except BaseException as exc:  # noqa: BLE001 - 需要把异常带回调用线程
                fut.set_exception(exc)

    def _exec(self, fn: Callable[..., Any], args: tuple, kwargs: dict,
              allow_reconnect: bool = True) -> Any:
        """执行前确认连接；遇到「进程没了」类错误自动重连并重试一次。"""
        if self.app is None:
            if not allow_reconnect:
                raise ComError("PowerPoint 未连接")
            self._reconnect()
        try:
            return fn(*args, **kwargs)
        except pywintypes.com_error as exc:
            if not allow_reconnect or not _is_disconnected(exc):
                raise
            self._reconnect()
            return fn(*args, **kwargs)

    def run(self, fn: Callable[..., Any], *args: Any, timeout: float = 120,
            reconnect: bool = True, **kwargs: Any) -> Any:
        """在 STA 线程执行 fn 并返回结果。"""
        fut: Future = Future()
        self._q.put((fn, args, kwargs, fut, reconnect))
        try:
            return fut.result(timeout=timeout)
        except pywintypes.com_error as exc:
            raise ComError(_describe(exc)) from None

    def retry(self, fn: Callable[[], Any], attempts: int = 12, delay: float = 0.25) -> Any:
        """对「PowerPoint 正忙」类错误退避重试。"""
        last: Exception | None = None
        for i in range(attempts):
            try:
                return fn()
            except pywintypes.com_error as exc:
                last = exc
                if not _is_busy(exc):
                    raise
                time.sleep(min(delay * (1.4 ** i), 2.0))
        raise ComError(f"PowerPoint 持续忙碌: {_describe(last)}")

    def _connect(self) -> None:
        try:
            self.app = Dispatch("PowerPoint.Application")
        except pywintypes.com_error as exc:
            raise ComError(f"无法启动 PowerPoint: {_describe(exc)}") from None
        try:
            self.app.Visible = True  # PowerPoint 不允许隐藏主窗口
        except pywintypes.com_error:
            pass
        self.app.DisplayAlerts = 1  # ppAlertsNone

    def _reconnect(self) -> None:
        """丢掉旧代理重新连；PowerPoint 没在运行时会顺带把它拉起来。"""
        self.app = None
        self._connect()

    def ping(self) -> dict[str, Any]:
        """健康检查：确认当前是否真的连着一个活着的 PowerPoint。"""
        def _p() -> dict[str, Any]:
            try:
                version = str(self.app.Version)
                name = ""
                try:
                    name = str(self.app.ActivePresentation.Name)
                except pywintypes.com_error:
                    name = ""
                return {"connected": True, "version": version, "presentation": name}
            except pywintypes.com_error as exc:
                return {"connected": False, "error": _describe(exc)}
        try:
            return self.run(_p, timeout=30, reconnect=False)
        except Exception as exc:  # noqa: BLE001
            return {"connected": False, "error": _describe(exc)}

    def reconnect(self) -> dict[str, Any]:
        def _r() -> dict[str, Any]:
            self._reconnect()
            return {"connected": True, "version": str(self.app.Version)}
        return self.run(_r, timeout=60)

    # ---------- 演示文稿 ----------
    def presentation(self, create_if_missing: bool = True) -> Any:
        def _get() -> Any:
            try:
                return self.app.ActivePresentation
            except pywintypes.com_error:
                if not create_if_missing:
                    raise ComError("当前没有打开的演示文稿")
                return self.app.Presentations.Add()
        return self.retry(_get)

    def find_slide(self, presentation: Any, index: int) -> Any:
        count = presentation.Slides.Count
        if index < 1 or index > count:
            raise ComError(f"幻灯片索引 {index} 超出范围（共 {count} 页）")
        return presentation.Slides(index)

    def find_shape(self, slide: Any, ref: Any) -> Any:
        """按 shape id(int)、名称(str) 或 'id:12' 定位形状。"""
        shapes = slide.Shapes
        if isinstance(ref, int) or (isinstance(ref, str) and ref.isdigit()):
            sid = int(ref)
            for i in range(1, shapes.Count + 1):
                if shapes(i).Id == sid:
                    return shapes(i)
            raise ComError(f"第 {slide.SlideIndex} 页找不到 id={sid} 的形状")
        name = str(ref)
        for i in range(1, shapes.Count + 1):
            if shapes(i).Name == name:
                return shapes(i)
        raise ComError(f"第 {slide.SlideIndex} 页找不到名称 {name} 的形状")

    # ---------- 单位换算 ----------
    @staticmethod
    def inches(value: float) -> float:
        return value * 72.0

    @staticmethod
    def cm(value: float) -> float:
        return value * 72.0 / 2.54


def _describe(exc: Exception | None) -> str:
    if exc is None:
        return "unknown"
    if isinstance(exc, pywintypes.com_error):
        code, text = exc.args[0], exc.args[2]
        return f"{text or 'COM 错误'} (0x{code & 0xFFFFFFFF:08X})"
    return str(exc)
