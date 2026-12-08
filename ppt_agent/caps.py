"""版本能力探测。

PowerPoint 的 COM 接口按版本差异很大：TextFrame2/节/效果是 2010+，
原生图表 AddChart2 是 2013+，SmartArt 是 2007+，WPS 只实现了一个子集。
所以不猜版本号，而是启动时探一次、之后按功能开关降级。
"""
from __future__ import annotations

from typing import Any

# 功能 -> 需要的最低主版本号（14=2010, 15=2013, 16=2016+）
MIN_MAJOR = {
    "textframe2": 14,
    "sections": 14,
    "effects": 14,
    "media": 14,
    "omml": 14,
    "chart_native": 15,
    "smartart": 12,
    "layouts": 12,
    "layout_assign": 12,
    "connector": 12,
    "crop": 12,
    "pdf": 12,
}

EDITIONS = {12: "2007", 14: "2010", 15: "2013", 16: "2016 / 2019 / 365"}


class Capabilities:
    def __init__(self, ppt: Any) -> None:
        self.ppt = ppt
        self._info: dict[str, Any] | None = None
        self._learned: dict[str, bool] = {}

    def get(self) -> dict[str, Any]:
        if self._info is not None:
            return self._info
        import threading

        # 工具 handler 本身就跑在 COM 工作线程里，此时再 ppt.run 会自锁
        if threading.current_thread() is getattr(self.ppt, "_thread", None):
            self._info = self._probe()
        else:
            self._info = self.ppt.run(self._probe)
        return self._info

    def _probe(self) -> dict[str, Any]:
        app = self.ppt.app
        version = str(getattr(app, "Version", "0"))
        try:
            major = int(version.split(".")[0])
        except (ValueError, IndexError):
            major = 0
        name = str(getattr(app, "Name", ""))
        is_wps = "wps" in name.lower()
        has_smartart = hasattr(app, "SmartArtLayouts")
        features = {key: (major >= need) for key, need in MIN_MAJOR.items()}
        if is_wps:  # WPS 对 TextFrame2 / 原生图表支持不稳，先当作缺失
            features["textframe2"] = False
            features["chart_native"] = False
            features["sections"] = False
        if not has_smartart:
            features["smartart"] = False
        return {
            "app_name": name,
            "version": version,
            "major": major,
            "edition": EDITIONS.get(major, "unknown"),
            "is_wps": is_wps,
            "features": features,
            "notes": [
                "features 按版本号推断；实际调用失败时会在 learned 里记录真实结果",
            ],
        }

    def supports(self, feature: str) -> bool:
        if feature in self._learned:
            return self._learned[feature]
        info = self.get()
        return bool(info["features"].get(feature, False))

    def learn(self, feature: str, ok: bool) -> None:
        self._learned[feature] = ok

    def summary(self) -> dict[str, Any]:
        info = dict(self.get())
        info["learned"] = dict(self._learned)
        info["missing"] = [k for k, v in info["features"].items() if not v]
        return info


_CAPS: dict[int, Capabilities] = {}


def caps_for(ppt: Any) -> Capabilities:
    key = id(ppt)
    if key not in _CAPS:
        _CAPS[key] = Capabilities(ppt)
    return _CAPS[key]
