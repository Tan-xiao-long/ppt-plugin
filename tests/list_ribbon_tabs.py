"""用 UI Automation 列出 PowerPoint 功能区上的标签页名称。"""
import win32gui

from pywinauto import Desktop  # noqa: F401  (若未安装会报错，我们做兜底)


def main() -> None:
    hwnd = None

    def cb(h, _):
        nonlocal hwnd
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == "PPTFrameClass":
            hwnd = h

    win32gui.EnumWindows(cb, None)
    if not hwnd:
        print("找不到 PowerPoint 窗口")
        return
    print("window:", hwnd, win32gui.GetWindowText(hwnd))

    import uiautomation as auto

    win = auto.ControlFromHandle(hwnd)
    tabs = []
    for ctrl in win.GetChildren():
        pass
    # 直接在整棵树里找 TabItem
    stack = [win]
    seen = 0
    while stack and seen < 4000:
        node = stack.pop()
        seen += 1
        try:
            if node.ControlTypeName in ("TabItemControl", "TabItem"):
                tabs.append(node.Name)
            stack.extend(node.GetChildren())
        except Exception:
            continue
    print("visited:", seen)
    print("tabs:", tabs)


if __name__ == "__main__":
    main()
