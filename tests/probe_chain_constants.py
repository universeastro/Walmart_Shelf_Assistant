"""链页常量列（T111 / T114）的观感与几何核对：按钮、两组分区、滚动行程、计数文案。

用法：
    py -3 tests/probe_chain_constants.py        # 打印几何/计数，并截图到 %TEMP%
    .venv/win7-python38/python.exe tests/probe_chain_constants.py   # 只打印（无 PIL 时自动跳过截图）
"""

import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import CHAIN_LABEL, CONSTANTS_WINDOW_SIZE, ShelfAssistant


def offset_in_canvas(widget, canvas):
    """部件底边相对画布可见区顶端的像素距离，用来判断有没有被窗口底边裁掉。"""
    return widget.winfo_rooty() + widget.winfo_height() - canvas.winfo_rooty()


def main():
    temp = tempfile.TemporaryDirectory()
    window = ShelfAssistant(settings_path=Path(temp.name) / "settings.json")
    window.geometry("900x760+60+60")
    window.update()

    window.profile_var.set(CHAIN_LABEL)
    window.update()
    print("活动方案:", window._active_profile_label)
    print("常量列按钮已布局:", bool(window.mainline_constants_view_button.winfo_manager()))
    print("工具条计数:", window.mainline_constants_count_label.cget("text"))

    window.mainline_constants_view_button.invoke()
    window.update()
    canvas = window.chain_constants_canvas
    print("弹窗标题:", window.constants_window.title())
    print("弹窗尺寸:", CONSTANTS_WINDOW_SIZE[CHAIN_LABEL], "实际:",
          window.constants_window.winfo_width(), "x", window.constants_window.winfo_height())
    print("链页面板已显示:", window.chain_constants_panel.winfo_ismapped())
    print("其它面板是否隐藏:",
          not any(panel.winfo_ismapped() for key, panel in window._constants_panels().items()
                  if key != CHAIN_LABEL and panel is not None))
    print("内层需求高度:", window.chain_constants_inner.winfo_reqheight(),
          "画布可见高度:", canvas.winfo_height(),
          "yview:", canvas.yview())
    # 本次的验收点：顶部滚位下第一组整体完整、第二组一条边都不露。
    groups = [child for child in window.chain_constants_inner.winfo_children()
              if isinstance(child, ttk.LabelFrame)]
    print("① 组边框底(相对画布):", offset_in_canvas(groups[0], canvas),
          "② 组边框顶(相对画布):", groups[1].winfo_rooty() - canvas.winfo_rooty(),
          "画布高:", canvas.winfo_height())
    print("第一组最后一行底边:", offset_in_canvas(window.chain_mainline_controls[-1], canvas),
          "完整可见:", offset_in_canvas(window.chain_mainline_controls[-1], canvas) <= canvas.winfo_height(),
          "| 第一组边框完整:", offset_in_canvas(groups[0], canvas) <= canvas.winfo_height(),
          "| 第二组完全不可见:", groups[1].winfo_rooty() - canvas.winfo_rooty() > canvas.winfo_height())
    canvas.yview_moveto(1.0)
    window.update()
    print("滚到底 yview:", canvas.yview(),
          "第二组最后一行底边(相对画布):", offset_in_canvas(window.chain_req04_controls[-1], canvas),
          "完整可见:", offset_in_canvas(window.chain_req04_controls[-1], canvas) <= canvas.winfo_height())
    canvas.yview_moveto(0.0)
    window.update()
    print("两组输入框数:", len(window.chain_mainline_controls), len(window.chain_req04_controls))
    print("分组标题:", [child.cget("text") for child in window.chain_constants_inner.winfo_children()
                    if isinstance(child, ttk.LabelFrame)])

    # 居中核对：外框中心应与主窗口外框中心重合（winfo_x/y 才是外框坐标）。
    def center(widget):
        return (widget.winfo_x() + widget.winfo_width() // 2,
                widget.winfo_y() + widget.winfo_height() // 2)

    delta = (center(window.constants_window)[0] - center(window)[0],
             center(window.constants_window)[1] - center(window)[1])
    print("居中偏差(常数列 - 主窗口):", delta)

    # 链页的值与单方案页共用同一份 StringVar：在链页改，变量与计数应同步。
    window.chain_mainline_controls[0].insert(0, "CoffeeMaker")
    window.chain_req04_controls[0].insert(0, "in")
    window.update()
    mainline_key = list(window._mainline_constant_vars)[0]
    req04_key = list(window._req04_unit_vars)[0]
    print("同步到变量:", window._mainline_constant_vars[mainline_key].get(),
          window._req04_unit_vars[req04_key].get())
    print("计数:", window.chain_constants_count_var.get())

    try:
        from PIL import ImageGrab
    except ImportError:
        print("（未安装 PIL，跳过截图）")
    else:
        out = Path(tempfile.gettempdir())
        window.attributes("-topmost", True)
        # 三张：主窗口工具条、弹窗顶部（第一组）、弹窗滚到底（第二组）。
        for name, target, position in (
            ("chain_page", window, None),
            ("constants_top", window.constants_window, 0.0),
            ("constants_bottom", window.constants_window, 1.0),
        ):
            if position is not None:
                canvas.yview_moveto(position)
            target.attributes("-topmost", True)
            target.lift()
            target.update()
            time.sleep(0.4)
            target.update()
            # 只抓客户区：winfo_rootx/rooty 是客户区左上，winfo_width/height 是客户区
            # 尺寸，与 geometry 同度量，三者自洽。用 winfo_x/y（外框）会把 Windows 的
            # 阴影/边框区一起抓进来，左边混进底下主窗口的画面。
            x, y = target.winfo_rootx(), target.winfo_rooty()
            w, h = target.winfo_width(), target.winfo_height()
            path = out / f"t115_{name}.png"
            ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(path)
            print("saved", path, (w, h))

    window.destroy()
    temp.cleanup()


if __name__ == "__main__":
    main()
