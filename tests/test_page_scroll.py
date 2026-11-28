"""主页面滚动区的回归：滚动条状态被竞态弄错时，滚轮仍必须能滚（C38）。

背景：视口高度与 scrollregion 靠 <Configure> 维护。启动或切页时事件顺序偶尔会
留下「当前页内容 741px、scrollregion 还是 186px、滚动条被 grid_remove 掉」的组合。
旧实现里 `_scroll_page_view` / `_global_mousewheel` 只看滚动条是否显示，于是直接
放行，文件区怎么滚都不动，而且没有任何事件来纠正它。
"""

import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import TRIPLE_LABEL, ShelfAssistant


class PageScrollTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.window = ShelfAssistant(settings_path=Path(self.temp.name) / "settings.json")
        self.addCleanup(self._close)
        # 映射到屏幕外，避免测试时弹窗抢焦点。
        self.window.geometry("916x799+4000+4000")
        self.window.update()
        self.window._show_profile_page(TRIPLE_LABEL)
        self.window.update()

    def _close(self):
        try:
            if self.window.winfo_exists():
                tk.Tk.destroy(self.window)
        except tk.TclError:
            pass

    def _break_scroll_state(self):
        """把画布做成「内容超高但滚动范围/滚动条停在初始值」的坏状态。

        刻意不调用 update()：一旦跑事件循环，排队的 <Configure> 会触发
        `_fit_page_viewport()` 把它自动修好，就复现不出「没有新事件来纠正」的现场。
        """
        win = self.window
        win.page_canvas.configure(
            scrollregion=(0, 0, win.page_canvas.winfo_width() or 1, win.page_canvas.winfo_height())
        )
        win.page_scrollbar.grid_remove()
        win.page_canvas.yview_moveto(0)
        self.assertFalse(win.page_scrollbar.winfo_manager(), "前提：滚动条已被移出")

    def test_page_has_overflowing_content_in_triple_page(self):
        win = self.window
        content = win._current_page().winfo_reqheight()
        self.assertGreater(content, win.page_canvas.winfo_height(), "「一键生成」页应当需要滚动")

    def test_wheel_recovers_stale_region_and_hidden_scrollbar(self):
        win = self.window
        self._break_scroll_state()
        before = win.page_canvas.yview()
        event = SimpleNamespace(delta=-120, widget=win.page_canvas, x_root=0, y_root=0)
        self.assertEqual(win._scroll_page_view(event), "break")
        self.assertGreater(win.page_canvas.yview()[0], before[0], "滚轮应当真的滚动内容")
        self.assertTrue(win.page_scrollbar.winfo_manager(), "滚动时应当把滚动条恢复显示")

    def test_global_wheel_scrolls_file_entry_area(self):
        win = self.window
        self._break_scroll_state()
        entry = win._profile_path_entries[TRIPLE_LABEL]["source"]
        before = win.page_canvas.yview()
        # x_root/y_root 故意给屏幕外坐标：winfo_containing 取不到就应回退 event.widget。
        event = SimpleNamespace(delta=-120, widget=entry, x_root=0, y_root=0)
        win._global_mousewheel(event)
        self.assertGreater(win.page_canvas.yview()[0], before[0], "鼠标压输入框时也要能滚")
        self.assertTrue(win.page_scrollbar.winfo_manager())

    def test_wheel_passes_through_when_page_fits(self):
        win = self.window
        win._show_profile_page("商品基础数据")
        win.update()
        self.assertFalse(win.page_scrollbar.winfo_manager(), "单方案页内容不超出，不该有滚动条")
        event = SimpleNamespace(delta=-120, widget=win.page_canvas, x_root=0, y_root=0)
        self.assertIsNone(win._scroll_page_view(event), "不可滚时应放行，不吞事件")

    def test_fit_viewport_keeps_region_in_sync_without_cavity(self):
        win = self.window
        win.page_canvas.configure(scrollregion=(0, 0, 900, 186))
        win.page_scrollbar.grid_remove()
        win._page_cavity = lambda: None  # 模拟窗口太矮、推不出可用高度
        win._fit_page_viewport()
        content = win._current_page().winfo_reqheight()
        region = [int(float(v)) for v in str(win.page_canvas.cget("scrollregion")).split()]
        self.assertEqual(region[3] - region[1], content, "滚动范围必须跟当前页内容一致")
        self.assertTrue(win.page_scrollbar.winfo_manager(), "内容溢出时滚动条要回来")


if __name__ == "__main__":
    unittest.main()
