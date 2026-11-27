"""处理记录与常量列两个独立浮窗的行为契约。

背景：以前「尚无处理结果」日志区和常量列都嵌在主窗口里，靠折叠/换视图腾空间。
现在两者都改成独立 Toplevel：默认收起、点按钮弹出、再点或 × 收起，
收起时既不占主窗口高度，也不丢失内容（日志 Text 和常量输入框始终存在）。
"""

import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import FLOAT_WINDOW_MIN_TOP, LOG_WINDOW_HEIGHT, ShelfAssistant

CONSTANTS_PROFILES = {
    # 上架全流程复用两组常量（商品基础数据 + 上传价格数据），面板是独立的合并页版本。
    "上架全流程": "chain_constants_panel",
    "商品基础数据": "mainline_constants_panel",
    "上传价格数据": "req04_constants_panel",
    "物流数据": "req05_panel",
}
PLAIN_PROFILES = ("自定义SKU", "获取价格数据")


class DetailWindowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.window = ShelfAssistant(settings_path=Path(self.temp.name) / "settings.json")
        self.addCleanup(self._close_window)
        self.window.geometry("880x680+4000+4000")
        self.window.update()
        # C19 起默认页是第一项「上架全流程」；本文件测的是单方案页的常量列与
        # 处理记录浮窗语义，先回到「商品基础数据」（链页那套两组常量列由
        # test_chain_flow 专项覆盖，这里只顺带确认它同样走浮窗）。
        self.window.profile_var.set("商品基础数据")
        self.window.update()

    def _close_window(self):
        try:
            exists = self.window.winfo_exists()
        except tk.TclError:
            return
        if exists:
            tk.Tk.destroy(self.window)

    # ---- 默认状态 ---------------------------------------------------------

    def test_windows_start_hidden_and_log_is_not_in_the_main_window(self):
        self.assertIsInstance(self.window.log_window, tk.Toplevel)
        self.assertIsInstance(self.window.constants_window, tk.Toplevel)
        self.assertFalse(self.window.log_window.is_open())
        self.assertFalse(self.window.constants_window.is_open())

        # 主窗口里已经没有任何日志区：所有 Text 都不在 outer 的子树里
        self.assertFalse(hasattr(self.window, "log_frame"))
        self.assertTrue(str(self.window.log).startswith(str(self.window.log_window)))
        self.assertTrue(self.window.mainline_log_view_button.winfo_viewable())
        self.assertIn("处理记录", self.window.summary_var.get())

    # ---- 开合 -------------------------------------------------------------

    def test_same_button_opens_and_collapses_without_losing_content(self):
        button = self.window.mainline_log_view_button
        self.window._write_log("隐藏时写入的内容")

        button.invoke()
        self.window.update()
        self.assertTrue(self.window.log_window.is_open())
        self.assertGreater(self.window.log.winfo_height(), 40)
        self.assertIn("隐藏时写入的内容", self.window.log.get("1.0", "end"))

        button.invoke()
        self.window.update()
        self.assertFalse(self.window.log_window.is_open())
        self.assertEqual(self.window.log_window.winfo_exists(), 1, "收起只是 withdraw，不能销毁")

        # 收着也照常写日志，重新打开内容还在
        self.window._write_log("收起后追加的一行")
        button.invoke()
        self.window.update()
        content = self.window.log.get("1.0", "end")
        self.assertIn("隐藏时写入的内容", content)
        self.assertIn("收起后追加的一行", content)

    def test_escape_and_close_button_only_hide_the_window(self):
        self.window.profile_var.set("商品基础数据")
        self.window.update()
        for window in (self.window.log_window, self.window.constants_window):
            with self.subTest(window=window.title()):
                window.show()
                self.window.update()
                self.assertTrue(window.is_open())
                window.event_generate("<Escape>")
                self.window.update()
                self.assertFalse(window.is_open())
                self.assertEqual(window.winfo_exists(), 1, "Esc 只收起，不销毁")

                window.show()
                self.window.update()
                self.assertTrue(window.is_open())
                close_command = window.protocol("WM_DELETE_WINDOW")
                self.assertTrue(close_command, "× 应绑定到同一个收起回调")
                window.tk.call(close_command)
                self.window.update()
                self.assertFalse(window.is_open())
                self.assertEqual(window.winfo_exists(), 1, "× 只收起，不销毁")

    def test_clear_button_empties_the_log(self):
        self.window._write_log("待清空的内容")
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.window._clear_log()
        self.window.update()
        self.assertNotIn("待清空的内容", self.window.log.get("1.0", "end"))

    def test_floating_window_does_not_change_main_layout(self):
        self.window.profile_var.set("物流数据")
        self.window.update()
        before = self.window.page_view.winfo_height()
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertEqual(self.window.page_view.winfo_height(), before)
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertEqual(self.window.page_view.winfo_height(), before)

    # ---- 位置与互斥 -------------------------------------------------------

    def _center(self, widget):
        # 用外框坐标：winfo_x/y 与 geometry 同度量，winfo_rootx/rooty 是客户区，
        # 混用会差 8px 边框。
        return (
            widget.winfo_x() + widget.winfo_width() // 2,
            widget.winfo_y() + widget.winfo_height() // 2,
        )

    def test_both_windows_center_on_master(self):
        """两个窗口都相对主窗口居中：客户区中心与主窗口客户区中心重合。"""
        # 定位公式要用真实坐标才有意义，先放到屏幕内（setUp 里为了不打扰桌面放到了屏幕外）。
        self.window.geometry("880x680+120+80")
        self.window.profile_var.set("物流数据")
        self.window.update()
        master_center = self._center(self.window)

        self.window.mainline_log_view_button.invoke()
        self.window.update()
        log_geometry = (
            self.window.log_window.winfo_rootx(), self.window.log_window.winfo_rooty(),
            self.window.log_window.winfo_width(), self.window.log_window.winfo_height(),
        )
        log_center = self._center(self.window.log_window)
        self.assertLessEqual(abs(log_center[0] - master_center[0]), 4, "处理记录应水平居中")
        self.assertLessEqual(abs(log_center[1] - master_center[1]), 4, "处理记录应垂直居中")
        self.assertEqual(log_geometry[2], self.window.winfo_width(), "处理记录窗口应与主窗口同宽")
        self.assertEqual(log_geometry[3], LOG_WINDOW_HEIGHT)
        self.window.mainline_log_view_button.invoke()
        self.window.update()

        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        const_center = self._center(self.window.constants_window)
        self.assertLessEqual(abs(const_center[0] - master_center[0]), 4, "常量列应水平居中")
        self.assertLessEqual(abs(const_center[1] - master_center[1]), 4, "常量列应垂直居中")

    def test_all_constant_windows_share_one_width(self):
        """四种方案的常量列弹窗宽度统一 900（主窗口足够宽时），切换方案不跳宽。"""
        self.window.geometry("1000x700+100+100")
        self.window.update()
        widths = {}
        for label in CONSTANTS_PROFILES:
            self.window.profile_var.set(label)
            self.window.update()
            self.window.mainline_constants_view_button.invoke()
            self.window.update()
            widths[label] = self.window.constants_window.winfo_width()
            self.window.mainline_constants_view_button.invoke()
            self.window.update()
        self.assertEqual(set(widths.values()), {900}, widths)

    def test_constants_window_keeps_center_when_profile_size_changes(self):
        """弹窗开着时切换方案（200 ↔ 486 高），中心点不动、宽度不超主窗口。"""
        self.window.geometry("880x680+120+80")
        self.window.profile_var.set("物流数据")
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        master_center = self._center(self.window)
        small_center = self._center(self.window.constants_window)
        self.assertEqual(self.window.constants_window.winfo_height(), 200)
        self.assertEqual(self.window.constants_window.winfo_width(), 880, "宽度应夹到主窗口宽")

        self.window.profile_var.set("商品基础数据")
        self.window.update()
        big_center = self._center(self.window.constants_window)
        self.assertEqual(self.window.constants_window.winfo_height(), 486)
        self.assertEqual(self.window.constants_window.winfo_width(), 880, "宽度应夹到主窗口宽")
        self.assertLessEqual(abs(big_center[0] - master_center[0]), 4)
        self.assertLessEqual(abs(big_center[1] - master_center[1]), 4)
        self.assertEqual(small_center, master_center, "切换前小窗也应是居中的")

    def test_windows_follow_master_when_it_moves(self):
        """主窗口在屏幕上移动/缩放时，已打开的弹窗跟着走并保持居中（C22）。"""
        self.window.geometry("900x700+120+80")
        self.window.profile_var.set("物流数据")
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        window = self.window.constants_window
        self.assertEqual(self._center(window), self._center(self.window))

        # 只挪位置：弹窗应整体跟着主窗口平移。
        before = (window.winfo_x(), window.winfo_y())
        self.window.geometry("+520+300")
        self.window.update()
        self.window.update_idletasks()
        after = (window.winfo_x(), window.winfo_y())
        self.assertEqual(after[0] - before[0], 400, "水平位移应与主窗口一致")
        self.assertEqual(after[1] - before[1], 220, "垂直位移应与主窗口一致")
        self.assertEqual(self._center(window), self._center(self.window))

        # 改大小：弹窗按新尺寸重新居中，宽度跟着主窗口夹紧。
        self.window.geometry("760x660")
        self.window.update()
        self.window.update_idletasks()
        self.assertEqual(window.winfo_width(), 760)
        self.assertEqual(self._center(window), self._center(self.window))

    def test_short_constant_panels_have_room_for_all_rows(self):
        """200 高的窄窗要放得下两行字段：168 高时第三行输入框会被窗口底边切掉。"""
        self.window.geometry("900x700+120+80")
        self.window.update()
        for label, attribute in (("上传价格数据", "req04_constants_panel"),
                                 ("物流数据", "req05_panel")):
            with self.subTest(profile=label):
                self.window.profile_var.set(label)
                self.window.update()
                self.window.mainline_constants_view_button.invoke()
                self.window.update()
                window = self.window.constants_window
                panel = getattr(self.window, attribute)
                # 客户区高 = 高 - 标题栏(约 31)；再减 body 上下内边距 24 与顶栏 35，
                # 剩下的必须 ≥ 面板需求高，否则最后一行会被裁掉。
                available = window.winfo_height() - 31 - 24 - 35
                self.assertGreaterEqual(available, panel.winfo_reqheight(), label)
                self.window.mainline_constants_view_button.invoke()
                self.window.update()

    def test_constants_window_does_not_leave_the_screen(self):
        """主窗口缩到最小 720×620 且贴屏幕边时，900 宽的弹窗也不能跑到屏幕外。"""
        self.window.geometry("720x620+8+8")
        self.window.profile_var.set("商品基础数据")
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        window = self.window.constants_window
        self.assertLessEqual(window.winfo_width(), 720, "宽度应夹到主窗口宽")
        self.assertGreaterEqual(window.winfo_x(), 0)
        self.assertGreaterEqual(window.winfo_y(), FLOAT_WINDOW_MIN_TOP, "窗口不能被推到屏幕外")
        self.assertLessEqual(
            window.winfo_x() + window.winfo_width(),
            self.window.winfo_screenwidth(),
            "右边缘不能超出屏幕",
        )
        self.assertLessEqual(
            window.winfo_y() + window.winfo_height(),
            self.window.winfo_screenheight(),
            "下边缘不能超出屏幕",
        )

    def test_windows_are_mutually_exclusive(self):
        """同位置必然互相遮挡，因此同一时刻只显示一个。"""
        self.window.profile_var.set("物流数据")
        self.window.update()

        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.log_window.is_open())

        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())
        self.assertFalse(self.window.log_window.is_open(), "打开常量列应收起处理记录")
        self.assertTrue(self.window.req05_panel.winfo_ismapped())

        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.log_window.is_open())
        self.assertFalse(self.window.constants_window.is_open(), "打开处理记录应收起常量列")
        self.assertFalse(self.window.req05_panel.winfo_ismapped())

    def test_dragged_position_resets_to_center_on_reopen(self):
        """C22 取消拖动记忆：拖走后关掉再打开，回到主窗口正中。"""
        self.window.geometry("900x700+120+80")
        self.window.profile_var.set("商品基础数据")
        self.window.update()
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        anchored = (self.window.log_window.winfo_x(), self.window.log_window.winfo_y())
        self.window.log_window.geometry("+160+120")
        self.window.update()
        dragged = (self.window.log_window.winfo_x(), self.window.log_window.winfo_y())
        self.assertNotEqual(dragged, anchored, "拖动应生效")
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertEqual(
            (self.window.log_window.winfo_x(), self.window.log_window.winfo_y()),
            anchored,
            "重开应回到中心，而不是留在拖到的位置",
        )

    # ---- 常量列跟随方案 ---------------------------------------------------

    def test_constants_window_follows_the_selected_profile(self):
        for label, attribute in CONSTANTS_PROFILES.items():
            with self.subTest(profile=label):
                self.window.profile_var.set(label)
                self.window.update()
                self.assertTrue(self.window.mainline_constants_view_button.winfo_manager(), label)
                self.window.mainline_constants_view_button.invoke()
                self.window.update()
                self.assertTrue(self.window.constants_window.is_open())
                panel = getattr(self.window, attribute)
                self.assertTrue(panel.winfo_ismapped(), label)
                for other_label, other_attribute in CONSTANTS_PROFILES.items():
                    if other_label == label:
                        continue
                    self.assertFalse(
                        getattr(self.window, other_attribute).winfo_ismapped(), other_label
                    )
                self.assertIn(label, self.window.constants_window.title())
                self.assertGreater(self.window.mainline_constants_count_label.winfo_viewable(), 0)
                self.window.mainline_constants_view_button.invoke()
                self.window.update()
                self.assertFalse(self.window.constants_window.is_open())

    def test_profiles_without_constants_hide_the_button_and_the_window(self):
        self.window.profile_var.set("商品基础数据")
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())

        for label in PLAIN_PROFILES:
            with self.subTest(profile=label):
                self.window.profile_var.set(label)
                self.window.update()
                self.assertFalse(self.window.mainline_constants_view_button.winfo_manager(), label)
                self.assertFalse(self.window.mainline_constants_count_label.winfo_manager(), label)
                self.assertFalse(self.window.constants_window.is_open(), label)
                # 按钮都藏起来了，直接调内部方法也不能把窗口叫出来
                self.window._toggle_detail("constants")
                self.assertFalse(self.window.constants_window.is_open(), label)

    # ---- 自动弹出 ---------------------------------------------------------

    def test_log_pops_automatically_only_when_something_goes_wrong(self):
        self.assertFalse(self.window.log_window.is_open())
        with patch("app.MessageDialog.showwarning") as warning, patch("app.threading.Thread") as worker, patch.object(
            self.window.progress, "start"
        ):
            self.window.run_mapping()
        warning.assert_called_once()  # 路径没填，校验失败
        worker.assert_not_called()
        self.assertTrue(self.window.log_window.is_open(), "校验失败应自动弹处理记录")
        self.window.log_window.hide()

        # 正常完成不弹
        with patch("app.CompletionDialog"), patch("app.os.startfile", create=True):
            self.window._finish(
                {"success": True, "output": "", "rowsRead": 3, "rowsWritten": 3}, 0
            )
        self.assertFalse(self.window.log_window.is_open(), "正常完成不该弹处理记录")
        self.assertIn("读取 3 行", self.window.summary_var.get())

        # 运行出错弹
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "boom"}, 1)
        self.assertTrue(self.window.log_window.is_open(), "出错应自动弹处理记录")
        self.assertIn("处理失败", self.window.summary_var.get())
        self.assertIn("boom", self.window.log.get("1.0", "end"))

    def test_auto_show_log_closes_the_constants_window(self):
        """自动弹日志同样要遵守互斥，否则两个窗口会叠在同一位置。"""
        self.window.profile_var.set("物流数据")
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())
        with patch("app.MessageDialog.showwarning"):
            self.window.run_mapping()   # 路径为空 → 校验失败 → 自动弹日志
        self.assertTrue(self.window.log_window.is_open())
        self.assertFalse(self.window.constants_window.is_open())

    def test_log_window_stays_usable_while_running(self):
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
                path = Path(self.temp.name) / name
                path.touch()
                variable.set(str(path))
            self.window.output_var.set(str(Path(self.temp.name) / "out.xlsx"))
            self.window.run_mapping()
        worker.return_value.start.assert_called_once()
        self.assertTrue(self.window.running)
        self.assertNotIn("disabled", self.window.mainline_log_view_button.state())
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.log_window.is_open())
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "cleanup"}, 1)


if __name__ == "__main__":
    unittest.main()
