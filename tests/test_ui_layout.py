import base64
import json
import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from tkinter import ttk
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def _fake_popen(stdout, stderr="", returncode=0):
    """仿 _run_subprocess_with_timeout 用到的 Popen 实例：communicate + returncode + poll。"""
    proc = MagicMock()
    proc.communicate.return_value = (stdout, stderr)
    proc.returncode = returncode
    proc.poll.return_value = returncode
    return proc
from app import (
    CHAIN_LABEL,
    COMBO_LABEL,
    COMBO_MEMBERS,
    PROFILE_ORDER,
    SOURCE_LABEL,
    TARGET_LABELS,
    TRIPLE_LABEL,
    OutputModeDialog,
    ShelfAssistant,
)


class UILayoutTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.window = ShelfAssistant(settings_path=Path(self.temp.name) / "settings.json")
        self.addCleanup(self._close_window)
        # Layout checks need a mapped window, but it does not need to interrupt
        # the desktop while the test suite is running.
        self.window.geometry("+4000+4000")
        self.window.update()
        # C19 起默认页是第一项「上架全流程」。本文件按单方案的 A/B/输出语义
        # 编写（source_var 等别名指向「商品基础数据」），先回到该页；
        # 链页与合并页由 test_chain_flow / test_parallel_fill 专项覆盖。
        self.window.profile_var.set("商品基础数据")
        self.window.update()

    def _close_window(self):
        try:
            exists = self.window.winfo_exists()
        except tk.TclError:
            return
        if exists:
            # Test cases deliberately exercise internal close-state guards. Use
            # Tk's implementation here so a failed assertion cannot strand a
            # visible root window by leaving _closing set to True.
            tk.Tk.destroy(self.window)

    def test_controls_fit_at_supported_sizes(self):
        for profile in ("商品基础数据", "自定义SKU", "获取价格数据", "上传价格数据", "物流数据"):
            self.window.profile_var.set(profile)
            for size in ("720x620", "880x680", "1100x800"):
                with self.subTest(profile=profile, size=size):
                    self.window.geometry(size)
                    self.window.update()
                    controls = self.window.file_controls + self.window.row_mode_buttons + [
                        self.window.run_button, self.window.status_label,
                        self.window.summary_label, self.window.log_toolbar]
                    for control in controls:
                        self.assertTrue(control.winfo_viewable())
                        left = control.winfo_rootx() - self.window.winfo_rootx()
                        top = control.winfo_rooty() - self.window.winfo_rooty()
                        self.assertGreaterEqual(left, 0)
                        self.assertGreaterEqual(top, 0)
                        self.assertLessEqual(left + control.winfo_width(), self.window.winfo_width())
                        self.assertLessEqual(top + control.winfo_height(), self.window.winfo_height())
                    # 处理记录已移入弹窗，主窗口只校验页面区与底部工具条都在窗口内。
                    self.assertGreaterEqual(self.window.page_view.winfo_height(), 120)
                    self.assertGreaterEqual(self.window.summary_label.winfo_height(), 10)
                    for button in self.window.row_mode_buttons:
                        self.assertGreaterEqual(button.winfo_width(), button.winfo_reqwidth())

    def _label_texts(self, widget):
        texts = []
        for child in widget.winfo_children():
            if isinstance(child, ttk.Label):
                texts.append(child.cget("text"))
            texts.extend(self._label_texts(child))
        return texts

    def test_every_profile_labels_file_a_as_initial_data(self):
        """七个方案的 A 行都叫「文件 A（初始数据）」，且只由 SOURCE_LABEL 决定。

        改名容易漏页：单方案页、合并页、链页是三处独立构建的，各写各的字面量时
        改一处就会漏两处（T117）。这里逐页扫一遍，每页必须恰好一行「文件 A」。
        """
        texts = {}
        for profile in PROFILE_ORDER:
            self.window.profile_var.set(profile)
            self.window.update()
            page = self.window._profile_pages[profile]
            found = [
                widget.cget("text")
                for widget in self._descendants(page)
                if isinstance(widget, ttk.Label) and str(widget.cget("text")).startswith("文件 A")
            ]
            self.assertEqual(len(found), 1, f"{profile} 应恰好一行文件 A，实际：{found}")
            texts[profile] = found[0]
        self.assertEqual(
            {profile: text for profile, text in texts.items() if text != SOURCE_LABEL},
            {},
            f"这些方案的 A 行没跟着 SOURCE_LABEL 走：{texts}",
        )
        self.assertEqual(SOURCE_LABEL, "文件 A（初始数据）")

    def test_every_profile_labels_file_b_by_its_template(self):
        """B 行按各方案要填的模板命名（T120），七个位置共用一张表（C30）。

        共五种叫法：商品基础数据与上传价格数据都是「上架模板」，物流数据（含合并页
        ②）都是「物流模板」。合并页 ① 曾在 T120 单叫「（自定义SKU）」，C30 起与单
        方案页统一为「（自定义模板）」，`COMBO_TARGET_LABELS` 随之删除——**不要**再
        为合并页单独造一张表，唯一来源就是 TARGET_LABELS。
        """
        self.assertEqual(TARGET_LABELS, {
            "商品基础数据": "文件 B（上架模板）",
            "获取价格数据": "文件 B（价格模板）",
            "上传价格数据": "文件 B（上架模板）",
            "自定义SKU": "文件 B（自定义模板）",
            "物流数据": "文件 B（物流模板）",
        })

        found = {}
        for profile in PROFILE_ORDER:
            self.window.profile_var.set(profile)
            self.window.update()
            page = self.window._profile_pages[profile]
            found[profile] = sorted(
                str(widget.cget("text"))
                for widget in self._descendants(page)
                if isinstance(widget, ttk.Label) and str(widget.cget("text")).startswith("文件 B")
            )

        expected = {
            profile: [TARGET_LABELS[profile]]
            for profile in PROFILE_ORDER if profile in TARGET_LABELS
        }
        # 合并页两行与单方案页查同一张表：① 自定义模板、② 物流模板。
        expected[COMBO_LABEL] = sorted(TARGET_LABELS[member] for member in COMBO_MEMBERS)
        expected[CHAIN_LABEL] = ["文件 B（价格模板）"]
        # 「一键生成」三块任务各一行 B：① 自定义模板、② 物流模板、③ 价格模板。
        expected[TRIPLE_LABEL] = sorted([
            TARGET_LABELS["自定义SKU"],
            TARGET_LABELS["物流数据"],
            "文件 B（价格模板）",
        ])
        self.assertEqual(found, expected)

    def test_every_path_entry_carries_a_missing_or_normal_style(self):
        """七个方案的每个路径框都必须挂着「缺项 / 正常」样式之一（C29）。

        链页「输出文件」漏了这一步，于是同一个页面里四行橙框、最后一行灰框。
        这里做全页兜底：新增路径行只要忘了登记，样式就会是空串，直接红。
        """
        allowed = {"TEntry", "Missing.TEntry"}
        for profile in PROFILE_ORDER:
            self.window.profile_var.set(profile)
            self.window.update()
            page = self.window._profile_pages[profile]
            styles = [
                str(widget.cget("style"))
                for widget in self._descendants(page)
                if isinstance(widget, ttk.Entry)
                and str(widget.cget("style")) != "Constant.TEntry"
            ]
            self.assertTrue(styles, f"{profile} 没扫到任何路径框")
            self.assertEqual(
                {style for style in styles} - allowed, set(),
                f"{profile} 有路径框没挂样式（空串 = 停在 ttk 默认外观）：{styles}",
            )

    @staticmethod
    def _descendants(widget):
        for child in widget.winfo_children():
            yield child
            yield from UILayoutTests._descendants(child)

    def test_header_says_shop_management_while_window_title_keeps_app_name(self):
        """窗口内的大标题改叫「店铺管理」（右侧就是店铺/路径记忆下拉），应用名留在标题栏。"""
        self.assertIn("店铺管理", self._label_texts(self.window.outer))
        self.assertNotIn("沃尔玛上架助手", self._label_texts(self.window.outer))
        self.assertEqual(self.window.title(), "沃尔玛上架助手")

    def test_path_entries_use_one_font_and_color(self):
        from tkinter import font as tkfont
        for entry in self.window.all_file_controls[::2]:
            self.assertEqual(str(entry.cget("foreground")), "#252b32")
            actual = tkfont.Font(root=self.window, font=entry.cget("font")).actual()
            self.assertEqual(actual["family"].lower(), "microsoft yahei ui")
            self.assertEqual(actual["size"], 10)

    def test_constant_views_share_mainline_two_column_grid(self):
        layouts = (
            (
                self.window.mainline_constants_inner,
                self.window.mainline_constant_labels,
                self.window.mainline_constant_controls,
            ),
            (
                self.window.req04_constants_panel,
                self.window.req04_constant_labels,
                self.window.req04_constant_controls,
            ),
            (
                self.window.req05_panel,
                self.window.req05_labels,
                self.window.req05_controls,
            ),
        )
        expected_height = self.window.mainline_constant_controls[0].winfo_reqheight()
        for parent, labels, controls in layouts:
            with self.subTest(parent=str(parent)):
                self.assertEqual(parent.columnconfigure(1)["weight"], 1)
                self.assertEqual(parent.columnconfigure(3)["weight"], 1)
                self.assertEqual(len(labels), len(controls))
                for index, (label, control) in enumerate(zip(labels, controls)):
                    row, side = divmod(index, 2)
                    self.assertEqual(int(label.grid_info()["row"]), row)
                    self.assertEqual(int(label.grid_info()["column"]), side * 2)
                    self.assertEqual(int(control.grid_info()["row"]), row)
                    self.assertEqual(int(control.grid_info()["column"]), side * 2 + 1)
                    self.assertEqual(str(control["style"]), "Constant.TEntry")
                    self.assertEqual(control.winfo_reqheight(), expected_height)

    def test_req04_and_req05_constant_grids_fit_their_window(self):
        for profile, labels, controls in (
            ("上传价格数据", self.window.req04_constant_labels, self.window.req04_constant_controls),
            ("物流数据", self.window.req05_labels, self.window.req05_controls),
        ):
            with self.subTest(profile=profile):
                self.window.profile_var.set(profile)
                self.window.mainline_constants_view_button.invoke()
                self.window.update()
                window = self.window.constants_window
                self.assertTrue(window.is_open())
                self.window.geometry("720x620")
                self.window.update()
                for widget in labels + controls:
                    self.assertTrue(widget.winfo_viewable())
                    left = widget.winfo_rootx() - window.winfo_rootx()
                    top = widget.winfo_rooty() - window.winfo_rooty()
                    self.assertGreaterEqual(left, 0)
                    self.assertGreaterEqual(top, 0)
                    self.assertLessEqual(left + widget.winfo_width(), window.winfo_width())
                    self.assertLessEqual(top + widget.winfo_height(), window.winfo_height())
                self.window.mainline_constants_view_button.invoke()
                self.window.update()
                self.assertFalse(window.is_open())

    def test_busy_controls_and_failure_recovery(self):
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "output.xlsx"))
        with patch("app.threading.Thread") as worker:
            self.window.run_mapping()
            worker.return_value.start.assert_called_once()
        self.assertTrue(self.window.running)
        for control in self.window.all_file_controls + self.window.row_mode_buttons + [self.window.run_button, self.window.profile_combo]:
            self.assertIn("disabled", control.state())
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test failure"}, 1)
        self.assertFalse(self.window.running)
        self.assertEqual(float(self.window.progress["value"]), 0)
        for control in self.window.all_file_controls + self.window.row_mode_buttons + [self.window.run_button]:
            self.assertNotIn("disabled", control.state())
        self.assertIn("readonly", self.window.profile_combo.state())

    def test_worker_finish_is_ignored_after_window_close(self):
        with patch.object(self.window, "_closing", True), patch.object(self.window, "after") as after:
            self.window._schedule_finish({"success": True}, 0, "Replace", False)
        after.assert_not_called()

    def test_worker_finish_tolerates_destroyed_tk_interpreter(self):
        with patch.object(self.window, "after", side_effect=tk.TclError("destroyed")):
            self.window._schedule_finish({"success": False}, 1, "Replace", False)

    def test_destroy_stops_progress_and_is_idempotent(self):
        with patch.object(self.window.progress, "stop") as stop:
            self.window.destroy()
            stop.assert_called_once()
        self.assertTrue(self.window._closing)
        self.window.destroy()

    def test_browse_uses_previous_directory_and_output_name(self):
        output = Path(self.temp.name) / "new.xlsx"
        self.window.output_var.set(str(output))
        options = self.window._browse_options(self.window.output_var, save=True)
        self.assertEqual(options["initialdir"], self.temp.name)
        self.assertEqual(options["initialfile"], "new.xlsx")
        self.assertIs(options["parent"], self.window)
        with patch("app.filedialog.asksaveasfilename", return_value="") as choose:
            self.window._choose_output()
        self.assertEqual(self.window.output_var.get(), str(output))
        self.assertFalse(choose.call_args.kwargs["confirmoverwrite"])

    def test_existing_output_choice_is_passed_to_worker(self):
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        output = Path(self.temp.name) / "output.xlsx"
        output.touch()
        self.window.output_var.set(str(output))

        with patch("app.OutputModeDialog.ask", return_value="AppendExisting"), patch(
            "app.threading.Thread"
        ) as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        self.assertEqual(worker.call_args.kwargs["args"][-1], "AppendExisting")
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)

    def test_cancel_existing_output_choice_does_not_start(self):
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var),
                               ("output.xlsx", self.window.output_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        with patch("app.OutputModeDialog.ask", return_value=None), patch(
            "app.threading.Thread"
        ) as worker, patch.object(self.window.progress, "start") as spinner:
            self.window.run_mapping()
        worker.assert_not_called()
        spinner.assert_not_called()
        self.assertFalse(self.window.running)

    def test_extensionless_output_checks_effective_existing_file(self):
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        entered = Path(self.temp.name) / "output"
        effective = entered.with_suffix(".xlsx")
        effective.touch()
        self.window.output_var.set(str(entered))
        with patch("app.OutputModeDialog.ask", return_value=None) as choose, patch(
            "app.threading.Thread"
        ) as worker:
            self.window.run_mapping()
        choose.assert_called_once_with(self.window, effective.name)
        worker.assert_not_called()

    def test_output_mode_dialog_has_explicit_actions(self):
        dialog = OutputModeDialog(self.window, "existing.xlsx")
        self.assertIsNone(dialog.result)
        labels = {child.cget("text") for frame in dialog.winfo_children() for child in frame.winfo_children()
                  if child.winfo_class() == "TFrame" for child in child.winfo_children()
                  if child.winfo_class() == "TButton"}
        self.assertEqual(labels, {"替换文件", "继续写入", "取消"})
        dialog._select("AppendExisting")
        self.assertEqual(dialog.result, "AppendExisting")

    def test_output_action_uses_successful_result_not_edited_path(self):
        output = Path(self.temp.name) / "result.xlsx"
        output.touch()
        with patch("app.CompletionDialog"):
            self.window._finish({"success": True, "output": str(output), "rowsRead": 4, "rowsWritten": 3,
                                 "rowsHiddenSkipped": 1}, 0)
            self.window.completion_dialog = None
        self.window.output_var.set(str(Path(self.temp.name) / "different.xlsx"))
        with patch("app.os.startfile", create=True) as open_folder:
            self.window._open_output_location()
            open_folder.assert_called_once_with(str(output.parent))
        self.assertNotIn("disabled", self.window.open_output_button.state())
        self.assertIn("3", self.window.summary_var.get())
        output.unlink()
        with patch("app.os.startfile", create=True) as open_folder, patch("app.MessageDialog.showwarning") as warning:
            self.window._open_output_location()
            warning.assert_called_once()
            open_folder.assert_not_called()

    def test_double_click_output_keeps_open_button_usable_after_page_trip(self):
        """双击输出框打开过文件后，切页再回来「打开输出位置」仍可用。

        此前只写 `self.last_output`，既没记进本方案的「上次输出」，也没放行按钮：
        双击成功打开过一次，切页回来按钮又变灰、`last_output` 被清空，看起来像
        文件丢了。
        """
        output = Path(self.temp.name) / "opened.xlsx"
        output.touch()
        self.window.output_var.set(str(output))
        with patch("app.os.startfile", create=True) as open_folder:
            self.window._open_output_from_entry(self.window.output_var)
            open_folder.assert_called_once_with(str(output.parent))
        self.assertNotIn("disabled", self.window.open_output_button.state())
        self.window._show_profile_page("物流数据")
        self.window.update()
        self.window._show_profile_page("商品基础数据")
        self.window.update()
        self.assertEqual(self.window.last_output, output.resolve())
        self.assertNotIn("disabled", self.window.open_output_button.state())

    def test_successful_replace_shows_actual_output_path_and_action(self):
        output = Path(self.temp.name) / "result.xlsx"
        output.touch()
        self.window.output_var.set(str(output.with_suffix("")))

        with patch("app.CompletionDialog"):
            self.window._finish(
                {"success": True, "output": str(output), "rowsRead": 1, "rowsWritten": 1},
                0,
                "Replace",
            )
            self.window.completion_dialog = None

        self.assertEqual(self.window.output_var.get(), str(output.resolve()))
        self.assertNotEqual(self.window.output_label_var.get(), "输出文件")

    def test_new_output_shows_generated_instead_of_replaced(self):
        output = Path(self.temp.name) / "new-result.xlsx"
        self.window.output_var.set(str(output))

        with patch("app.CompletionDialog"):
            self.window._set_output_action(self.window._active_profile_label, "Replace", output_exists=False)
            self.assertIn("将生成", self.window.output_label_var.get())
            self.window._finish(
                {"success": True, "output": str(output), "rowsRead": 1, "rowsWritten": 1},
                0,
                "Replace",
                False,
            )
            self.window.completion_dialog = None

        self.assertIn("已生成", self.window.output_label_var.get())

    def test_new_output_mode_is_forwarded_as_generation(self):
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        output = Path(self.temp.name) / "not-created.xlsx"
        self.window.output_var.set(str(output))

        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()

        self.assertIn("将生成", self.window.output_label_var.get())
        self.assertFalse(worker.call_args.kwargs["kwargs"]["output_exists"])
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1, "Replace", False)

    def test_output_action_is_scoped_to_profile_page(self):
        output = Path(self.temp.name) / "main-result.xlsx"
        output.touch()
        with patch("app.CompletionDialog"):
            self.window._finish({"success": True, "output": str(output)}, 0)
            self.window.completion_dialog = None
        self.assertEqual(self.window.last_output, output.resolve())
        self.window.profile_var.set("自定义SKU")
        self.assertIsNone(self.window.last_output)
        self.assertIn("disabled", self.window.open_output_button.state())
        self.window.profile_var.set("商品基础数据")
        self.assertEqual(self.window.last_output, output.resolve())
        self.assertNotIn("disabled", self.window.open_output_button.state())

    def test_path_entries_have_no_hover_popup_binding(self):
        for entry in self.window.all_file_controls[::2]:
            self.assertEqual(entry.bind("<Enter>"), "")
        self.assertFalse(hasattr(self.window, "_schedule_path_tip"))

    def test_missing_paths_use_existing_entries_as_indicators(self):
        entries = self.window._profile_path_entries["商品基础数据"]
        self.assertTrue(all(str(entry["style"]) == "Missing.TEntry" for entry in entries.values()))
        for name, variable in (
            ("a.xls", self.window.source_var),
            ("b.xlsx", self.window.target_var),
            ("out.xlsx", self.window.output_var),
        ):
            variable.set(str(Path(self.temp.name) / name))
        self.window.update_idletasks()
        self.assertEqual(self.window.status_var.get(), "就绪")
        self.assertTrue(all(str(entry["style"]) == "TEntry" for entry in entries.values()))
        self.window.target_var.set("")
        self.window.update_idletasks()
        self.assertIn("请选择", self.window.status_var.get())
        self.assertEqual(str(entries["target"]["style"]), "Missing.TEntry")

    def test_constant_help_and_wheel_bindings_are_scoped(self):
        for label in self.window.mainline_constant_labels + self.window.req04_constant_labels:
            self.assertNotEqual(label.bind("<Enter>"), "")
            self.assertNotEqual(label.bind("<Leave>"), "")
        for entry in self.window.req04_constant_controls + self.window.req05_controls:
            self.assertNotEqual(entry.bind("<MouseWheel>"), "")
        self.assertIsNone(self.window._pass_constant_mousewheel(SimpleNamespace(delta=120)))

        self.window._show_field_tip(SimpleNamespace(x_root=20, y_root=30), "品牌名称\nExcel 列：I\n留空则不写入该列")
        self.window.update_idletasks()
        self.assertIsNotNone(self.window._field_tip)
        tip_label = self.window._field_tip.winfo_children()[0]
        self.assertIn("Excel 列：I", tip_label.cget("text"))
        self.window._hide_field_tip()
        self.assertIsNone(self.window._field_tip)

    def test_control_return_runs_from_constant_view_and_respects_running_guard(self):
        self.assertNotEqual(self.window.bind("<Control-Return>"), "")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())
        # 常量列是独立浮窗，打开它不会挤掉主窗口控件
        self.assertTrue(self.window.run_button.winfo_viewable())
        self.assertTrue(self.window.mainline_constants_panel.winfo_ismapped())
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "out.xlsx"))
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.assertEqual(self.window._run_from_shortcut(), "break")
        worker.return_value.start.assert_called_once()
        self.assertTrue(self.window.running)
        # 运行中「常量列」按钮被禁用，但窗口本身不会被强行关掉
        self.assertIn("disabled", self.window.mainline_constants_view_button.state())
        self.assertTrue(self.window.mainline_constants_panel.winfo_ismapped())
        with patch.object(self.window, "run_mapping") as run:
            self.window._run_from_shortcut()
        run.assert_not_called()
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)
        # 校验失败/出错才自动弹处理记录，这里应当已弹出
        self.assertTrue(self.window.log_window.is_open())

    def test_log_messages_keep_text_and_receive_semantic_tags(self):
        for text in ("警告：检查数据", "错误：处理失败", "映射完成。"):
            self.window._write_log(text)
        actual = self.window.log.get("1.0", "end")
        self.assertIn("警告：检查数据", actual)
        self.assertIn("错误：处理失败", actual)
        self.assertIn("映射完成。", actual)
        self.assertEqual(str(self.window.log["state"]), "disabled")
        for tag in ("timestamp", "warning", "error", "success"):
            self.assertTrue(self.window.log.tag_ranges(tag), tag)

    def test_output_entry_double_click_opens_existing_location(self):
        output = Path(self.temp.name) / "result.xlsx"
        output.touch()
        self.window.output_var.set(str(output))
        output_entry = self.window._profile_path_entries["商品基础数据"]["output"]
        self.assertNotEqual(output_entry.bind("<Double-Button-1>"), "")
        with patch("app.os.startfile", create=True) as open_folder:
            self.assertEqual(self.window._open_output_from_entry(), "break")
        open_folder.assert_called_once_with(str(output.parent))
        self.assertEqual(self.window.last_output, output.resolve())

    def test_drop_parses_windows_paths_and_rejects_multiple_files(self):
        paths = self.window._parse_drop_paths("{C:/folder with spaces/a.xls} C:/b.xlsx")
        self.assertEqual(paths, [Path("C:/folder with spaces/a.xls"), Path("C:/b.xlsx")])
        with patch("app.MessageDialog.showwarning") as warning:
            result = self.window._handle_drop(SimpleNamespace(data="a.xls b.xlsx"), self.window.source_var, "source")
        self.assertEqual(result, "break")
        warning.assert_called_once()

    def test_drop_parse_keeps_windows_backslash_path_intact(self):
        """裸 Windows 路径不能被 Tcl 的 splitlist 当转义序列（\\t 会变成制表符）。"""
        raw = r"C:\temp\folder\A模板.xls"
        self.assertEqual(self.window._parse_drop_paths(raw), [Path(raw)])
        spaced = Path(self.temp.name) / "a b.xls"
        spaced.touch()
        self.assertEqual(self.window._parse_drop_paths(str(spaced)), [spaced])
        # 被 Tcl 包成 {..} 的单条带空格路径：大括号必须脱掉，否则扩展名成 `.xls}`。
        self.assertEqual(self.window._parse_drop_paths("{" + str(spaced) + "}"), [spaced])
        self.assertEqual(self.window._parse_drop_paths(r"{C:\My Files\a.xls}"), [Path(r"C:\My Files\a.xls")])

    def test_drop_validates_extension_and_selects_req02_profile(self):
        target = Path(self.temp.name) / "02" / "B模板.xls"
        target.parent.mkdir()
        target.touch()
        with patch("app.MessageDialog.showwarning") as warning, patch("app.messagebox.askyesno", return_value=True) as confirm:
            self.window._handle_drop_paths([str(target)], self.window.target_var, "target")
            self.assertEqual(self.window.target_var.get(), str(target))
            self.assertEqual(self.window.profile_var.get(), "自定义SKU")
            self.window._handle_drop_paths([str(target.with_suffix(".txt"))], self.window.target_var, "target")
        confirm.assert_called_once()
        warning.assert_called_once()

    def test_drop_is_ignored_while_running(self):
        self.window.running = True
        with patch("app.MessageDialog.showwarning") as warning:
            self.window._handle_drop(SimpleNamespace(data="C:/new.xls"), self.window.source_var, "source")
        self.assertEqual(self.window.source_var.get(), "")
        warning.assert_not_called()

    def test_selecting_source_does_not_override_manual_profile(self):
        source = Path(self.temp.name) / "source.xls"
        source.touch()
        self.window.target_var.set(str(Path(self.temp.name) / "custom-target.xls"))
        self.window.profile_var.set("自定义SKU")
        with patch("app.filedialog.askopenfilename", return_value=str(source)):
            self.window._choose_source()
        self.assertEqual(self.window.profile_var.get(), "自定义SKU")

    def test_profile_pages_keep_independent_paths_and_active_aliases(self):
        self.window.source_var.set("main.xls")
        main_controls = self.window.file_controls
        self.window.profile_var.set("自定义SKU")
        self.assertEqual(self.window.source_var.get(), "")
        self.assertIs(self.window.source_var, self.window._profile_path_vars["自定义SKU"]["source"])
        self.assertIsNot(self.window.file_controls, main_controls)
        self.window.source_var.set("req.xls")
        self.window.profile_var.set("商品基础数据")
        self.assertEqual(self.window.source_var.get(), "main.xls")
        self.window.profile_var.set("自定义SKU")
        self.assertEqual(self.window.source_var.get(), "req.xls")

    def test_profile_pages_keep_independent_row_modes_and_button_selection(self):
        mainline_var = self.window.row_mode_var
        self.window.row_mode_var.set("All")
        self.assertTrue(self.window.row_mode_buttons[1].instate(["selected"]))

        self.window.profile_var.set("自定义SKU")
        self.assertIs(self.window.row_mode_var, self.window._profile_row_mode_vars["自定义SKU"])
        self.assertIsNot(self.window.row_mode_var, mainline_var)
        self.assertEqual(self.window.row_mode_var.get(), "Visible")
        self.assertTrue(self.window.row_mode_buttons[0].instate(["selected"]))

        self.window.profile_var.set("商品基础数据")
        self.assertIs(self.window.row_mode_var, mainline_var)
        self.assertEqual(self.window.row_mode_var.get(), "All")
        self.assertTrue(self.window.row_mode_buttons[1].instate(["selected"]))

    def test_run_mapping_uses_active_profiles_row_mode(self):
        self.window.profile_var.set("自定义SKU")
        self.window.row_mode_var.set("All")
        for name, variable in (("a.xls", self.window.source_var), ("b.xls", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "out.xls"))

        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()

        args = worker.call_args.kwargs["args"]
        self.assertEqual(args[3], "All")
        self.assertEqual(args[4], "Req02")
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)

    def test_rejecting_target_page_switch_keeps_current_page(self):
        target = Path(self.temp.name) / "02" / "B模板.xls"
        target.parent.mkdir()
        target.touch()
        with patch("app.messagebox.askyesno", return_value=False):
            self.window._handle_drop_paths([str(target)], self.window.target_var, "target")
        self.assertEqual(self.window.profile_var.get(), "商品基础数据")
        self.assertEqual(self.window.target_var.get(), str(target))
        self.window.profile_var.set("自定义SKU")
        self.assertEqual(self.window.target_var.get(), "")

    def test_running_blocks_programmatic_page_switch(self):
        self.window.running = True
        self.window.profile_var.set("自定义SKU")
        self.assertEqual(self.window.profile_var.get(), "商品基础数据")
        self.assertEqual(self.window._active_profile_label, "商品基础数据")

    def test_worker_passes_selected_profile(self):
        completed = SimpleNamespace(stdout='{"success":true}', stderr="", returncode=0)
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), Path("b.xls"), Path("out.xlsx"), "Visible", "Req02", "AppendExisting"
            )
        command = run.call_args.args[0]
        self.assertEqual(command[command.index("-Profile") + 1], "Req02")
        self.assertEqual(command[command.index("-OutputMode") + 1], "AppendExisting")

    def test_req03_target_switches_profile_and_defaults_to_xls_output(self):
        target = Path(self.temp.name) / "XPY沃尔玛价格计算.xls"
        target.touch()
        with patch("app.messagebox.askyesno", return_value=True) as confirm:
            self.window._handle_drop_paths([str(target)], self.window.target_var, "target")
        confirm.assert_called_once()
        self.assertEqual(self.window.profile_var.get(), "获取价格数据")
        self.assertEqual(self.window.target_var.get(), str(target))
        # 文件 A 未选时不生成输出；选 A 后默认名 = 模板主名 + 「_已填充」，扩展名跟随模板。
        self.assertEqual(self.window.output_var.get(), "")
        source = Path(self.temp.name) / "sub" / "a.xls"
        source.parent.mkdir()
        source.touch()
        self.window.source_var.set(str(source))
        self.window._set_default_output()
        self.assertEqual(Path(self.window.output_var.get()).name, "XPY沃尔玛价格计算_已填充.xls")
        self.assertEqual(Path(self.window.output_var.get()).parent, source.parent)

    def test_req03_save_dialog_and_worker_use_req03_contract(self):
        self.window.profile_var.set("获取价格数据")
        target = Path(self.temp.name) / "renamed-target.xlsx"
        target.touch()
        self.window.target_var.set(str(target))
        with patch("app.filedialog.asksaveasfilename", return_value="") as choose:
            self.window._choose_output()
        self.assertEqual(choose.call_args.kwargs["defaultextension"], ".xls")
        self.assertEqual(choose.call_args.kwargs["filetypes"][0][1], "*.xls")
        self.assertNotIn("*.xlsx", str(choose.call_args.kwargs["filetypes"]))

        completed = SimpleNamespace(stdout='{"success":true}', stderr="", returncode=0)
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), target, Path("out.xls"), "Visible", "Req03", "Replace"
            )
        command = run.call_args.args[0]
        self.assertEqual(command[command.index("-Profile") + 1], "Req03")
        self.assertEqual(command[command.index("-OutputMode") + 1], "Replace")

    def test_req03_rejects_non_xls_output_before_starting(self):
        self.window.profile_var.set("获取价格数据")
        for name, variable in (("a.xls", self.window.source_var), ("b.xls", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "bad-output.xlsx"))

        with patch("app.MessageDialog.showwarning") as warning, patch("app.threading.Thread") as worker:
            self.window.run_mapping()

        warning.assert_called_once()
        self.assertIn(".xls", warning.call_args.args[1])
        worker.assert_not_called()
        self.assertFalse(self.window.running)

    def test_auto_output_follows_new_template_name_and_extension(self):
        """换文件 B 后，自动生成的输出名要跟着改——包括扩展名相同的情形。

        C37 追加：`_set_default_output` 原先只在输出框为空时填，换模板后输出仍是旧
        名字。扩展名不同会被开跑前校验拦住；扩展名相同则更隐蔽——校验只比扩展名，
        程序会静默写到旧模板名（甚至上一批次）的文件里。这两种都要跟随新模板。
        """
        window = self.window
        window.profile_var.set("获取价格数据")
        window.update()
        folder = Path(self.temp.name) / "task_out"
        folder.mkdir()
        source = folder / "A选品.xls"
        source.touch()
        tpl_dir = Path(self.temp.name) / "tpl_out"
        tpl_dir.mkdir()
        listing = tpl_dir / "上架模板.xlsx"
        other_same_ext = tpl_dir / "另一个模板.xlsx"
        price = tpl_dir / "价格计算.xls"
        for path in (listing, other_same_ext, price):
            path.touch()

        window.source_var.set(str(source))
        window.target_var.set(str(listing))
        window._set_default_output("获取价格数据")
        self.assertEqual(Path(window.output_var.get()).name, "上架模板_已填充.xlsx")

        # 同扩展名换模板：必须改成新模板名（C43：默认名一律带「_已填充」）。
        window.target_var.set(str(other_same_ext))
        window._set_default_output("获取价格数据")
        self.assertEqual(Path(window.output_var.get()).name, "另一个模板_已填充.xlsx")

        # 换不同扩展名：名字与扩展名都跟随，目录仍是文件 A 目录。
        window.target_var.set(str(price))
        window._set_default_output("获取价格数据")
        output = Path(window.output_var.get())
        self.assertEqual(output.name, "价格计算_已填充.xls")
        self.assertEqual(output.suffix, ".xls")
        self.assertEqual(output.parent, folder)

    def test_default_output_suffix_is_idempotent(self):
        """C43 幂等：模板主名已带「_已填充」时原样沿用，不叠成 X_已填充_已填充。

        拿上一次的产物当模板继续跑是很自然的操作；不幂等的话后缀会无限累积，
        且「当前输出是否仍是派生值」的判断会随之漂移。
        """
        window = self.window
        window.profile_var.set("商品基础数据")
        window.update()
        folder = Path(self.temp.name) / "idem"
        folder.mkdir()
        source = folder / "A.xls"
        source.touch()
        template = folder / "X_已填充.xlsx"
        template.touch()
        window.source_var.set(str(source))
        window.target_var.set(str(template))
        window._set_default_output()
        self.assertEqual(Path(window.output_var.get()).name, "X_已填充.xlsx")

        # 无扩展名的模板也不应产出带多余点的名字。
        bare = folder / "无扩展名"
        bare.touch()
        window.target_var.set(str(bare))
        window._set_default_output()
        self.assertEqual(Path(window.output_var.get()).name, "无扩展名_已填充")

    def test_manual_output_survives_template_change_but_follows_source(self):
        """换 B 只让派生值改名（手选位置保留，C37）；换 A 时强制跟随（C42）。"""
        window = self.window
        window.profile_var.set("商品基础数据")
        window.update()
        folder = Path(self.temp.name) / "task_manual"
        folder.mkdir()
        source = folder / "A.xls"
        source.touch()
        tpl_a = Path(self.temp.name) / "模板A.xlsx"
        tpl_b = Path(self.temp.name) / "模板B.xlsx"
        tpl_a.touch()
        tpl_b.touch()

        window.source_var.set(str(source))
        window.target_var.set(str(tpl_a))
        window._set_default_output()
        manual = folder / "我的输出名.xlsx"
        window.output_var.set(str(manual))
        window.update()

        window.target_var.set(str(tpl_b))
        window._set_default_output()
        self.assertEqual(window.output_var.get(), str(manual))

        # 换文件 A：强制重算为「新 A 目录 + 当前模板名_已填充」，覆盖手填值。
        new_folder = Path(self.temp.name) / "task_manual_2"
        new_folder.mkdir()
        new_source = new_folder / "A2.xls"
        new_source.touch()
        window.source_var.set(str(new_source))
        window.update()
        self.assertEqual(window.output_var.get(), str(new_folder / "模板B_已填充.xlsx"))

    def test_auto_output_follows_source_directory(self):
        """只换文件 A（同名文件换到新批次目录）时，输出目录也要跟着走（C37）。

        此前只有换模板才会重算输出，换 A 目录时输出仍指向上一个批次——例如
        011/1128 的选品会被静默写进 011/1127 的同名文件里。手填的输出不受影响。
        """
        window = self.window
        window.profile_var.set("商品基础数据")
        window.update()
        batch1 = Path(self.temp.name) / "011" / "1127"
        batch2 = Path(self.temp.name) / "011" / "1128"
        for folder in (batch1, batch2):
            folder.mkdir(parents=True)
        tpl = Path(self.temp.name) / "模板" / "上架模板.xlsx"
        tpl.parent.mkdir()
        tpl.touch()
        a1 = batch1 / "1127选品.xls"
        a2 = batch2 / "1128选品.xls"
        a1.touch()
        a2.touch()

        window.source_var.set(str(a1))
        window.target_var.set(str(tpl))
        window.update()
        self.assertEqual(Path(window.output_var.get()), batch1 / "上架模板_已填充.xlsx")

        window.source_var.set(str(a2))
        window.update()
        self.assertEqual(Path(window.output_var.get()), batch2 / "上架模板_已填充.xlsx")

        # C42：手填的输出也随 A 目录漂移，一律重算。
        manual = batch1 / "我自己命名.xlsx"
        window.output_var.set(str(manual))
        window.update()
        window.source_var.set(str(a1))
        window.update()
        self.assertEqual(Path(window.output_var.get()), batch1 / "上架模板_已填充.xlsx")

    def test_restored_default_output_still_follows_after_restart(self):
        """重启后从配置读回的输出若就是默认值，换模板时仍要跟随。

        旧式配置（没有店铺记忆）把输出框原样恢复，不带「自动生成」标记；不识别
        这层关系的话，换 B 之后输出又停在旧模板名——正是用户报过的现象。
        """
        folder = Path(self.temp.name) / "011"
        folder.mkdir()
        source = folder / "A.xls"
        source.touch()
        old_tpl = Path(self.temp.name) / "旧模板.xlsx"
        new_tpl = Path(self.temp.name) / "新模板.xls"
        old_tpl.touch()
        new_tpl.touch()
        settings_path = Path(self.temp.name) / "restart.json"
        settings_path.write_text(json.dumps({
            "version": 2,
            "last_profile": "Mainline",
            "chain_ean": "",
            "profiles": {
                "Mainline": {
                    "source": str(source),
                    "target": str(old_tpl),
                    "output": str(folder / "旧模板.xlsx"),
                    "row_mode": "Visible",
                }
            },
        }, ensure_ascii=False), encoding="utf-8")

        window = ShelfAssistant(settings_path=settings_path)
        try:
            window.update()
            path_vars = window._profile_path_vars["商品基础数据"]
            path_vars["target"].set(str(new_tpl))
            window.update()
            self.assertEqual(Path(path_vars["output"].get()), folder / "新模板_已填充.xls")
        finally:
            window.destroy()

    def test_req03_rejects_non_xls_output_drop(self):
        self.window.profile_var.set("获取价格数据")
        output = Path(self.temp.name) / "bad-output.xlsm"
        with patch("app.MessageDialog.showwarning") as warning:
            result = self.window._handle_drop_paths(str(output), self.window.output_var, "output")
        self.assertEqual(result, "break")
        self.assertEqual(self.window.output_var.get(), "")
        warning.assert_called_once()

    def test_req04_allows_row_mode_selection_and_uses_target_extension(self):
        self.window.profile_var.set("上传价格数据")
        self.window.update()
        self.assertFalse(self.window.req04_constants_panel.winfo_ismapped())
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.req04_constants_panel.winfo_ismapped())
        self.assertTrue(all(control.winfo_viewable() for control in self.window.req04_constant_controls))
        self.assertTrue(self.window.mainline_constants_count_label.winfo_viewable())
        self.assertEqual(self.window.req04_constants_count_var.get(), "已填 0/4")
        # 两个窗口位置相同、互斥：打开处理记录会收起常量列
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.log_window.is_open())
        self.assertFalse(self.window.constants_window.is_open())
        self.assertFalse(self.window.req04_constants_panel.winfo_ismapped())
        self.window.mainline_log_view_button.invoke()
        self.window.update()
        self.assertFalse(self.window.log_window.is_open())
        self.assertEqual(self.window.row_mode_var.get(), "Visible")
        for button in self.window.row_mode_buttons:
            self.assertNotIn("disabled", button.state())
        self.window.row_mode_var.set("All")
        self.assertEqual(self.window.row_mode_var.get(), "All")

        target = Path(self.temp.name) / "04" / "B模板.xlsm"
        target.parent.mkdir()
        target.touch()
        self.window.target_var.set(str(target))
        # 文件 A 未选时不生成默认输出（避免输出落回模板目录与模板同名）；选 A 后再生成。
        self.window._set_default_output()
        self.assertEqual(self.window.output_var.get(), "")
        source = Path(self.temp.name) / "a.xls"
        source.touch()
        self.window.source_var.set(str(source))
        self.window._set_default_output()
        # 文件名 = 模板主名 + 「_已填充」、扩展名跟随模板 .xlsm、落在文件 A 目录。
        self.assertEqual(Path(self.window.output_var.get()).name, "B模板_已填充.xlsm")
        self.assertEqual(Path(self.window.output_var.get()).suffix, ".xlsm")
        self.assertEqual(Path(self.window.output_var.get()).parent, source.parent)

        with patch("app.filedialog.asksaveasfilename", return_value="") as choose:
            self.window._choose_output()
        self.assertEqual(choose.call_args.kwargs["defaultextension"], ".xlsm")
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        args = worker.call_args.kwargs["args"]
        self.assertEqual(args[3], "All")
        self.assertEqual(args[4], "Req04")
        self.assertTrue(all("disabled" in control.state() for control in self.window.req04_constant_controls))
        # 运行中只禁用「常量列」（其内容此刻不该改）；「处理记录」保持可用，可边跑边看
        self.assertIn("disabled", self.window.mainline_constants_view_button.state())
        self.assertNotIn("disabled", self.window.mainline_log_view_button.state())
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)
        self.assertTrue(all("disabled" not in control.state() for control in self.window.req04_constant_controls))
        self.assertTrue(all(
            "disabled" not in control.state()
            for control in (self.window.mainline_constants_view_button, self.window.mainline_log_view_button)
        ))

    def test_req04_rejects_output_extension_mismatch_before_starting(self):
        self.window.profile_var.set("上传价格数据")
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "bad-output.xls"))

        with patch("app.MessageDialog.showwarning") as warning, patch("app.threading.Thread") as worker:
            self.window.run_mapping()

        warning.assert_called_once()
        self.assertIn("跟随文件 B", warning.call_args.args[1])
        worker.assert_not_called()
        self.assertFalse(self.window.running)

    def test_req04_worker_contract_and_warning_log(self):
        completed = SimpleNamespace(
            stdout='{"success":true,"warnings":["SKU X: bad number"]}', stderr="", returncode=0
        )
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), Path("b.xlsx"), Path("out.xlsx"), "Visible", "Req04", "Replace"
            )
        command = run.call_args.args[0]
        self.assertEqual(command[command.index("-Profile") + 1], "Req04")
        self.assertEqual(command[command.index("-RowMode") + 1], "Visible")

        output = Path(self.temp.name) / "out.xlsx"
        with patch("app.CompletionDialog"):
            self.window._finish(
                {"success": True, "output": str(output), "rowsRead": 1, "rowsWritten": 1,
                 "warnings": ["SKU X: bad number"]},
                0,
                "Replace",
                False,
            )
            self.window.completion_dialog = None
        self.assertIn("警告：SKU X: bad number", self.window.log.get("1.0", "end"))

    def test_req04_constants_are_counted_and_passed_as_json(self):
        self.window.profile_var.set("上传价格数据")
        self.window._req04_unit_vars["AssembledProductDepthUnit"].set(" in ")
        self.window._req04_unit_vars["AssembledProductWeightUnit"].set(" lb ")
        self.window.update_idletasks()
        self.assertEqual(self.window.req04_constants_count_var.get(), "已填 2/4")
        self.assertFalse(self.window.req04_constants_panel.winfo_ismapped())
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.req04_constants_panel.winfo_ismapped())
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "MainlineAttention.TButton")

        completed = SimpleNamespace(stdout='{"success":true}', stderr="", returncode=0)
        constants = {"AssembledProductDepthUnit": "in", "AssembledProductWeightUnit": "lb"}
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), Path("b.xlsx"), Path("out.xlsx"), "Visible", "Req04", "Replace",
                req04_unit_constants=constants,
            )
        command = run.call_args.args[0]
        encoded = command[command.index("-Req04UnitConstantsBase64") + 1]
        payload = json.loads(base64.b64decode(encoded).decode("utf-8"))
        self.assertEqual(payload, constants)

    def test_req05_allows_empty_parameters_and_passes_trimmed_worker_contract(self):
        self.window.profile_var.set("物流数据")
        self.window.update()
        self.assertFalse(self.window.req05_panel.winfo_ismapped())
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.req05_panel.winfo_ismapped())
        self.assertTrue(all(control.winfo_viewable() for control in self.window.req05_controls))
        self.assertTrue(self.window.mainline_constants_view_button.winfo_ismapped())
        self.assertTrue(self.window.mainline_constants_count_label.winfo_viewable())
        self.assertEqual(self.window.req05_constants_count_var.get(), "已填 0/3")
        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "out.xlsx"))

        self.window._refresh_ready_status()
        self.assertEqual(self.window.status_var.get(), "就绪")
        with patch("app.MessageDialog.showwarning") as warning, patch("app.threading.Thread") as worker, patch.object(
            self.window.progress, "start"
        ):
            self.window.run_mapping()
        warning.assert_not_called()
        worker.assert_called_once()
        empty_kwargs = worker.call_args.kwargs["kwargs"]
        self.assertEqual(empty_kwargs["shipping_template_id"], "")
        self.assertEqual(empty_kwargs["fulfillment_center_id"], "")
        self.assertEqual(empty_kwargs["action_type"], "")
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)

        self.window.shipping_template_var.set("  ship-1  ")
        self.window.fulfillment_center_var.set(" center-2 ")
        self.window.action_type_var.set(" Add ")
        self.window.update()
        self.assertEqual(self.window.req05_constants_count_var.get(), "已填 3/3")
        # 上一步 _finish 失败已自动弹处理记录；两窗互斥，开常量列会把日志收起
        self.assertTrue(self.window.log_window.is_open())
        self.assertFalse(self.window.constants_window.is_open())
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())
        self.assertFalse(self.window.log_window.is_open())
        self.assertTrue(self.window.req05_panel.winfo_ismapped())
        self.assertTrue(self.window.pages.winfo_ismapped())
        # 窗口开着说明用户正看着常量列，不需要再加「待填」高亮
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "TButton")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertFalse(self.window.constants_window.is_open())
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "MainlineAttention.TButton")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "TButton")

        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        kwargs = worker.call_args.kwargs["kwargs"]
        self.assertEqual(kwargs["shipping_template_id"], "ship-1")
        self.assertEqual(kwargs["fulfillment_center_id"], "center-2")
        self.assertEqual(kwargs["action_type"], "Add")
        # 运行不强行关掉已打开的窗口，只禁用「常量列」按钮
        self.assertTrue(self.window.constants_window.is_open())
        self.assertTrue(self.window.req05_panel.winfo_ismapped())
        self.assertTrue(all("disabled" in control.state() for control in self.window.req05_controls))
        self.assertIn("disabled", self.window.mainline_constants_view_button.state())
        self.assertNotIn("disabled", self.window.mainline_log_view_button.state())
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)

    def test_req05_worker_adds_explicit_parameters(self):
        completed = SimpleNamespace(stdout='{"success":true}', stderr="", returncode=0)
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), Path("b.xlsx"), Path("out.xlsx"), "All", "Req05", "Replace",
                shipping_template_id="ship", fulfillment_center_id="center", action_type="Add"
            )
        command = run.call_args.args[0]
        self.assertEqual(command[command.index("-Profile") + 1], "Req05")
        self.assertEqual(command[command.index("-ShippingTemplateId") + 1], "ship")
        self.assertEqual(command[command.index("-FulfillmentCenterId") + 1], "center")
        self.assertEqual(command[command.index("-ActionType") + 1], "Add")

    def test_mainline_constants_are_scoped_counted_and_passed_as_json(self):
        self.window.mainline_constant_vars["BrandName"].set("  Brand X  ")
        self.window.mainline_constant_vars["InventoryQuantity"].set(" 12 ")
        self.window.update()
        self.assertEqual(self.window.mainline_constants_count_var.get(), "已填 2/22")
        self.assertFalse(self.window.mainline_constants_panel.winfo_ismapped())
        self.assertTrue(self.window.mainline_constants_view_button.winfo_ismapped())
        self.assertTrue(self.window.mainline_constants_count_label.winfo_ismapped())
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "MainlineAttention.TButton")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.mainline_constants_panel.winfo_ismapped())
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "TButton")

        for name, variable in (("a.xls", self.window.source_var), ("b.xlsx", self.window.target_var)):
            path = Path(self.temp.name) / name
            path.touch()
            variable.set(str(path))
        self.window.output_var.set(str(Path(self.temp.name) / "out.xlsx"))
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        constants = worker.call_args.kwargs["kwargs"]["mainline_constants"]
        self.assertEqual(constants["BrandName"], "Brand X")
        self.assertEqual(constants["InventoryQuantity"], "12")
        self.assertTrue(all("disabled" in control.state() for control in self.window.mainline_constant_controls))
        # 链页那套两组常量输入框共用同一份变量，运行中同样必须锁住。
        self.assertTrue(all("disabled" in control.state() for control in self.window.chain_constant_controls))
        # 运行中不收起常量列，只是禁用按钮；处理记录仍可打开
        self.assertIn("disabled", self.window.mainline_constants_view_button.state())
        self.assertNotIn("disabled", self.window.mainline_log_view_button.state())
        self.assertTrue(self.window.mainline_constants_panel.winfo_ismapped())
        with patch("app.MessageDialog.showerror"):
            self.window._finish({"success": False, "message": "test cleanup"}, 1)
        settings = json.loads((Path(self.temp.name) / "settings.json").read_text(encoding="utf-8"))
        self.assertNotIn("req05_detail_mode", settings["profiles"]["Req05"])
        self.assertNotIn("mainline_detail_mode", settings["profiles"]["Mainline"])
        self.assertTrue(all(
            "disabled" not in control.state()
            for control in (self.window.mainline_constants_view_button, self.window.mainline_log_view_button)
        ))
        # 运行出错会主动把处理记录提到眼前
        self.assertTrue(self.window.log_window.is_open())

        self.window.profile_var.set("自定义SKU")
        self.window.update_idletasks()
        self.assertFalse(self.window.mainline_constants_panel.winfo_ismapped())
        self.assertFalse(self.window.mainline_constants_view_button.winfo_ismapped())

    def test_mainline_constants_view_uses_most_of_the_minimum_window(self):
        self.window.geometry("720x620")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        visible_ratio = (
            self.window.mainline_constants_canvas.winfo_height()
            / self.window.mainline_constants_inner.winfo_reqheight()
        )
        self.assertGreaterEqual(visible_ratio, 8 / 11)

    def test_mainline_worker_adds_constant_json_parameter(self):
        completed = SimpleNamespace(stdout='{"success":true}', stderr="", returncode=0)
        constants = {"BrandName": "Brand X", "InventoryQuantity": "12"}
        with patch("app.subprocess.Popen", return_value=_fake_popen(completed.stdout, completed.stderr, completed.returncode)) as run, patch.object(self.window, "after"):
            self.window._run_worker(
                Path("a.xls"), Path("b.xlsx"), Path("out.xlsx"), "Visible", "Mainline", "Replace",
                mainline_constants=constants,
            )
        command = run.call_args.args[0]
        encoded = command[command.index("-MainlineConstantsBase64") + 1]
        payload = json.loads(base64.b64decode(encoded).decode("utf-8"))
        self.assertEqual(payload, constants)


if __name__ == "__main__":
    unittest.main()
