"""T100：合并方案页「自定义SKU/物流数据」的界面与并行调度测试。

覆盖点：
  · 合并方案项可切入，两个区块上下排列、5 个路径框在最小窗口下仍在窗口内；
  · 物流常量列默认折叠，展开后 3 个输入框可见并绑定「物流数据」的同一组变量；
  · 只有合并页需要滚动，五个单方案页内容不超出视口、日志区不被压穿；
  · 合并页顶部只有一行共用文件 A：进页/改值/开跑三个时刻都覆盖到「物流数据」，
    单方案页仍保留各自独立的 A；
  · 逐条填路径时状态栏文案与缺省红框自动跟上，退回单页不改另一方案的 A；
  · 一次点击启动两个独立任务，profile 与 job_id 对应正确；
  · 输出相同、输出被当作另一任务的文件 A 时前置拒绝，且不启动任何子进程；
  · 两个输出都已存在时只弹一个对话框，选择按任务分别传递；
  · 单个任务失败不影响另一任务，全部结束才恢复界面。
"""

import json
import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import (  # noqa: E402
    CHAIN_LABEL,
    COMBO_CODE,
    COMBO_LABEL,
    EAN_INSUFFICIENT_CODE,
    PROFILE_ORDER,
    ShelfAssistant,
)

SKU_LABEL = "自定义SKU"
SHIP_LABEL = "物流数据"


class ComboFillTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.settings = Path(self.temp.name) / "settings.json"
        self.window = ShelfAssistant(settings_path=self.settings)
        self.addCleanup(self._close_window)
        self.window.geometry("+4000+4000")
        self.window.update()

    def _close_window(self):
        try:
            exists = self.window.winfo_exists()
        except tk.TclError:
            return
        if exists:
            tk.Tk.destroy(self.window)

    def _open_combo_page(self):
        self.window._show_profile_page(COMBO_LABEL)
        self.window.update()

    def _touch(self, name):
        path = Path(self.temp.name) / name
        path.touch()
        return path

    def _fill_paths(self, *, out2="out02.xlsx", out5="out05.xlsx", a5_name="a5.xls"):
        a2 = self._touch("a2.xlsx")
        b2 = self._touch("b2.xlsx")
        a5 = self._touch(a5_name)
        b5 = self._touch("b5.xlsx")
        p2 = self.window._profile_path_vars[SKU_LABEL]
        p5 = self.window._profile_path_vars[SHIP_LABEL]
        p5["source"].set(str(a5))
        p5["target"].set(str(b5))
        p5["output"].set(str(Path(self.temp.name) / out5))
        p2["source"].set(str(a2))
        p2["target"].set(str(b2))
        p2["output"].set(str(Path(self.temp.name) / out2))
        return {"a2": a2, "b2": b2, "a5": a5, "b5": b5}

    def test_combo_entry_exists_and_shows_both_blocks(self):
        values = list(self.window.profile_combo["values"])
        self.assertIn(COMBO_LABEL, values)
        self.assertIn(CHAIN_LABEL, values)
        # 方案下拉顺序（C31，2026-11-27 用户指定）：一键生成 → 全流程 → 合并项 →
        # 商品基础数据 → 获取价格数据 → 上传价格数据 → 自定义SKU → 物流数据。
        self.assertEqual(values, list(PROFILE_ORDER))

        self._open_combo_page()
        self.assertEqual(self.window._active_profile_label, COMBO_LABEL)
        self.assertTrue(self.window._profile_pages[COMBO_LABEL].winfo_ismapped())
        # 两个任务读同一个选品表，所以只有一行共用 A：① 2 行 + ② 2 行 + 共用 1 行。
        expected = (
            (SKU_LABEL, "source"), (SKU_LABEL, "target"), (SKU_LABEL, "output"),
            (SHIP_LABEL, "target"), (SHIP_LABEL, "output"),
        )
        self.assertEqual(set(self.window._combo_entries), set(expected))
        for label, kind in expected:
            entry = self.window._combo_entries[(label, kind)]
            self.assertTrue(entry.winfo_viewable(), f"{label}/{kind}")

        # 每一行绑定的是对应方案的变量，不存在第二套路径。
        for label, kind in expected:
            entry = self.window._combo_entries[(label, kind)]
            self.assertEqual(entry.cget("textvariable"), str(self.window._profile_path_vars[label][kind]))

    def test_all_path_rows_share_one_grid_column(self):
        """五行路径框必须同父、同 x、同宽：否则 A 行会左移一个标签字宽（12px）。

        各自套一层 Frame 时 grid 只在容器内部共享列宽，各行标签宽度差多少，输入框
        就错位多少：T117 之前 A 行「文件 A（源数据）」比 B 行少一个字（12px）；
        T120 起合并页 ① 的 B 行（现名「文件 B（自定义模板）」，C30 改名后仍是
        129px）又比 A 行宽 12px。两次都是这条不变量在兜底——所以「五行同属一张
        grid」跟文案无关，不要因为某次等宽就拆开。
        """
        self._open_combo_page()
        page = self.window._profile_pages[COMBO_LABEL]
        entries = list(self.window._combo_entries.values())
        self.assertEqual(len(entries), 5)
        for entry in entries:
            self.assertIs(entry.master, page, "五行必须画在同一张 grid 上")
        lefts = {entry.winfo_x() for entry in entries}
        widths = {entry.winfo_width() for entry in entries}
        self.assertEqual(len(lefts), 1, f"左边缘不一致：{sorted(lefts)}")
        self.assertEqual(len(widths), 1, f"宽度不一致：{sorted(widths)}")
        self.assertGreater(lefts.pop(), 0, "标签列宽度不能为 0")
        self.assertGreater(widths.pop(), 200, "输入框被挤没了")

        # ② 标题右侧的折叠按钮与「浏览...」右边缘齐平（都贴页面右边界）
        toggle = self.window._combo_req05_toggle
        toggle_right = toggle.winfo_rootx() + toggle.winfo_width()
        browse = page.grid_slaves(row=0, column=2)[0]
        browse_right = browse.winfo_rootx() + browse.winfo_width()
        self.assertEqual(toggle_right, browse_right)

    def test_combo_page_keeps_controls_on_screen_at_min_size(self):
        self._open_combo_page()
        self.window.geometry("720x620")
        self.window.update()
        for key, entry in self.window._combo_entries.items():
            left = entry.winfo_rootx() - self.window.winfo_rootx()
            self.assertGreaterEqual(left, 0, key)
            self.assertLessEqual(left + entry.winfo_width(), self.window.winfo_width(), key)
        self.assertGreaterEqual(self.window.page_view.winfo_height(), 120, "页面区不应被压扁")
        self.assertFalse(self.window.log_window.is_open(), "处理记录默认收起，不占页面空间")
        self.assertTrue(self.window.page_scrollbar.winfo_manager(), "合并页在最小窗口下应出现滚动条")

    def test_single_profile_pages_do_not_scroll(self):
        for label in (SKU_LABEL, SHIP_LABEL):
            self.window._show_profile_page(label)
            for size in ("720x620", "880x680"):
                self.window.geometry(size)
                self.window.update()
                with self.subTest(label=label, size=size):
                    content = self.window._current_page().winfo_reqheight()
                    canvas_height = int(float(self.window.page_canvas.cget("height")))
                    self.assertGreaterEqual(
                        canvas_height, content - 6, "单方案页视口应贴合内容高度"
                    )
                    self.assertFalse(self.window.page_scrollbar.winfo_manager())
                    self.assertGreaterEqual(self.window.page_view.winfo_height(), 120)

    def test_constants_panel_starts_collapsed_and_shares_req05_vars(self):
        self._open_combo_page()
        self.assertFalse(self.window._combo_constants_expanded)
        self.assertFalse(self.window._combo_constants_panel.winfo_manager())
        self.assertIn("已填 0/3", self.window._combo_req05_toggle_var.get())

        self.window._combo_req05_toggle.invoke()
        self.window.update()
        self.assertTrue(self.window._combo_constants_expanded)
        self.assertTrue(self.window._combo_constants_panel.winfo_ismapped())
        for entry in self.window._combo_constant_controls:
            self.assertTrue(entry.winfo_viewable())

        req05 = self.window._profile_req05_vars[SHIP_LABEL]
        req05["shipping_template_id"].set("tpl-1")
        req05["fulfillment_center_id"].set("fc-2")
        self.window.update()
        self.assertIn("已填 2/3", self.window._combo_req05_toggle_var.get())
        self.assertEqual(self.window.req05_constants_count_var.get(), "已填 2/3")

        self.window._combo_req05_toggle.invoke()
        self.window.update()
        self.assertFalse(self.window._combo_constants_panel.winfo_manager())

    def test_combo_shared_source_always_overrides_the_shipping_one(self):
        a2 = self._touch("a2.xlsx")
        older = self._touch("a5.xls")
        p2 = self.window._profile_path_vars[SKU_LABEL]
        p5 = self.window._profile_path_vars[SHIP_LABEL]
        p5["source"].set(str(older))

        # 进合并页：两条 A 拉齐成共用 A，并在处理记录里留一行
        self._open_combo_page()
        self.assertEqual(p5["source"].get(), p2["source"].get())
        self.assertIn("已按共用文件 A 同步", self.window.log.get("1.0", "end"))

        # 改共用 A 立刻同步给物流
        p2["source"].set(str(a2))
        self.assertEqual(p5["source"].get(), str(a2))

        # 单方案页那一侧仍可直接写（保持独立），下次进页才会被拉齐
        p5["source"].set(str(older))
        self.assertEqual(p5["source"].get(), str(older))
        self.window._show_profile_page("商品基础数据")
        self.window.update()
        self.window._show_profile_page(COMBO_LABEL)
        self.window.update()
        self.assertEqual(p5["source"].get(), str(a2), "再次进入合并页时重新拉齐")

    def test_status_bar_and_missing_style_follow_the_shared_rows(self):
        """逐条填路径时状态栏与红框要自己跟上，不能等切页或重新进页。"""
        self._open_combo_page()
        self.assertIn("请补全文件 A", self.window.status_var.get())
        self.assertEqual(
            {entry.cget("style") for entry in self.window._combo_entries.values()},
            {"Missing.TEntry"},
        )

        self._fill_paths()
        self.window.update()
        self.assertEqual(self.window.status_var.get(), "就绪（两个方案将同时执行）")
        self.assertEqual(
            {entry.cget("style") for entry in self.window._combo_entries.values()},
            {"TEntry"},
        )

        # 清掉 ② 的 B：状态栏退回缺省文案，只有那一行变红。
        self.window._profile_path_vars[SHIP_LABEL]["target"].set("")
        self.window.update()
        self.assertEqual(self.window.status_var.get(), "请补全文件 A、两个方案的文件 B 和输出位置")
        missing = [
            key for key, entry in self.window._combo_entries.items()
            if entry.cget("style") == "Missing.TEntry"
        ]
        self.assertEqual(missing, [(SHIP_LABEL, "target")])

    def test_both_jobs_read_the_shared_source(self):
        """合并页只有一个 A：两个子进程拿到的 -SourcePath 必须是同一个文件。"""
        self._fill_paths(a5_name="a5-different.xls")
        self._open_combo_page()
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        try:
            self.assertEqual(worker.call_count, 2)
            sources = {}
            for call in worker.call_args_list:
                sources[call.kwargs["kwargs"]["job_id"]] = str(call.kwargs["args"][0])
            self.assertEqual(len(set(sources.values())), 1, sources)
            self.assertEqual(sources[SKU_LABEL], str(Path(self.temp.name) / "a2.xlsx"))
        finally:
            self.window._restore_idle_ui()

    def test_starting_uses_two_jobs_with_expected_profiles(self):
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        try:
            self.assertEqual(worker.call_count, 2)
            started = {}
            req05_kwargs = None
            for call in worker.call_args_list:
                thread_kwargs = call.kwargs
                label = thread_kwargs["kwargs"]["job_id"]
                started[label] = thread_kwargs["args"][4]
                if label == SHIP_LABEL:
                    req05_kwargs = thread_kwargs["kwargs"]
            self.assertEqual(started, {SKU_LABEL: "Req02", SHIP_LABEL: "Req05"})
            self.assertIn("shipping_template_id", req05_kwargs)
            self.assertTrue(self.window.running)
        finally:
            self.window._restore_idle_ui()

    def test_busy_state_disables_combo_controls(self):
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"):
            self.window.run_mapping()
            try:
                for control in self.window._combo_controls:
                    self.assertIn("disabled", control.state())
            finally:
                self.window._restore_idle_ui()
        for control in self.window._combo_controls:
            self.assertNotIn("disabled", control.state())

    def test_rejects_identical_outputs(self):
        self._fill_paths(out2="same.xlsx", out5="same.xlsx")
        self._open_combo_page()
        with patch("app.threading.Thread") as worker, patch(
            "app.MessageDialog.showwarning"
        ) as warning, patch.object(self.window.progress, "start") as spinner:
            self.window.run_mapping()
        worker.assert_not_called()
        spinner.assert_not_called()
        warning.assert_called_once()
        self.assertIn("两个方案的输出路径不能相同", warning.call_args.args[1])
        self.assertFalse(self.window.running)

    def test_rejects_output_used_as_other_source(self):
        # 直接设物流数据的输出 = 自定义SKU 的文件 A，构造「先后依赖」跨任务冲突。
        # 不通过改 source 触发（改 source 会按 C42 重算输出、把冲突消掉），
        # 而是直接 set output 变量，保留手填的冲突值。
        paths = self._fill_paths()
        self._open_combo_page()
        p5 = self.window._profile_path_vars[SHIP_LABEL]
        p5["output"].set(str(paths["a2"]))
        with patch("app.threading.Thread") as worker, patch(
            "app.MessageDialog.showwarning"
        ) as warning:
            self.window.run_mapping()
        worker.assert_not_called()
        # 跨任务检查：物流数据的输出被设为自定义SKU 的文件 A，属于先后依赖。
        message = warning.call_args.args[1]
        self.assertTrue("不能覆盖" in message or "先后依赖" in message, message)

    def test_existing_outputs_share_one_dialog(self):
        self._fill_paths()
        (Path(self.temp.name) / "out02.xlsx").touch()
        (Path(self.temp.name) / "out05.xlsx").touch()
        self._open_combo_page()
        with patch(
            "app.ParallelOutputModeDialog.ask",
            return_value={SKU_LABEL: "Replace", SHIP_LABEL: "AppendExisting"},
        ) as ask, patch("app.threading.Thread") as worker, patch.object(self.window.progress, "start"):
            self.window.run_mapping()
        try:
            ask.assert_called_once()
            entries = ask.call_args.args[1]
            self.assertEqual([label for label, _name in entries], [SKU_LABEL, SHIP_LABEL])
            modes = {
                call.kwargs["kwargs"]["job_id"]: call.kwargs["args"][5]
                for call in worker.call_args_list
            }
            self.assertEqual(modes, {SKU_LABEL: "Replace", SHIP_LABEL: "AppendExisting"})
        finally:
            self.window._restore_idle_ui()

    def test_cancel_existing_output_dialog_starts_nothing(self):
        self._fill_paths()
        (Path(self.temp.name) / "out02.xlsx").touch()
        self._open_combo_page()
        with patch("app.ParallelOutputModeDialog.ask", return_value=None), patch(
            "app.threading.Thread"
        ) as worker, patch.object(self.window.progress, "start") as spinner:
            self.window.run_mapping()
        worker.assert_not_called()
        spinner.assert_not_called()
        self.assertFalse(self.window.running)

    def test_partial_failure_keeps_successful_task_and_waits(self):
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), patch.object(
            self.window.progress, "stop"
        ), patch("app.CompletionDialog") as dialog:
            self.window.run_mapping()
            out2 = self.window._jobs[SKU_LABEL]["output"]
            self.window._finish_parallel(
                SKU_LABEL,
                {"success": True, "output": str(out2), "rowsRead": 3, "rowsWritten": 3},
                0,
            )
            self.assertTrue(self.window.running, "另一任务未结束时不得恢复界面")
            self.window._finish_parallel(SHIP_LABEL, {"success": False, "message": "模拟失败"}, 1)

        self.assertFalse(self.window.running)
        self.assertEqual(self.window.status_var.get(), "部分任务未完成")
        self.assertEqual(self.window._profile_last_outputs[SKU_LABEL], out2.resolve())
        self.assertIsNone(self.window._profile_last_outputs[SHIP_LABEL])
        dialog.assert_called_once()

    def test_any_failure_opens_log_even_when_last_task_succeeds(self):
        """先失败、后被另一任务成功收尾时，错误不能被静默掉（T130 缺陷 8）。

        结算只在「最后一个任务结束」时做，而旧代码用 `job["status"] == "failed"`
        判断是否把处理记录提到眼前——那个 `job` 正是最后完成的那一个。于是
        「① 失败、② 成功」这种最常见的部分失败，用户看不到任何错误。
        """
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), patch.object(
            self.window.progress, "stop"
        ), patch("app.CompletionDialog"), patch.object(self.window, "_auto_show_log") as auto_show:
            self.window.run_mapping()
            self.window._finish_parallel(SHIP_LABEL, {"success": False, "message": "模拟失败"}, 1)
            auto_show.assert_not_called()  # 还有任务在跑，尚未结算
            self.window._finish_parallel(
                SKU_LABEL,
                {"success": True, "output": str(self.window._jobs[SKU_LABEL]["output"]),
                 "rowsRead": 3, "rowsWritten": 3},
                0,
            )
        auto_show.assert_called_once()

    def test_ean_shortage_in_parallel_keeps_the_preserved_output(self):
        """C35：EAN 不足时前三个过程的结果已写入最终输出，并行路径也要能打开它。

        单页链任务（`_finish_chain`）一直有这条处理，并行路径此前只把
        `_profile_last_outputs` 清空，用户手里有可用的输出却打不开。
        """
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), patch.object(
            self.window.progress, "stop"
        ), patch("app.CompletionDialog"):
            self.window.run_mapping()
            preserved = self.window._jobs[SKU_LABEL]["output"]
            self.window._finish_parallel(
                SKU_LABEL,
                {"success": False, "errorCode": EAN_INSUFFICIENT_CODE, "message": "EAN 不足"},
                1,
            )
            self.window._finish_parallel(
                SHIP_LABEL,
                {"success": True, "output": str(self.window._jobs[SHIP_LABEL]["output"]),
                 "rowsRead": 1, "rowsWritten": 1},
                0,
            )
        self.assertEqual(self.window._profile_last_outputs[SKU_LABEL], Path(preserved).resolve())

    def test_combo_last_output_survives_page_trip(self):
        """组合页也要记住本页上次输出：切走再切回，打开输出位置按钮仍可用。"""
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), \
                patch.object(self.window.progress, "stop"), patch("app.CompletionDialog"):
            self.window.run_mapping()
            out2 = self.window._jobs[SKU_LABEL]["output"]
            out5 = self.window._jobs[SHIP_LABEL]["output"]
            self.window._finish_parallel(
                SKU_LABEL, {"success": True, "output": str(out2),
                            "rowsRead": 2, "rowsWritten": 2}, 0)
            self.window._finish_parallel(
                SHIP_LABEL, {"success": True, "output": str(out5),
                             "rowsRead": 3, "rowsWritten": 3}, 0)
        saved = self.window.last_output
        self.assertIsNotNone(saved)
        self.assertEqual(self.window._profile_last_outputs[COMBO_LABEL], saved)
        self.window._show_profile_page(SKU_LABEL)
        self.window._show_profile_page(COMBO_LABEL)
        self.assertEqual(self.window.last_output, saved)
        self.assertNotIn("disabled", self.window.open_output_button.state())

    def test_both_success_reports_combined_summary(self):
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), patch.object(
            self.window.progress, "stop"
        ), patch("app.CompletionDialog") as dialog:
            self.window.run_mapping()
            self.window._finish_parallel(
                SKU_LABEL, {"success": True, "output": str(self.window._jobs[SKU_LABEL]["output"]),
                            "rowsRead": 5, "rowsWritten": 5}, 0
            )
            self.window._finish_parallel(
                SHIP_LABEL, {"success": True, "output": str(self.window._jobs[SHIP_LABEL]["output"]),
                             "rowsRead": 7, "rowsWritten": 7}, 0
            )
        self.assertEqual(self.window.status_var.get(), "处理完成")
        summary = self.window.summary_var.get()
        self.assertIn(f"{SKU_LABEL} 写入 5 行", summary)
        self.assertIn(f"{SHIP_LABEL} 写入 7 行", summary)
        dialog.assert_called_once()

    def test_duplicate_finish_is_ignored(self):
        self._fill_paths()
        self._open_combo_page()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), patch.object(
            self.window.progress, "stop"
        ), patch("app.CompletionDialog") as dialog:
            self.window.run_mapping()
            payload = {"success": True, "output": str(self.window._jobs[SKU_LABEL]["output"]),
                       "rowsWritten": 1}
            self.window._finish_parallel(SKU_LABEL, payload, 0)
            self.window._finish_parallel(SKU_LABEL, payload, 0)
            self.assertEqual(self.window._jobs[SKU_LABEL]["status"], "done")
            self.assertTrue(self.window.running)
            dialog.assert_not_called()
            self.window._finish_parallel(SHIP_LABEL, {"success": False, "message": "x"}, 1)


class ComboSettingsTests(unittest.TestCase):
    """合并方案项的持久化：last_profile 与旧的并行开关。"""

    def _build(self, payload):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        settings = Path(temp.name) / "settings.json"
        settings.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        window = ShelfAssistant(settings_path=settings)
        self.addCleanup(lambda: window.winfo_exists() and tk.Tk.destroy(window))
        window.geometry("+4000+4000")
        window.update()
        return window, settings

    def test_startup_opens_first_profile_even_when_last_profile_is_combo(self):
        """C28：配置里记着上次在合并页也不恢复，启动固定停在方案顺序第一页。"""
        window, _settings = self._build({"version": 2, "last_profile": COMBO_CODE, "profiles": {}})
        self.assertEqual(window._active_profile_label, PROFILE_ORDER[0])
        self.assertEqual(window.profile_var.get(), PROFILE_ORDER[0])

    def test_legacy_parallel_flag_no_longer_moves_to_combo_page(self):
        """旧的 `parallel_req05` 迁移随 C28 失效：页面不再由配置决定，键下次保存自然消失。"""
        window, settings = self._build({
            "version": 2,
            "last_profile": "Req02",
            "profiles": {"Req02": {"parallel_req05": True, "source": "", "target": "", "output": ""}},
        })
        self.assertEqual(window._active_profile_label, PROFILE_ORDER[0])
        window._mark_paths_dirty(SKU_LABEL)
        window._save_paths()
        self.assertNotIn("parallel_req05", settings.read_text(encoding="utf-8"))

    def test_saving_on_combo_page_writes_combo_code(self):
        window, settings = self._build({"version": 2, "last_profile": "Req02", "profiles": {}})
        window._show_profile_page(COMBO_LABEL)
        window.profile_var.set(SKU_LABEL)
        window._show_profile_page(SKU_LABEL)
        window._mark_paths_dirty(SKU_LABEL)
        window._save_paths()
        saved = json.loads(settings.read_text(encoding="utf-8"))
        self.assertEqual(saved["last_profile"], "Req02")
        self.assertNotIn("parallel_req05", json.dumps(saved))

        window._show_profile_page(COMBO_LABEL)
        window._mark_paths_dirty(SKU_LABEL)
        window._save_paths()
        saved = json.loads(settings.read_text(encoding="utf-8"))
        self.assertEqual(saved["last_profile"], COMBO_CODE)


if __name__ == "__main__":
    unittest.main()
