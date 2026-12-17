"""「上架全流程」串联方案（选品 → 价格计算 → 价格信息 → EAN 分配）的界面与编排测试。

覆盖点：
  · 方案下拉新增「上架全流程」项（末项），链页字段齐全（A / 上架模板 B /
    文件 C / 价格计算模板 B / 输出文件 / 统一导出范围）；
  · 就绪状态要求 A、上架模板 B、文件 C、价格计算模板 B 与最终输出五项齐备；
  · 输出文件默认 = 文件 D 的文件名 + 文件 A 目录（与模板同名，与店铺名无关）；
  · A 与 D 同目录（真实布局 `文件/01/`）时默认输出自动加「_已填充」避免撞模板；
    手填的输出撞上 D 时开跑前必须拒绝；
  · 三个映射步骤的 mapper 命令行参数构造正确（含 -WriteStartRow 与常量）；
  · 第④步的 excel_ean.ps1 参数取第①步的 writeStartRow / rowsWritten；
  · 三步全成功与中途失败的汇总逻辑，以及 EAN 不足时的专用提示。
"""

import json
import os
import stat
import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from tkinter import ttk
from unittest.mock import MagicMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def _fake_popen(stdout, stderr="", returncode=0):
    """仿 _run_subprocess_with_timeout 用到的 Popen 实例：communicate + returncode + poll。"""
    proc = MagicMock()
    proc.communicate.return_value = (stdout, stderr)
    proc.returncode = returncode
    proc.poll.return_value = returncode
    return proc
from app import (  # noqa: E402
    CHAIN_EAN_LABEL,
    CHAIN_LABEL,
    CONSTANTS_WINDOW_SIZE,
    EAN_INSUFFICIENT_MESSAGE,
    MAINLINE_CONSTANT_FIELDS,
    REQ04_UNIT_FIELDS,
    ShelfAssistant,
    filled_output_name,
)

MAINLINE_LABEL = "商品基础数据"
REQ03_LABEL = "获取价格数据"
REQ04_LABEL = "上传价格数据"


class ChainFlowTests(unittest.TestCase):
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

    def _touch(self, name):
        path = Path(self.temp.name) / name
        path.touch()
        return path

    def _open_chain_page(self):
        self.window._show_profile_page(CHAIN_LABEL)
        self.window.update()

    def _fill_chain_paths(self):
        # 默认「模板放在独立模板目录」：A 在任务目录（011/日期）、D 在 模板/，
        # 二者不重叠，因此默认输出落在 A 目录时不会与 D 撞名。真实同目录布局另由
        # _fill_chain_paths_same_directory 覆盖（那条路径才是 C37 校验的触发条件）。
        task_dir = Path(self.temp.name) / "011" / "1127"
        tpl_dir = Path(self.temp.name) / "模板"
        task_dir.mkdir(parents=True, exist_ok=True)
        tpl_dir.mkdir(parents=True, exist_ok=True)
        a = task_dir / "选品.xls"
        a.touch()
        template = tpl_dir / "QiDianSi商品上架模板.xlsx"
        template.touch()
        ean = self._touch("WAL_EAN.xlsx")
        price_target = tpl_dir / "QiDianSi沃尔玛价格计算.xls"
        price_target.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(a))
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(template))
        self.window.chain_ean_var.set(str(ean))
        self.window._profile_path_vars[REQ03_LABEL]["target"].set(str(price_target))
        self.window.update()
        return {"a": a, "template": template, "ean": ean, "price_target": price_target}

    def test_chain_entry_exists_and_page_builds(self):
        self._open_chain_page()
        self.assertEqual(self.window._active_profile_label, CHAIN_LABEL)
        self.assertTrue(self.window._profile_pages[CHAIN_LABEL].winfo_ismapped())
        # 链页字段：A（初始数据）、B（价格模板）、C（EAN）、D（上架模板）、输出文件。
        expected = {"source", "target", "ean", "price_target", "final_output"}
        self.assertEqual(set(self.window._chain_entries), expected)

    def test_chain_blank_paths_report_missing_not_folder(self):
        """空白路径必须报「未填写」：`Path("")` 是当前目录，不能误报成文件夹。"""
        self._open_chain_page()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set("")
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set("")
        self.window._profile_path_vars[REQ03_LABEL]["target"].set("")
        self.window.chain_ean_var.set("")
        self.window.chain_final_output_var.set("")
        self.window.update()
        with patch("app.MessageDialog.showwarning") as warning, \
                patch("app.threading.Thread") as thread:
            self.window._run_chain_mapping()
        warning.assert_called_once()
        thread.assert_not_called()
        detail = warning.call_args.args[1]
        self.assertIn("未填写路径", detail)
        self.assertNotIn("该路径是文件夹", detail)

    def test_chain_bare_output_name_gets_template_suffix(self):
        """手填的输出名不带扩展名时，开跑前补上文件 D 的扩展名。

        第④步按「路径存在」打开输出文件；不补会在前三步跑完后才报
        「输出文件不存在」。
        """
        self._open_chain_page()
        self._fill_chain_paths()
        bare = Path(self.temp.name) / "结果"
        self.window.chain_final_output_var.set(str(bare))
        self.window.update()
        try:
            with patch("app.MessageDialog.showwarning") as warning, \
                    patch("app.threading.Thread") as thread:
                self.window._run_chain_mapping()
            warning.assert_not_called()
            thread.assert_called_once()
            self.assertEqual(self.window.chain_final_output_var.get(), str(bare) + ".xlsx")
        finally:
            self.window._restore_idle_ui()

    def test_chain_rejects_output_extension_not_matching_template(self):
        """输出扩展名必须跟随文件 D：否则第③步才失败，前两步白跑。"""
        self._open_chain_page()
        self._fill_chain_paths()
        self.window.chain_final_output_var.set(str(Path(self.temp.name) / "结果.csv"))
        with patch("app.MessageDialog.showwarning") as warning, \
                patch("app.threading.Thread") as thread:
            self.window._run_chain_mapping()
        thread.assert_not_called()
        detail = warning.call_args.args[1]
        self.assertIn("扩展名必须与文件 D", detail)

    def test_chain_rows_run_in_alphabetical_order(self):
        """五行从上到下必须是 A→B（价格）→C→D（上架模板）→输出文件。"""
        self._open_chain_page()
        page = self.window._profile_pages[CHAIN_LABEL]
        rows = {}
        for key, entry in self.window._chain_entries.items():
            info = entry.grid_info()
            self.assertEqual(str(info.get("in")), str(page), f"{key} 应直接画在链页上")
            rows[key] = int(info["row"])
        order = sorted(rows, key=lambda key: rows[key])
        self.assertEqual(
            order, ["source", "price_target", "ean", "target", "final_output"],
            "行序应为 A → B（价格模板）→ C（EAN）→ D（上架模板）→ 输出文件",
        )
        # 每一行左侧的标签文字也要对得上，避免只调了行号忘了文案。
        labels = {}
        for key, entry in self.window._chain_entries.items():
            row = int(entry.grid_info()["row"])
            label_widget = [
                child for child in page.winfo_children()
                if isinstance(child, ttk.Label)
                and str(child.grid_info().get("row", "")) == str(row)
                and str(child.grid_info().get("column", "")) == "0"
            ]
            self.assertEqual(len(label_widget), 1, f"{key} 行应有且只有一个标签")
            labels[key] = label_widget[0].cget("text")
        self.assertEqual(labels["source"], "文件 A（初始数据）")
        self.assertEqual(labels["price_target"], "文件 B（价格模板）")
        self.assertEqual(labels["ean"], CHAIN_EAN_LABEL)
        self.assertEqual(labels["target"], "文件 D（上架模板）")
        self.assertEqual(labels["final_output"], "输出文件")

    def test_chain_page_keeps_single_separator_above_range(self):
        """输入行与「输出文件」之间不再画横线，只剩「输出文件 → 导出范围」那一条。"""
        self._open_chain_page()
        page = self.window._profile_pages[CHAIN_LABEL]
        separators = [
            child for child in page.winfo_children() if isinstance(child, ttk.Separator)
        ]
        self.assertEqual(len(separators), 1, "链页应只剩一条分隔线")
        output_row = int(self.window._chain_entries["final_output"].grid_info()["row"])
        self.assertEqual(int(separators[0].grid_info()["row"]), output_row + 1)

    def test_chain_page_exposes_two_group_constants_view(self):
        """链页要看得到「常量列」按钮，弹窗里两组常量各占一块，第一组一屏可见。"""
        self._open_chain_page()
        self.assertTrue(self.window.mainline_constants_view_button.winfo_manager())
        self.assertTrue(self.window.mainline_constants_count_label.winfo_manager())
        self.assertEqual(
            self.window.chain_constants_count_var.get(),
            "商品基础数据 已填 0/22 · 上传价格数据 已填 0/4",
        )
        self.assertEqual(
            str(self.window.mainline_constants_count_label.cget("text")),
            "商品基础数据 已填 0/22 · 上传价格数据 已填 0/4",
        )

        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertTrue(self.window.constants_window.is_open())
        self.assertEqual(self.window.constants_window.title(), f"常量列 — {CHAIN_LABEL}")
        self.assertTrue(self.window.chain_constants_panel.winfo_ismapped())
        for label, panel in self.window._constants_panels().items():
            if label != CHAIN_LABEL:
                self.assertFalse(panel.winfo_ismapped(), label)

        # 两组各自的字段齐全，分组标题写明项数与写入目标。
        self.assertEqual(len(self.window.chain_mainline_controls), len(MAINLINE_CONSTANT_FIELDS))
        self.assertEqual(len(self.window.chain_req04_controls), len(REQ04_UNIT_FIELDS))
        self.assertTrue(all(
            "disabled" not in control.state() for control in self.window.chain_constant_controls
        ))
        titles = [
            child.cget("text")
            for child in self.window.chain_constants_inner.winfo_children()
            if isinstance(child, ttk.LabelFrame)
        ]
        self.assertEqual(len(titles), 2)
        self.assertIn("商品基础数据", titles[0])
        self.assertIn("上传价格数据", titles[1])
        self.assertIn(str(len(MAINLINE_CONSTANT_FIELDS)), titles[0])
        self.assertIn(str(len(REQ04_UNIT_FIELDS)), titles[1])
        # 窗口高度按「第一组 22 项刚好完整可见」定：最后一行不能被窗口底边裁掉。
        canvas = self.window.chain_constants_canvas
        last_mainline = self.window.chain_mainline_controls[-1]
        self.assertLess(
            last_mainline.winfo_rooty() + last_mainline.winfo_height() - canvas.winfo_rooty(),
            canvas.winfo_height(),
            "第一组最后一行必须在窗口内完整可见",
        )
        # 两组合计高于画布，第二组要靠内部滚动看全（这正是本次要的滑窗）。
        self.assertGreater(
            self.window.chain_constants_inner.winfo_reqheight(),
            canvas.winfo_height(),
            "内容应高于画布，否则滚动条只是个摆设",
        )
        canvas.yview_moveto(1.0)
        self.window.update()
        last_req04 = self.window.chain_req04_controls[-1]
        self.assertLessEqual(
            last_req04.winfo_rooty() + last_req04.winfo_height() - canvas.winfo_rooty(),
            canvas.winfo_height(),
            "滚到底时第二组最后一行也要完整可见",
        )
        self.window.mainline_constants_view_button.invoke()
        self.window.update()

    def test_chain_constants_window_is_sized_to_the_first_group(self):
        """弹窗宽度与商品基础数据一致，高度落在「第一组占满、第二组不露」这一档。"""
        self._open_chain_page()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        dialog = self.window.constants_window
        self.assertEqual(dialog.winfo_width(), CONSTANTS_WINDOW_SIZE["商品基础数据"][0])
        self.assertEqual(dialog.winfo_height(), 560)
        # 打开时停在顶部：① 组边框底完整可见，② 组一行都不许露出来。
        canvas = self.window.chain_constants_canvas
        groups = [
            child for child in self.window.chain_constants_inner.winfo_children()
            if isinstance(child, ttk.LabelFrame)
        ]
        first_bottom = groups[0].winfo_rooty() + groups[0].winfo_height() - canvas.winfo_rooty()
        second_top = groups[1].winfo_rooty() - canvas.winfo_rooty()
        self.assertLessEqual(first_bottom, canvas.winfo_height(), "第一组边框底必须完整可见")
        self.assertGreater(second_top, canvas.winfo_height(), "第二组不能露出任何一条边")
        self.window.mainline_constants_view_button.invoke()
        self.window.update()

    def test_chain_constants_scroll_resets_to_top(self):
        """滚到底后关掉重开、或切到别的方案再切回，都从顶部开始。"""
        self._open_chain_page()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        canvas = self.window.chain_constants_canvas

        canvas.yview_moveto(1.0)
        self.window.update()
        self.assertGreater(canvas.yview()[0], 0.1, "先确认确实滚下去了")

        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertAlmostEqual(canvas.yview()[0], 0.0, places=6, msg="重开应回到顶部")

        canvas.yview_moveto(1.0)
        self.window.update()
        self.window.profile_var.set(REQ04_LABEL)
        self.window.update()
        self.window.profile_var.set(CHAIN_LABEL)
        self.window.update()
        self.assertAlmostEqual(canvas.yview()[0], 0.0, places=6, msg="切回应回到顶部")

    def test_chain_constant_entries_share_the_single_profile_values(self):
        """链页那套输入框与两个单方案页绑同一份变量：改一处，三处同步。"""
        self._open_chain_page()
        self.window.mainline_constants_view_button.invoke()
        self.window.update()

        mainline_entry = self.window.chain_mainline_controls[0]
        mainline_entry.delete(0, "end")
        mainline_entry.insert(0, "CoffeeMaker")
        req04_entry = self.window.chain_req04_controls[0]
        req04_entry.delete(0, "end")
        req04_entry.insert(0, "cm")
        self.window.update()

        mainline_key = list(MAINLINE_CONSTANT_FIELDS)[0]
        req04_key = list(REQ04_UNIT_FIELDS)[0]
        self.assertEqual(self.window._mainline_constant_vars[mainline_key].get(), "CoffeeMaker")
        self.assertEqual(self.window._req04_unit_vars[req04_key].get(), "cm")
        self.assertEqual(self.window.mainline_constant_controls[0].get(), "CoffeeMaker")
        self.assertEqual(self.window.req04_constant_controls[0].get(), "cm")
        self.assertEqual(
            self.window.chain_constants_count_var.get(),
            "商品基础数据 已填 1/22 · 上传价格数据 已填 1/4",
        )
        # 运行参数读的是同一份变量，链式第①③步自然带上这里填的值。
        self.assertEqual(
            {k: v.get().strip() for k, v in self.window._mainline_constant_vars.items()}[mainline_key],
            "CoffeeMaker",
        )

        # 收起弹窗后按钮转为「待填」高亮，再打开即恢复常态。
        self.window.mainline_constants_view_button.invoke()
        self.window.update()
        self.assertEqual(str(self.window.mainline_constants_view_button["style"]), "MainlineAttention.TButton")

    def test_constant_count_label_follows_the_active_profile(self):
        """工具条计数不再固定挂主线：物流页显示 3 项、链页显示两组。"""
        self._open_chain_page()
        self.assertIn("上传价格数据", str(self.window.mainline_constants_count_label.cget("text")))
        self.window.profile_var.set(REQ04_LABEL)
        self.window.update()
        self.assertFalse(self.window.chain_constants_panel.winfo_ismapped())
        self.assertEqual(str(self.window.mainline_constants_count_label.cget("text")), "已填 0/4")
        self.window.profile_var.set("物流数据")
        self.window.update()
        self.assertEqual(str(self.window.mainline_constants_count_label.cget("text")), "已填 0/3")
        self.window.profile_var.set(CHAIN_LABEL)
        self.window.update()
        self.assertEqual(
            str(self.window.mainline_constants_count_label.cget("text")),
            "商品基础数据 已填 0/22 · 上传价格数据 已填 0/4",
        )

    def test_chain_ready_status_requires_all_fields(self):
        self._open_chain_page()
        self.assertIn("请补全", self.window.status_var.get())
        # 空着时 C（EAN）与 B（价格模板）也要标红，和 A / D 的缺项提示一致。
        self.assertIn("Missing", str(self.window._chain_entries["ean"].cget("style")))
        self.assertIn("Missing", str(self.window._chain_entries["price_target"].cget("style")))
        self._fill_chain_paths()
        self.assertEqual(self.window.status_var.get(), "就绪（四个过程将顺序执行）")
        self.assertNotIn("Missing", str(self.window._chain_entries["price_target"].cget("style")))
        # 清空文件 C 后回到未就绪：EAN 是第④步的硬前提。
        self.window.chain_ean_var.set("")
        self.window.update()
        self.assertIn("请补全", self.window.status_var.get())
        self.window.chain_ean_var.set(str(Path(self.temp.name) / "WAL_EAN.xlsx"))
        # 清空文件 B（价格模板）后同样回到未就绪。
        self.window._profile_path_vars[REQ03_LABEL]["target"].set("")
        self.window.update()
        self.assertIn("请补全", self.window.status_var.get())
        self.assertIn("Missing", str(self.window._chain_entries["price_target"].cget("style")))

    def test_chain_final_output_gets_the_same_missing_style(self):
        """「输出文件」也要参与缺项橙框，不能停在 ttk 默认样式（C29）。

        这一行用 register=False 创建，既不在 _path_vars 的遍历里，也不在链页的
        两个特例里，于是长期显示成「四行橙框 + 最后一行灰框」。自动填默认值又
        发生在 _mark_paths_dirty 的刷新之后，所以即便补进特例也还要一条变量回调，
        否则文件 D 填好、输出名已经自动带上，边框却还是橙的。
        """
        self._open_chain_page()
        entry = self.window._chain_entries["final_output"]
        self.assertEqual(str(entry.cget("style")), "Missing.TEntry")
        self._fill_chain_paths()
        self.assertTrue(self.window.chain_final_output_var.get())
        self.assertEqual(str(entry.cget("style")), "TEntry")
        # 清空后回到缺项样式，状态栏也不能再报「就绪」。
        self.window.chain_final_output_var.set("")
        self.assertEqual(str(entry.cget("style")), "Missing.TEntry")
        self.assertIn("请补全", self.window.status_var.get())

    def test_chain_default_final_output_name(self):
        self._open_chain_page()
        paths = self._fill_chain_paths()
        # 最终输出名 = 模板（文件 D）主名 + 「_已填充」，落在文件 A（初始数据）目录。
        final_name = "QiDianSi商品上架模板_已填充.xlsx"
        expected = str(paths["a"].with_name(final_name))
        self.assertEqual(self.window.chain_final_output_var.get(), expected)

    def test_chain_final_output_ignores_store_name(self):
        self._open_chain_page()
        paths = self._fill_chain_paths()
        # 最终输出名由模板名派生，与店铺名无关（旧版曾用「日期+店铺名」命名）。
        self.window._active_path_memory = "奇点店铺"
        self.window.chain_final_output_var.set("")  # 清空后触发默认重填
        self.window._update_chain_final_output()
        final_name = "QiDianSi商品上架模板_已填充.xlsx"
        expected = str(paths["a"].with_name(final_name))
        self.assertEqual(self.window.chain_final_output_var.get(), expected)

    def test_chain_final_output_follows_new_template(self):
        self._open_chain_page()
        paths = self._fill_chain_paths()
        self.assertEqual(
            Path(self.window.chain_final_output_var.get()).name,
            "QiDianSi商品上架模板_已填充.xlsx",
        )
        # 换文件 D（上架模板）：自动生成的最终输出名要跟着改，否则会写到旧名字。
        new_template = paths["template"].with_name("QiDianSi物流模板.xlsx")
        new_template.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(new_template))
        self.window._update_chain_final_output()
        self.assertEqual(
            self.window.chain_final_output_var.get(),
            str(paths["a"].with_name("QiDianSi物流模板_已填充.xlsx")),
        )

    def test_chain_final_output_follows_source_even_when_manual(self):
        """换 D 只让派生值改名（手填值保留）；换 A 时强制跟随（C42）。"""
        self._open_chain_page()
        paths = self._fill_chain_paths()
        manual = paths["a"].with_name("我指定的最终输出.xlsx")
        self.window.chain_final_output_var.set(str(manual))
        self.window.update()
        new_template = paths["template"].with_name("另一个上架模板.xlsx")
        new_template.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(new_template))
        self.window._update_chain_final_output()
        self.assertEqual(self.window.chain_final_output_var.get(), str(manual), "换 D 不应冲掉手填值")

        # 换 A：强制重算为「新 A 目录 + 文件 D 主名_已填充」。
        new_a = Path(self.temp.name) / "012" / "选品.xls"
        new_a.parent.mkdir(parents=True, exist_ok=True)
        new_a.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(new_a))
        self.window._update_chain_final_output(force=True)
        self.assertEqual(
            self.window.chain_final_output_var.get(),
            str(new_a.parent / "另一个上架模板_已填充.xlsx"),
        )

    def test_chain_step_command_builds_write_start_and_constants(self):
        step = {
            "name": "③ 上传价格数据", "profile": "Req04",
            "source": Path("middle.xls"), "target": Path("template.xlsx"),
            "output": Path("final.xlsx"), "output_mode": "AppendExisting",
            "row_mode": "Visible",
            "constants": {"AssembledProductDepthUnit": "cm"},
            "write_start_row": 7,
        }
        with patch("app.subprocess.Popen", return_value=_fake_popen(
                json.dumps({"success": True, "rowsWritten": 306}))) as run:
            payload, code = self.window._run_chain_step(step)
        self.assertEqual(code, 0)
        self.assertTrue(payload["success"])
        command = run.call_args[0][0]
        self.assertIn("-WriteStartRow", command)
        self.assertEqual(command[command.index("-WriteStartRow") + 1], "7")
        self.assertIn("-Req04UnitConstantsBase64", command)
        self.assertIn("-OutputMode", command)
        self.assertIn("AppendExisting", command)

    def test_chain_worker_backfills_write_start_from_first_step(self):
        # 三步结果：第①步 writeStartRow=7，第③步应被回填为 7。
        step1 = {"name": "①", "profile": "Mainline", "write_start_row": None}
        payload1 = {"success": True, "writeStartRow": 7}
        step2 = {"name": "②", "profile": "Req03", "write_start_row": None}
        payload2 = {"success": True, "writeStartRow": 2}
        step3 = {"name": "③", "profile": "Req04", "write_start_row": None}
        payload3 = {"success": True, "writeStartRow": 7}

        captured_steps = []

        def fake_step(step):
            captured_steps.append(dict(step))
            idx = len(captured_steps)
            return [payload1, payload2, payload3][idx - 1], 0

        with patch.object(self.window, "_run_chain_step", side_effect=fake_step):
            with patch.object(self.window, "_schedule_chain_log"):
                with patch.object(self.window, "after", side_effect=lambda *a: None):
                    self.window._run_chain_worker([step1, step2, step3], Path("final.xlsx"), Path("middle.xls"))
        # 第③步的 write_start_row 应被回填为第①步的 writeStartRow=7。
        self.assertEqual(captured_steps[2]["write_start_row"], 7)

    def test_finish_chain_success_summary(self):
        results = [
            ({"name": "① 商品基础数据"}, {"success": True, "rowsRead": 306, "rowsWritten": 306}, 0),
            ({"name": "② 获取价格数据"}, {"success": True, "rowsRead": 306, "rowsWritten": 306}, 0),
            ({"name": "③ 上传价格数据"}, {"success": True, "rowsRead": 306, "rowsWritten": 306}, 0),
        ]
        with patch.object(self.window, "_restore_idle_ui"):
            with patch.object(self.window, "_write_log"):
                with patch("app.CompletionDialog"):
                    self.window._finish_chain(results, Path("final.xlsx"), Path("middle.xls"))
        self.assertEqual(self.window.status_var.get(), "处理完成")
        self.assertIsNotNone(self.window._profile_last_outputs[CHAIN_LABEL])

    def test_finish_chain_failure_reports_step(self):
        results = [
            ({"name": "① 商品基础数据"}, {"success": True, "rowsWritten": 306}, 0),
            ({"name": "② 获取价格数据"}, {"success": False, "message": "价格计算失败", "stage": "写入获取价格数据"}, 1),
            ({"name": "③ 上传价格数据"}, {"success": False, "message": "未执行"}, 1),
        ]
        with patch.object(self.window, "_restore_idle_ui"):
            with patch.object(self.window, "_write_log"):
                with patch.object(self.window, "_auto_show_log"):
                    with patch("app.MessageDialog.showerror"):
                        self.window._finish_chain(results, Path("final.xlsx"), Path("middle.xls"))
        self.assertEqual(self.window.status_var.get(), "处理失败")
        self.assertIsNone(self.window._profile_last_outputs[CHAIN_LABEL])

    def _fill_chain_paths_same_directory(self, *, price_in_same_dir=False, template_in_same_dir=True):
        """真实布局 `文件\\01\\`：文件 A 与文件 D（可选：价格模板）放在同一个文件夹。

        这种布局下 `_update_chain_final_output` 的默认输出（A 目录 + D 文件名）
        正好等于 D 本身——原测试一律把模板放进独立 `模板/` 子目录，因此长期
        绕开了这条路径（C37）。`price_in_same_dir=True` 时价格模板也进同一个
        文件夹，用于验证「中间产物撞价格模板」这条单独的分支。
        """
        folder = Path(self.temp.name) / "01"
        folder.mkdir(parents=True, exist_ok=True)
        tpl_dir = Path(self.temp.name) / "模板"
        tpl_dir.mkdir(parents=True, exist_ok=True)
        a = folder / "A模板01.xls"
        a.touch()
        template = (folder if template_in_same_dir else tpl_dir) / "B模板01.xlsx"
        template.touch()
        price_target = (folder if price_in_same_dir else tpl_dir) / "XPY沃尔玛价格计算.xls"
        price_target.touch()
        ean = self._touch("WAL_EAN.xlsx")
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(a))
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(template))
        self.window._profile_path_vars[REQ03_LABEL]["target"].set(str(price_target))
        self.window.chain_ean_var.set(str(ean))
        self.window.chain_final_output_var.set("")
        self.window._update_chain_final_output()
        self.window.update()
        return {"a": a, "template": template, "ean": ean, "price_target": price_target}

    def test_chain_default_output_auto_deconflicts_in_same_directory(self):
        """A 与 D 同目录时，默认输出自动改为「<模板名>_已填充」，不再撞模板。

        用户裁决（2026-12-11）：派生值撞上输入文件时自动改名，而不是报错让用户
        手改。手填的输出撞上输入仍照 C37 拦截（见下方用例）。
        """
        self._open_chain_page()
        paths = self._fill_chain_paths_same_directory()
        # 派生值不再等于 D：自动加了 _已填充 后缀，且仍落在 A 目录。
        final = Path(self.window.chain_final_output_var.get())
        self.assertNotEqual(final.resolve(), paths["template"].resolve())
        self.assertEqual(final.name, "B模板01_已填充.xlsx")
        self.assertEqual(final.parent, paths["template"].parent)

    def test_chain_rejects_manual_output_equal_to_template(self):
        """手填的输出 == 文件 D 时仍须在开跑前拒绝，并点名是哪一个输入（C37）。"""
        self._open_chain_page()
        paths = self._fill_chain_paths_same_directory()
        # 用户手填：把输出改回模板本身（绕过自动去冲突）。
        self.window.chain_final_output_var.set(str(paths["template"]))
        self.window.update()
        self.assertEqual(
            Path(self.window.chain_final_output_var.get()).resolve(),
            paths["template"].resolve(),
        )
        with patch("app.MessageDialog.showwarning") as warning:
            with patch.object(self.window, "_auto_show_log"):
                with patch("app.threading.Thread") as thread:
                    self.window._run_chain_mapping()
        thread.assert_not_called()
        message = warning.call_args[0][1]
        self.assertIn("不能覆盖", message)
        self.assertIn("文件 D（上架模板）", message)

    def test_chain_middle_output_gets_filled_suffix(self):
        """C43：中间产物名带「_已填充」，A 与价格模板同目录也不再覆盖模板。

        旧规则下中间产物 = A 目录 + 价格模板名，两者同目录时它正好等于模板本身，
        第②步会把价格模板写坏，只能在开跑前拦下并要求用户挪文件。改成一律带后缀
        后这种重合在结构上不存在，这条拦截对正常流程不再触发。
        """
        self._open_chain_page()
        paths = self._fill_chain_paths_same_directory(
            price_in_same_dir=True, template_in_same_dir=False
        )
        middle = paths["a"].parent / filled_output_name(paths["price_target"])
        self.assertNotEqual(middle.resolve(), paths["price_target"].resolve())
        self.assertEqual(middle.name, "XPY沃尔玛价格计算_已填充.xls")
        with patch.object(self.window, "_auto_show_log"):
            with patch("app.threading.Thread") as thread:
                self.window._run_chain_mapping()
        thread.assert_called_once()

    def test_chain_rejects_middle_output_collision(self):
        """兜底：价格模板本身已叫「X_已填充」时，幂等会让中间产物撞上它，必须拦。

        这是「不叠加后缀」这条幂等规则的唯一副作用：模板主名已带后缀 → 中间产物
        与模板同名。此时仍按 C37 在开跑前拦下并点名是哪个输入。
        """
        self._open_chain_page()
        paths = self._fill_chain_paths_same_directory(
            price_in_same_dir=True, template_in_same_dir=False
        )
        collide = paths["price_target"].with_name("XPY沃尔玛价格计算_已填充.xls")
        collide.touch()
        self.window._profile_path_vars[REQ03_LABEL]["target"].set(str(collide))
        self.window.update()
        with patch("app.MessageDialog.showwarning") as warning:
            with patch.object(self.window, "_auto_show_log"):
                with patch("app.threading.Thread") as thread:
                    self.window._run_chain_mapping()
        thread.assert_not_called()
        message = warning.call_args[0][1]
        self.assertIn("中间产物", message)
        self.assertIn("文件 B（价格模板）", message)

    def test_output_entry_double_click_uses_the_entries_own_variable(self):
        """链页输出框双击要打开链页的输出，不能打开主线输出。

        `_profile_path_vars[CHAIN_LABEL]` 与「商品基础数据」是同一个字典对象，
        所以 `self.output_var` 在链页指向主线的输出——原先双击链页输出框会打开
        主线输出所在目录。现在由 `_file_row` 把该行变量一起绑进回调。
        """
        self._open_chain_page()
        self._fill_chain_paths()
        chain_output = Path(self.window.chain_final_output_var.get())
        chain_output.touch()
        main_output = self._touch("main_out.xlsx")
        self.window._profile_path_vars[MAINLINE_LABEL]["output"].set(str(main_output))
        with patch.object(self.window, "_open_output_location") as opener:
            self.window._open_output_from_entry(self.window.chain_final_output_var)
        self.assertEqual(self.window.last_output, chain_output.resolve())
        opener.assert_called_once()
        self.assertNotEqual(chain_output.resolve(), main_output.resolve())

    def test_chain_rejects_read_only_ean_before_starting(self):
        # 文件 C 会被删行写回：只读或已被 Excel 占用时必须在开跑前拒绝，
        # 不能等前三个过程跑完才在第④步失败。
        self._open_chain_page()
        paths = self._fill_chain_paths()
        os.chmod(paths["ean"], stat.S_IREAD)
        self.addCleanup(os.chmod, paths["ean"], stat.S_IWRITE)
        with patch("app.MessageDialog.showwarning") as warning:
            with patch.object(self.window, "_auto_show_log"):
                with patch("app.threading.Thread") as thread:
                    self.window._run_chain_mapping()
        thread.assert_not_called()
        self.assertIn(CHAIN_EAN_LABEL, warning.call_args[0][1])

    def test_chain_ean_step_command_passes_output_and_range(self):
        step = {
            "name": "④ EAN 编码分配", "kind": "ean",
            "output": Path("final.xlsx"), "ean": Path("WAL_EAN.xlsx"),
            "start_row": 7, "row_count": 306,
        }
        with patch("app.subprocess.Popen", return_value=_fake_popen(
                json.dumps({"success": True, "eanUsed": 306, "eanRemaining": 12}))) as run:
            payload, code = self.window._run_chain_step(step)
        self.assertEqual(code, 0)
        self.assertTrue(payload["success"])
        command = run.call_args[0][0]
        self.assertTrue(command[command.index("-File") + 1].endswith("excel_ean.ps1"))
        self.assertEqual(command[command.index("-OutputPath") + 1], "final.xlsx")
        self.assertEqual(command[command.index("-EanPath") + 1], "WAL_EAN.xlsx")
        self.assertEqual(command[command.index("-StartRow") + 1], "7")
        self.assertEqual(command[command.index("-RowCount") + 1], "306")

    def test_chain_worker_backfills_ean_range_from_first_step(self):
        steps = [
            {"name": "①", "profile": "Mainline"},
            {"name": "②", "profile": "Req03"},
            {"name": "③", "profile": "Req04", "write_start_row": None},
            {"name": "④", "kind": "ean", "start_row": None, "row_count": None},
        ]
        payloads = [
            {"success": True, "writeStartRow": 7, "rowsWritten": 4},
            {"success": True},
            {"success": True},
            {"success": True, "eanUsed": 4, "eanRemaining": 6},
        ]
        captured = []

        def fake_step(step):
            captured.append(dict(step))
            return payloads[len(captured) - 1], 0

        with patch.object(self.window, "_run_chain_step", side_effect=fake_step):
            with patch.object(self.window, "_schedule_chain_log"):
                with patch.object(self.window, "after", side_effect=lambda *a: None):
                    self.window._run_chain_worker(steps, Path("final.xlsx"), Path("middle.xls"))
        self.assertEqual(len(captured), 4)
        self.assertEqual(captured[2]["write_start_row"], 7)
        self.assertEqual(captured[3]["start_row"], 7)
        self.assertEqual(captured[3]["row_count"], 4)

    def test_chain_worker_skips_ean_when_batch_is_empty(self):
        steps = [
            {"name": "①", "profile": "Mainline"},
            {"name": "②", "profile": "Req03"},
            {"name": "③", "profile": "Req04", "write_start_row": None},
            {"name": "④", "kind": "ean", "start_row": None, "row_count": None},
        ]
        payloads = [
            {"success": True, "writeStartRow": 7, "rowsWritten": 0},
            {"success": True},
            {"success": True},
        ]
        captured = []

        def fake_step(step):
            captured.append(dict(step))
            return payloads[len(captured) - 1], 0

        finished = []
        with patch.object(self.window, "_run_chain_step", side_effect=fake_step):
            with patch.object(self.window, "_schedule_chain_log"):
                with patch.object(self.window, "after", side_effect=lambda *a: finished.append(a)):
                    self.window._run_chain_worker(steps, Path("final.xlsx"), Path("middle.xls"))
        # 没有新增行时不启动 Excel，也不消耗文件 C。
        self.assertEqual(len(captured), 3)
        results = finished[0][2]
        self.assertTrue(results[3][1]["skipped"])
        self.assertEqual(results[3][1]["eanUsed"], 0)

    def test_finish_chain_shows_ean_shortage_message(self):
        results = [
            ({"name": "① 商品基础数据"}, {"success": True, "rowsWritten": 4}, 0),
            ({"name": "② 获取价格数据"}, {"success": True, "rowsWritten": 4}, 0),
            ({"name": "③ 上传价格数据"}, {"success": True, "rowsWritten": 4}, 0),
            ({"name": "④ EAN 编码分配", "kind": "ean"}, {
                "success": False, "errorCode": "EAN_INSUFFICIENT",
                "message": EAN_INSUFFICIENT_MESSAGE,
                "detail": "文件 C 可用 2 条，本次需要 4 条。",
            }, 1),
        ]
        with patch.object(self.window, "_restore_idle_ui"):
            with patch.object(self.window, "_write_log"):
                with patch.object(self.window, "_auto_show_log"):
                    with patch("app.MessageDialog.showwarning") as warning:
                        with patch("app.MessageDialog.showerror") as error:
                            self.window._finish_chain(results, Path("final.xlsx"), Path("middle.xls"))
        # 不足时必须原样弹出需求指定文案，而不是通用失败提示。
        self.assertEqual(warning.call_args[0][1], EAN_INSUFFICIENT_MESSAGE)
        error.assert_not_called()
        self.assertIn("EAN 编码不足", self.window.summary_var.get())
        # C35：EAN 不足时「前三个过程的输出已保留」，last_output 应指向 final_output
        # （让「打开输出位置」按钮可用），而不是被清空。
        self.assertEqual(self.window._profile_last_outputs[CHAIN_LABEL], Path("final.xlsx").resolve())

    def test_drop_on_chain_template_row_stays_on_chain_page(self):
        """链页 D 行拖入外部模板：写回该行绑定的 D 变量，不切页、不改别的方案。"""
        self._open_chain_page()
        other_dir = Path(self.temp.name) / "04"
        other_dir.mkdir()
        other = other_dir / "B模板.xlsx"
        other.touch()
        upload_target = self.window._profile_path_vars["上传价格数据"]["target"]
        before_upload = upload_target.get()
        chain_template = self.window._profile_path_vars[MAINLINE_LABEL]["target"]
        with patch("app.MessageDialog.showwarning") as warning, \
                patch("app.messagebox.askyesno", return_value=True) as ask:
            self.window._handle_drop_paths([str(other)], chain_template, "target", CHAIN_LABEL)
        ask.assert_not_called()
        warning.assert_not_called()
        self.assertEqual(self.window._active_profile_label, CHAIN_LABEL)
        self.assertEqual(chain_template.get(), str(other))
        self.assertEqual(upload_target.get(), before_upload)


if __name__ == "__main__":
    unittest.main()
