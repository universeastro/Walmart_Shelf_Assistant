"""「一键生成」方案（C31）的页面结构、就绪判定、共用 A 同步与并行打包测试。"""

import sys
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import (  # noqa: E402
    CHAIN_LABEL,
    PROFILE_ORDER,
    TRIPLE_LABEL,
    ShelfAssistant,
)

MAINLINE_LABEL = "商品基础数据"
SKU_LABEL = "自定义SKU"
SHIP_LABEL = "物流数据"
REQ03_LABEL = "获取价格数据"


class TriplePageTests(unittest.TestCase):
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

    def _fill_all(self):
        a = self._touch("选品.xls")
        ean = self._touch("WAL_EAN.xlsx")
        # 模板与 A 分目录（与真实布局一致）。C42 起输出一律 = 「A 目录 + 模板名」；
        # 若模板与 A 同目录同名，默认输出自动加「_已填充」后缀避免撞模板
        # （2026-12-11 用户裁决）。
        tpl_dir = Path(self.temp.name) / "模板"
        tpl_dir.mkdir(parents=True, exist_ok=True)
        sku_target = tpl_dir / "自定义SKU模板.xlsx"
        sku_target.touch()
        ship_target = tpl_dir / "物流模板.xlsx"
        ship_target.touch()
        price_target = tpl_dir / "XPY沃尔玛价格计算.xls"
        price_target.touch()
        template = tpl_dir / "上架模板.xlsx"
        template.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(a))
        self.window._profile_path_vars[SKU_LABEL]["target"].set(str(sku_target))
        self.window._profile_path_vars[SKU_LABEL]["output"].set(str(Path(self.temp.name) / "out02.xlsx"))
        self.window._profile_path_vars[SHIP_LABEL]["target"].set(str(ship_target))
        self.window._profile_path_vars[SHIP_LABEL]["output"].set(str(Path(self.temp.name) / "out05.xlsx"))
        self.window._profile_path_vars[REQ03_LABEL]["target"].set(str(price_target))
        self.window.chain_ean_var.set(str(ean))
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(template))
        self.window.update()
        return {"a": a, "sku_target": sku_target, "ship_target": ship_target,
                "price_target": price_target, "ean": ean, "template": template}

    def test_triple_page_is_first_and_builds_nine_entries(self):
        self.assertEqual(PROFILE_ORDER[0], TRIPLE_LABEL)
        self.assertEqual(self.window._active_profile_label, TRIPLE_LABEL)
        self.assertEqual(self.window.profile_var.get(), TRIPLE_LABEL)
        self.assertEqual(
            set(self.window._triple_entries),
            {"source", "req02_target", "req02_output", "req05_target", "req05_output",
             "price_target", "ean", "template", "final_output"},
        )

    def test_triple_task_order_is_chain_then_sku_then_shipping(self):
        """C32：三个区块标题自上而下是 ① 上架全流程 → ② 自定义SKU → ③ 物流数据。"""
        from tkinter import ttk
        page = self.window._profile_pages[TRIPLE_LABEL]

        def descendants(widget):
            for child in widget.winfo_children():
                yield child
                yield from descendants(child)

        titles = [
            str(widget.cget("text"))
            for widget in descendants(page)
            if isinstance(widget, ttk.Label) and str(widget.cget("text")) in
            {"① 上架全流程", "② 自定义SKU", "③ 物流数据"}
        ]
        self.assertEqual(titles, ["① 上架全流程", "② 自定义SKU", "③ 物流数据"])

    def test_triple_ready_requires_all_nine_and_marks_missing(self):
        self.assertIn("请补全", self.window.status_var.get())
        styles = {k: str(v.cget("style")) for k, v in self.window._triple_entries.items()}
        self.assertEqual(set(styles.values()), {"Missing.TEntry"})
        self._fill_all()
        self.assertEqual(self.window.status_var.get(), "就绪（三个任务将同时执行）")
        styles = {k: str(v.cget("style")) for k, v in self.window._triple_entries.items()}
        self.assertEqual(set(styles.values()), {"TEntry"})

    def test_triple_shared_source_syncs_only_on_user_edit_and_run(self):
        # 编辑本页 A 时同步 ①② 的 source，但切换记忆/程序性赋值不得改写独立方案。
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(self._touch("A.xls")))
        self.window._triple_source_changed()
        self.assertEqual(self.window._profile_path_vars[SKU_LABEL]["source"].get(),
                         self.window._profile_path_vars[MAINLINE_LABEL]["source"].get())
        self.assertEqual(self.window._profile_path_vars[SHIP_LABEL]["source"].get(),
                         self.window._profile_path_vars[MAINLINE_LABEL]["source"].get())

    def test_triple_chain_job_packs_four_steps(self):
        self._fill_all()
        job, errors = self.window._collect_triple_chain_job()
        self.assertFalse(errors)
        self.assertEqual(job["kind"], "chain")
        self.assertEqual([s["name"] for s in job["steps"]],
                         ["① 商品基础数据", "② 获取价格数据", "③ 上传价格数据", "④ EAN 编码分配"])

    def test_triple_chain_blank_paths_report_missing_not_folder(self):
        """空白路径报「未填写」，且前缀是①（上架全流程），不是③（物流数据）。"""
        self.window._show_profile_page(TRIPLE_LABEL)
        self.window.chain_final_output_var.set("")
        for variable in self.window._triple_path_variables().values():
            variable.set("")
        self.window.update()
        job, errors = self.window._collect_triple_chain_job()
        self.assertIsNone(job)
        self.assertTrue(errors)
        self.assertTrue(any("未填写路径" in e for e in errors), errors)
        self.assertFalse(any("该路径是文件夹" in e for e in errors), errors)
        self.assertTrue(all(e.startswith("① ") for e in errors), errors)

    def test_triple_chain_bare_output_name_gets_template_suffix(self):
        """裸文件名开跑前补上文件 D 的扩展名，第④步才找得到输出文件。"""
        self._fill_all()
        bare = Path(self.temp.name) / "结果"
        self.window.chain_final_output_var.set(str(bare))
        job, errors = self.window._collect_triple_chain_job()
        self.assertFalse(errors, errors)
        self.assertEqual(Path(job["final_output"]).suffix, ".xlsx")
        self.assertEqual(self.window.chain_final_output_var.get(), str(bare) + ".xlsx")

    def test_triple_chain_rejects_output_extension_not_matching_template(self):
        self._fill_all()
        self.window.chain_final_output_var.set(str(Path(self.temp.name) / "结果.csv"))
        job, errors = self.window._collect_triple_chain_job()
        self.assertIsNone(job)
        self.assertTrue(any("扩展名必须与文件 D" in e for e in errors), errors)

    def test_triple_cross_check_rejects_shared_output(self):
        self._fill_all()
        # 开跑前会先同步 A（同步会按 A/B 重算 ②③ 的输出，C42），所以先把 A 拉齐，
        # 再把 ③ 的输出改成与 ② 相同；之后没有 A/B 变化，不会被重算。
        self.window._sync_triple_shared_source()
        self.window._profile_path_vars[SHIP_LABEL]["output"].set(
            self.window._profile_path_vars[SKU_LABEL]["output"].get()
        )
        job02, e02 = self.window._collect_parallel_job(SKU_LABEL)
        job05, e05 = self.window._collect_parallel_job(SHIP_LABEL)
        chain, echain = self.window._collect_triple_chain_job()
        self.assertIsNotNone(job02, e02)
        self.assertIsNotNone(job05, e05)
        self.assertIsNotNone(chain, echain)
        jobs = {SKU_LABEL: job02, SHIP_LABEL: job05, CHAIN_LABEL: chain}
        errors = self.window._triple_cross_checks(jobs)
        self.assertTrue(any("指向同一个文件" in e for e in errors))

    def test_triple_chain_default_output_auto_deconflicts_in_same_directory(self):
        """A 与 D 同目录时，一键生成的默认输出自动改为「<模板名>_已填充」。

        用户裁决（2026-12-11）：派生值撞上输入文件时自动改名；手填撞输入仍被拦。
        """
        self._fill_all()
        folder = Path(self.temp.name) / "01"
        folder.mkdir(parents=True, exist_ok=True)
        a = folder / "A模板01.xls"
        a.touch()
        template = folder / "B模板01.xlsx"
        template.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(a))
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(template))
        self.window.chain_final_output_var.set("")
        self.window._update_chain_final_output()
        self.window.update()
        final = Path(self.window.chain_final_output_var.get())
        self.assertNotEqual(final.resolve(), template.resolve())
        self.assertEqual(final.name, "B模板01_已填充.xlsx")
        self.assertEqual(final.parent, template.parent)
        # 自动去冲突后，job 能正常打包，不再报「文件 D」冲突。
        job, errors = self.window._collect_triple_chain_job()
        self.assertIsNotNone(job)
        self.assertEqual(errors, [])

    def test_triple_chain_rejects_manual_output_equal_to_template(self):
        """手填的输出 == 文件 D 时仍须拦截（C37），即使 A 与 D 同目录。"""
        self._fill_all()
        folder = Path(self.temp.name) / "01"
        folder.mkdir(parents=True, exist_ok=True)
        a = folder / "A模板01.xls"
        a.touch()
        template = folder / "B模板01.xlsx"
        template.touch()
        self.window._profile_path_vars[MAINLINE_LABEL]["source"].set(str(a))
        self.window._profile_path_vars[MAINLINE_LABEL]["target"].set(str(template))
        self.window.chain_final_output_var.set(str(template))
        self.window.update()
        self.assertEqual(
            Path(self.window.chain_final_output_var.get()).resolve(),
            template.resolve(),
        )
        job, errors = self.window._collect_triple_chain_job()
        self.assertIsNone(job)
        self.assertTrue(any("文件 D（上架模板）" in e for e in errors), errors)

    def test_triple_constants_panel_has_three_groups(self):
        self.assertTrue(hasattr(self.window, "triple_constants_panel"))
        self.assertEqual(len(self.window.triple_mainline_controls), 22)
        self.assertEqual(len(self.window.triple_req04_controls), 4)
        self.assertEqual(len(self.window.triple_req05_controls), 3)
        # 三组计数汇总进一个变量。
        self.assertIn("物流数据 已填 0/3", self.window.triple_constants_count_var.get())

    def test_triple_page_has_no_inline_shipping_constants(self):
        """③ 物流数据 旁边不再有「常量列」折叠按钮与行内面板（2026-11-28 用户裁决）。

        物流常量在左下角「常量列」浮窗的「一键生成 常量列」面板里已经包含一份
        （22 + 4 + 3），页面上再放一份会让用户以为要填两处。页面上重复的那份连同
        按钮一起删除，③ 标题外观与 ② 一致。
        """
        self.assertFalse(hasattr(self.window, "_triple_constants_panel"))
        self.assertFalse(hasattr(self.window, "_triple_req05_toggle"))
        self.assertFalse(hasattr(self.window, "_triple_req05_toggle_var"))

        def walk(widget):
            yield widget
            for child in widget.winfo_children():
                yield from walk(child)

        page = self.window._profile_pages[TRIPLE_LABEL]
        texts = []
        for widget in walk(page):
            try:
                texts.append(str(widget.cget("text")))
            except tk.TclError:
                continue
        self.assertFalse(
            [t for t in texts if "常量列" in t],
            f"一键生成页面上不应再有常量列按钮：{texts}",
        )
        # 浮窗那三组仍在（物流组绑定的是单方案页那一份变量）。
        self.assertEqual(len(self.window.triple_req05_controls), 3)
        self.assertIn("物流数据 已填", self.window.triple_constants_count_var.get())

    def test_triple_constants_share_the_single_profile_variables(self):
        """一键生成页的三组常量 = 单方案页那一份变量，填哪边都同步（C33 补契约）。

        商品基础数据 22 项、上传价格数据 4 项、物流数据 3 项在代码里各只有一份
        变量；一键生成页、链页、合并页、单方案页的输入框都绑它。这里断言三组变量
        就是单方案页用的那一份对象，防止有人给一键生成页单独造一套常量变量。
        """
        self.window.mainline_constant_vars["BrandName"].set("同步测试")
        self.window._req04_unit_vars["AssembledProductDepthUnit"].set("in")
        self.window._profile_req05_vars["物流数据"]["shipping_template_id"].set("TPL-1")
        # 三个输入框拿到的值就是同一份变量当前的值（不存在第二套）。
        self.assertEqual(
            self.window.triple_mainline_controls[2].get(),
            "同步测试",
        )
        self.window.destroy()
        # 重启后仍在（常量随「默认路径」记忆持久化）。
        self.window = ShelfAssistant(settings_path=self.settings)
        self.window.geometry("+4000+4000")
        self.window.update()
        self.assertEqual(self.window.mainline_constant_vars["BrandName"].get(), "同步测试")
        self.assertEqual(self.window._req04_unit_vars["AssembledProductDepthUnit"].get(), "in")
        self.assertEqual(self.window._profile_req05_vars["物流数据"]["shipping_template_id"].get(), "TPL-1")

    def test_run_triple_spawns_three_jobs(self):
        """「一键生成」开跑应登记 3 个并行任务，并各起一个后台线程。"""
        self._fill_all()
        with patch("app.threading.Thread") as thread_cls, \
             patch("app.ParallelOutputModeDialog.ask", return_value={}):
            self.window._run_triple_mapping()
        # 三个 job 都登记，且都处于 running（线程未真实执行，直接 mock 掉）。
        self.assertEqual(set(self.window._jobs), {"自定义SKU", "物流数据", CHAIN_LABEL})
        kinds = {self.window._jobs["自定义SKU"]["kind"], self.window._jobs[CHAIN_LABEL]["kind"]}
        self.assertIn("chain", kinds)
        # 两个映射线程 + 一个链任务线程。
        self.assertEqual(thread_cls.call_count, 3)
        self.assertTrue(self.window.running)
        self.window._restore_idle_ui()

    def test_triple_last_output_survives_page_trip(self):
        """一键生成也要记住本页上次输出：切走再切回，打开输出位置按钮仍可用。"""
        self._fill_all()
        with patch("app.threading.Thread"), patch.object(self.window.progress, "start"), \
                patch.object(self.window.progress, "stop"), patch("app.CompletionDialog"):
            self.window._run_triple_mapping()
            out2 = self.window._jobs["自定义SKU"]["output"]
            out5 = self.window._jobs["物流数据"]["output"]
            final = self.window._jobs[CHAIN_LABEL]["output"]
            self.window._finish_parallel(
                "自定义SKU", {"success": True, "output": str(out2),
                             "rowsRead": 1, "rowsWritten": 1}, 0)
            self.window._finish_parallel(
                "物流数据", {"success": True, "output": str(out5),
                             "rowsRead": 1, "rowsWritten": 1}, 0)
            self.window._finish_parallel(
                CHAIN_LABEL, {"success": True, "output": str(final),
                              "rowsRead": 4, "rowsWritten": 1, "eanUsed": 1}, 0)
        saved = self.window.last_output
        self.assertIsNotNone(saved)
        self.assertEqual(self.window._profile_last_outputs[TRIPLE_LABEL], saved)
        self.window._show_profile_page(MAINLINE_LABEL)
        self.window._show_profile_page(TRIPLE_LABEL)
        self.assertEqual(self.window.last_output, saved)
        self.assertNotIn("disabled", self.window.open_output_button.state())


if __name__ == "__main__":
    unittest.main()
