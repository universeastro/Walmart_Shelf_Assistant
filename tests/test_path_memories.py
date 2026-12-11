import json
from pathlib import Path
import tempfile
import tkinter as tk
import unittest
from unittest.mock import patch

from app import MEMORY_KEYS, PROFILE_LABELS, ShelfAssistant


class PathMemoryTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.settings = Path(self.temp.name) / "settings.json"
        self.window = self.open_app()

    def open_app(self):
        window = ShelfAssistant(settings_path=self.settings)
        window.geometry("+4000+4000")
        window.update()

        def cleanup():
            try:
                tk.Tk.destroy(window)
            except tk.TclError:
                pass
        self.addCleanup(cleanup)
        return window

    def fill(self, batch):
        result = {}
        # source 落在批次目录、target 落在独立模板目录，避免同目录下派生输出
        # 撞上 target 触发「_已填充」去冲突（2026-12-11 用户裁决），干扰本套
        # 「输出由 A/B 派生」的断言。
        batch_dir = Path(self.temp.name) / batch
        batch_dir.mkdir(parents=True, exist_ok=True)
        tpl_dir = Path(self.temp.name) / f"{batch}-tpl"
        tpl_dir.mkdir(parents=True, exist_ok=True)
        for label, profile in PROFILE_LABELS.items():
            result[profile] = {}
            for key in MEMORY_KEYS:
                value = str(
                    (batch_dir if key == "source" else tpl_dir)
                    / f"{batch}-{profile}-{key}.xlsx"
                )
                self.window._profile_path_vars[label][key].set(value)
                result[profile][key] = value
        return result

    def _memory_inputs(self, window=None):
        """返回当前窗口里「输入路径」（source/target）的快照，与 fill 对齐。

        店铺记忆里还带「用户手填的输出名」，但它不属于输入路径，故这里只取
        MEMORY_KEYS；手填输出由 test_manual_output_survives_switching_path_memories 覆盖。
        """
        window = window or self.window
        snapshot = window._snapshot_memory()
        return {
            profile: {key: snapshot[profile][key] for key in MEMORY_KEYS}
            for profile in snapshot
            if profile in PROFILE_LABELS.values()
        }

    def test_output_always_follows_inputs_across_memories_and_restart(self):
        """C42：输出一律由 A/B 派生，不记忆手填值；切店铺/重启都重新跟随。

        旧行为（C40）把「手填输出」存进店铺记忆并在切回/重启时恢复，导致 A 已换
        到新目录、输出仍指向上一个批次。用户裁决改为一律跟随。
        """
        w = self.window
        self.fill("first")
        derived = w.output_var.get()
        self.assertTrue(derived.endswith("-Mainline-target_已填充.xlsx"), derived)

        # 临时改一个输出名：只影响当前这一次，切记忆后必须按该记忆的 A/B 重算。
        w.output_var.set(str(Path(self.temp.name) / "临时输出.xlsx"))
        w.update()

        self.assertTrue(w._add_path_memory("second", blank=True))
        self.assertEqual(w.output_var.get(), "", "空白记忆没有 A/B，输出应为空")
        self.assertTrue(w._switch_path_memory("默认路径"))
        self.assertEqual(w.output_var.get(), derived, "切回原记忆应按 A/B 重算，不恢复临时值")

        w.destroy()
        restored = self.open_app()
        self.assertEqual(restored.output_var.get(), derived, "重启后同样按 A/B 重算")

    def test_auto_output_inside_memory_still_follows_template_change(self):
        """自动值不能被记忆固化成手填值——换模板后仍要跟着改名。"""
        w = self.window
        self.fill("first")
        auto_output = w.output_var.get()
        self.assertTrue(auto_output, "填完 A/B 应自动生成输出名")
        self.assertTrue(w.output_var.get().endswith("-Mainline-target_已填充.xlsx"), auto_output)

        self.assertTrue(w._add_path_memory("second", blank=True))
        self.assertTrue(w._switch_path_memory("默认路径"))
        self.assertEqual(w.output_var.get(), auto_output, "自动值在记忆往返后应保持一致")

        renamed = Path(self.temp.name) / "换过的模板.xlsx"
        w._profile_path_vars["商品基础数据"]["target"].set(str(renamed))
        w.update()
        # 换模板后输出跟随新名字（带「_已填充」）、仍落在 source 目录（source 在 first/ 子目录）。
        expected = Path(self.temp.name) / "first" / "换过的模板_已填充.xlsx"
        self.assertEqual(w.output_var.get(), str(expected), "自动值换模板后应跟随新名字")

    def test_four_memories_switch_all_five_profiles_and_restart(self):
        w = self.window
        expected = {"默认路径": self.fill("first")}
        w.profile_var.set("获取价格数据")
        for name in ("第二批", "第三批", "第四批"):
            self.assertTrue(w._add_path_memory(name, blank=True))
            self.assertTrue(all(not value for paths in self._memory_inputs(w).values() for value in paths.values()))
            expected[name] = self.fill(name)
        for name, paths in expected.items():
            self.assertTrue(w._switch_path_memory(name))
            self.assertEqual(self._memory_inputs(w), paths)
            self.assertEqual(w.profile_var.get(), "获取价格数据")
        w.destroy()
        restored = self.open_app()
        self.assertEqual(restored._active_path_memory, "第四批")
        self.assertEqual(set(restored._path_memories), set(expected))
        for name, profiles in expected.items():
            for profile, paths in profiles.items():
                self.assertEqual({key: restored._path_memories[name][profile][key] for key in MEMORY_KEYS}, paths)
        self.assertEqual(self._memory_inputs(restored), expected["第四批"])
        # A missing input is retained in named memories for later repair.
        self.assertTrue(restored.source_var.get())
        before = self.settings.read_bytes()
        with patch("app.os.replace") as replace:
            restored.destroy()
        replace.assert_not_called()
        self.assertEqual(self.settings.read_bytes(), before)

    def test_copy_is_independent_and_rename_delete_return_to_single(self):
        w = self.window
        original = self.fill("first")
        self.assertFalse(w.memory_selector.winfo_ismapped())
        self.assertTrue(w._add_path_memory("复制"))
        self.assertEqual(self._memory_inputs(w), original)
        w.update()
        self.assertTrue(w.memory_selector.winfo_ismapped())
        self.fill("changed")
        self.assertTrue(w._rename_path_memory("新名称"))
        self.assertTrue(w._delete_path_memory())
        w.update()
        self.assertEqual(self._memory_inputs(w), original)
        self.assertEqual(list(w._path_memories), ["默认路径"])
        self.assertFalse(w.memory_selector.winfo_ismapped())
        w.destroy()
        restored = self.open_app()
        self.assertEqual(self._memory_inputs(restored), original)

    def test_rename_to_case_only_variant_is_accepted(self):
        """只改大小写的重命名不能被判成「与自己重复」。

        Windows 的文件名习惯大小写不敏感，`ShopA` → `shopa` 是合法改名。此前校验
        把当前这一条也算进重复集合，直接弹「名称无效」，改名被无理由拒绝。
        """
        w = self.window
        self.assertTrue(w._add_path_memory("ShopA"))
        with patch("app.MessageDialog.showwarning") as warning:
            self.assertTrue(w._rename_path_memory("shopa"))
            warning.assert_not_called()
        self.assertEqual(list(w._path_memories), ["默认路径", "shopa"])
        self.assertEqual(w._active_path_memory, "shopa")

    def test_rename_to_another_existing_memory_is_still_rejected(self):
        """排除自身不等于放宽重复校验：撞到别的记忆仍然要拦。"""
        w = self.window
        self.assertTrue(w._add_path_memory("第二批"))
        with patch("app.MessageDialog.showwarning") as warning:
            self.assertFalse(w._rename_path_memory("默认路径"))
            warning.assert_called_once()
        self.assertEqual(list(w._path_memories), ["默认路径", "第二批"])

    def test_delete_last_clears_paths_without_deleting_files(self):
        w = self.window
        file = Path(self.temp.name) / "real.xlsx"
        file.touch()
        w.source_var.set(str(file))
        self.assertTrue(w._delete_path_memory())
        self.assertTrue(file.exists())
        self.assertEqual(len(w._path_memories), 1)
        self.assertTrue(all(not value for paths in self._memory_inputs(w).values() for value in paths.values()))

    def test_blank_memory_clears_constants_but_not_row_modes_and_clears_results(self):
        w = self.window
        self.fill("first")
        w.row_mode_var.set("All")
        w.mainline_constant_vars["BrandName"].set("Keep brand")
        w.last_output = Path("previous.xlsx")
        w._profile_last_outputs["商品基础数据"] = w.last_output
        w.summary_var.set("Old result")
        self.assertTrue(w._add_path_memory("空白", blank=True))
        self.assertIsNone(w.last_output)
        self.assertTrue(all(value is None for value in w._profile_last_outputs.values()))
        self.assertTrue(w.summary_var.get().startswith("尚无处理结果"))
        self.assertEqual(w.row_mode_var.get(), "All")
        self.assertEqual(w.mainline_constant_vars["BrandName"].get(), "")
        w._switch_path_memory("默认路径")
        self.assertEqual(w.mainline_constant_vars["BrandName"].get(), "Keep brand")

    def test_failed_save_rolls_back_switch_add_rename_and_delete(self):
        w = self.window
        self.fill("first")
        w._add_path_memory("second", blank=True)
        expected = self.fill("unsaved")
        disk = self.settings.read_bytes()
        actions = (lambda: w._switch_path_memory("默认路径"),
                   lambda: w._add_path_memory("third"),
                   lambda: w._rename_path_memory("renamed"),
                   w._delete_path_memory)
        with patch("app.os.replace", side_effect=PermissionError("locked")), patch("app.MessageDialog.showwarning"):
            for action in actions:
                self.assertFalse(action())
                self.assertEqual(self._memory_inputs(w), expected)
                self.assertEqual(w._active_path_memory, "second")
                self.assertEqual(list(w._path_memories), ["默认路径", "second"])
                self.assertEqual(self.settings.read_bytes(), disk)
                self.assertTrue(w._paths_dirty)
        self.assertEqual(list(self.settings.parent.glob("*.tmp")), [])
        self.assertTrue(w._switch_path_memory("默认路径"))
        for profile, paths in expected.items():
            self.assertEqual({key: w._path_memories["second"][profile][key] for key in MEMORY_KEYS}, paths)

    def test_constants_are_independent_for_all_groups_and_survive_restart(self):
        w = self.window
        self.fill("first")
        for _, _, variables in w._memory_constant_groups():
            for key, variable in variables.items():
                variable.set("first-" + key)
        first = w._snapshot_memory()
        self.assertTrue(w._add_path_memory("second"))
        self.assertEqual(w._snapshot_memory(), first)
        self.fill("second")
        for _, _, variables in w._memory_constant_groups():
            for key, variable in variables.items():
                variable.set("second-" + key)
        second = w._snapshot_memory()
        w._switch_path_memory("默认路径")
        self.assertEqual(w._snapshot_memory(), first)
        self.assertEqual(w.mainline_constants_count_var.get(), "已填 22/22")
        self.assertEqual(w.req04_constants_count_var.get(), "已填 4/4")
        self.assertEqual(w.req05_constants_count_var.get(), "已填 3/3")
        w.destroy()
        restored = self.open_app()
        self.assertEqual(restored._snapshot_memory(), first)
        restored._switch_path_memory("second")
        self.assertEqual(restored._snapshot_memory(), second)
        restored._rename_path_memory("renamed")
        self.assertEqual(restored._snapshot_memory(), second)
        restored._delete_path_memory()
        self.assertEqual(restored._snapshot_memory(), first)

    def test_old_memories_inherit_shared_constants_once_and_empty_is_preserved(self):
        self.settings.write_text(json.dumps({
            "profiles": {"Mainline": {"mainline_constants": {"BrandName": "legacy"}},
                         "Req04": {"req04_unit_constants": {"AssembledProductDepthUnit": "in"}},
                         "Req05": {"req05": {"shipping_template_id": "123"}}},
            "path_memories": {"old-a": {}, "old-b": {}, "empty": {
                "Mainline": {"mainline_constants": {}},
                "Req04": {"req04_unit_constants": {"AssembledProductDepthUnit": 12}},
                "Req05": {"req05": None}}},
            "active_path_memory": "old-a",
        }), encoding="utf-8")
        w = self.open_app()
        self.assertEqual(w.mainline_constant_vars["BrandName"].get(), "legacy")
        self.assertEqual(w._req04_unit_vars["AssembledProductDepthUnit"].get(), "in")
        self.assertEqual(w._profile_req05_vars["物流数据"]["shipping_template_id"].get(), "123")
        w.mainline_constant_vars["BrandName"].set("edited")
        w._switch_path_memory("old-b")
        self.assertEqual(w.mainline_constant_vars["BrandName"].get(), "legacy")
        w._switch_path_memory("empty")
        for _, _, variables in w._memory_constant_groups():
            self.assertTrue(all(variable.get() == "" for variable in variables.values()))
        w.destroy()
        restored = self.open_app()
        self.assertEqual(restored.mainline_constant_vars["BrandName"].get(), "")
        restored._switch_path_memory("old-a")
        self.assertEqual(restored.mainline_constant_vars["BrandName"].get(), "edited")

    def test_failed_switch_restores_unsaved_constants(self):
        w = self.window
        w._add_path_memory("second", blank=True)
        for _, _, variables in w._memory_constant_groups():
            for variable in variables.values():
                variable.set("unsaved")
        expected = w._snapshot_memory()
        with patch("app.os.replace", side_effect=PermissionError("locked")), patch("app.MessageDialog.showwarning"):
            self.assertFalse(w._switch_path_memory("默认路径"))
        self.assertEqual(w._snapshot_memory(), expected)
        w._switch_path_memory("默认路径")
        w._switch_path_memory("second")
        self.assertEqual(w._snapshot_memory(), expected)

    def test_invalid_names_and_running_guards(self):
        w = self.window
        with patch("app.MessageDialog.showwarning"):
            self.assertFalse(w._add_path_memory("  "))
            self.assertFalse(w._add_path_memory("默认路径"))
        self.assertTrue(w._add_path_memory("Batch"))
        with patch("app.MessageDialog.showwarning"):
            self.assertFalse(w._add_path_memory(" batch "))
        w.running = True
        w._refresh_memory_controls()
        self.assertEqual(str(w.memory_combo.cget("state")), "disabled")
        self.assertEqual(str(w.memory_button.cget("state")), "disabled")
        self.assertFalse(w._switch_path_memory("默认路径"))
        self.assertFalse(w._add_path_memory("third"))
        self.assertFalse(w._rename_path_memory("renamed"))
        self.assertFalse(w._delete_path_memory())
        w.running = False
        w._refresh_memory_controls()
        self.assertEqual(str(w.memory_combo.cget("state")), "readonly")

    def test_cancelled_prompts_do_not_change_configuration(self):
        w = self.window
        with patch("app.simpledialog.askstring", return_value=None), patch("app.messagebox.askyesno", return_value=False):
            w._prompt_add_path_memory()
            w._prompt_rename_path_memory()
            w._prompt_delete_path_memory()
        self.assertFalse(self.settings.exists())
        self.assertEqual(list(w._path_memories), ["默认路径"])

    def test_ean_path_is_per_memory_and_survives_restart(self):
        w = self.window
        first = str(Path(self.temp.name) / "ean-first.xlsx")
        w.chain_ean_var.set(first)
        # 新建空白记忆不带 EAN 池：每个店铺各用自己的文件 C。
        self.assertTrue(w._add_path_memory("店铺B", blank=True))
        self.assertEqual(w.chain_ean_var.get(), "")
        second = str(Path(self.temp.name) / "ean-second.xlsx")
        w.chain_ean_var.set(second)
        self.assertTrue(w._switch_path_memory("默认路径"))
        self.assertEqual(w.chain_ean_var.get(), first)
        w.destroy()
        restored = self.open_app()
        self.assertEqual(restored.chain_ean_var.get(), first)
        self.assertTrue(restored._switch_path_memory("店铺B"))
        self.assertEqual(restored.chain_ean_var.get(), second)

    def test_legacy_paths_migrate_into_first_memory(self):
        w = self.window
        expected = self.fill("legacy")
        for paths in expected.values():
            Path(paths["source"]).touch()
            Path(paths["target"]).touch()
        w.destroy()
        self.assertNotIn("path_memories", json.loads(self.settings.read_text(encoding="utf-8")))
        restored = self.open_app()
        self.assertEqual(self._memory_inputs(restored), expected)
        self.assertTrue(restored._add_path_memory("new", blank=True))
        self.assertTrue(restored._switch_path_memory("默认路径"))
        self.assertEqual(self._memory_inputs(restored), expected)

    def test_malformed_memory_fields_are_type_checked(self):
        self.settings.write_text(json.dumps({
            "path_memories": {"bad": [], "valid": {"Mainline": {"source": 12, "target": []}}},
            "active_path_memory": [],
        }), encoding="utf-8")
        restored = self.open_app()
        self.assertEqual(restored._active_path_memory, "valid")
        self.assertEqual(restored.source_var.get(), "")
        self.assertEqual(restored.target_var.get(), "")
        # output 不随店铺记忆保存：source/target 为空时，output 重生成后也为空。
        self.assertEqual(restored.output_var.get(), "")
        self.assertEqual(restored._profile_path_vars["物流数据"]["output"].get(), "")

    def test_memory_controls_fit_minimum_window(self):
        w = self.window
        w._add_path_memory("第二套")
        w.geometry("720x620+4000+4000")
        w.update()
        # 日志区已移入独立弹窗，主窗口这里校验工具条按钮与底部摘要行都在窗口内
        for widget in (
            w.memory_combo, w.memory_button, w.run_button,
            w.mainline_log_view_button, w.summary_label,
        ):
            self.assertTrue(widget.winfo_viewable())
            self.assertLessEqual(widget.winfo_rootx() - w.winfo_rootx() + widget.winfo_width(), w.winfo_width())
            self.assertLessEqual(widget.winfo_rooty() - w.winfo_rooty() + widget.winfo_height(), w.winfo_height())


if __name__ == "__main__":
    unittest.main()
