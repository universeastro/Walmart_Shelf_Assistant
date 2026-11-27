import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from app import PROFILE_LABELS, ShelfAssistant


class ManualPathTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.window = ShelfAssistant(settings_path=self.root / "settings.json")
        self.window.withdraw()
        # C19 起默认页是第一项「上架全流程」；本文件按单方案页的 A/B/输出语义
        # 编写，先回到「商品基础数据」。
        self.window.profile_var.set("商品基础数据")
        self.addCleanup(self.window.destroy)

    def enter(self, key, value):
        entry = self.window._profile_path_entries[self.window._active_profile_label][key]
        entry.delete(0, "end")
        entry.insert(0, value)

    def test_manual_edits_with_memory_use_new_paths_in_every_profile(self):
        for label in PROFILE_LABELS:
            with self.subTest(profile=label):
                self.window.profile_var.set(label)
                suffix = ".xls" if label == "获取价格数据" else ".xlsx"
                old = self.root / "0921-source.xls"
                source = self.root / "0922-source.xls"
                target = self.root / ("template" + suffix)
                output = self.root / ("0922-output" + suffix)
                for path in (old, source, target):
                    path.touch()
                self.enter("source", str(old))
                self.enter("target", str(target))
                self.enter("output", str(self.root / ("0921-output" + suffix)))
                self.window._add_path_memory(label, blank=False)
                self.enter("source", ' "' + source.as_posix() + '" ')
                self.enter("target", '"' + str(target) + '"')
                self.enter("output", '"' + str(output) + '"')
                with patch("app.threading.Thread") as worker, patch("app.MessageDialog.showwarning") as warning:
                    self.window.run_mapping()
                    warning.assert_not_called()
                    self.assertEqual(worker.call_args.kwargs["args"][:3], (source, target, output))
                self.window.running = False
                self.window.progress.stop()
                # run_mapping locks controls; restore them for the next case.
                for control in self.window.all_file_controls:
                    control.configure(state="normal")

    def test_invalid_input_identifies_file_and_keeps_invisible_character_visible(self):
        target = self.root / "target.xlsx"
        target.touch()
        source = str(self.root / "source.xls") + "\u200b"
        self.enter("source", source)
        self.enter("target", str(target))
        with patch("app.threading.Thread") as worker, patch("app.MessageDialog.showwarning") as warning:
            self.window.run_mapping()
            worker.assert_not_called()
            detail = warning.call_args.args[1]
            self.assertIn("文件 A", detail)
            self.assertNotIn("文件 B", detail)
            self.assertIn("\\u200b", detail)
            self.assertIn("文件名和扩展名", detail)
            self.assertIn(detail, self.window.log.get("1.0", "end"))

    def test_missing_parent_and_directory_are_reported_separately(self):
        self.enter("source", str(self.root / "missing" / "source.xls"))
        self.enter("target", str(self.root))
        with patch("app.MessageDialog.showwarning") as warning:
            self.window.run_mapping()
            detail = warning.call_args.args[1]
            self.assertIn("文件 A", detail)
            self.assertIn("所在文件夹不存在", detail)
            self.assertIn("文件 B", detail)
            self.assertIn("该路径是文件夹", detail)


if __name__ == "__main__":
    unittest.main()
