import tempfile
import threading
import tkinter as tk
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import Mock

from app import ShelfAssistant, build_excel_sweep_command


class ExcelCleanupTests(unittest.TestCase):
    """C44：填充结束后不留 Excel 残留（可见开始屏幕与隐藏自动化实例）。"""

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

    def test_sweep_command_only_cleans_this_batch(self):
        """清扫脚本必须带上本批开始时间：早于它的 Excel 一律不碰。"""
        command = build_excel_sweep_command(datetime(2026, 12, 11, 14, 0, 0))
        self.assertEqual(command[0], "powershell.exe")
        script = command[-1]
        self.assertIn("2026-12-11T14:00:00", script)
        self.assertNotIn("{since}", script)
        self.assertIn("/automation", script)
        self.assertIn("/restore", script)
        self.assertIn("Stop-Process", script)
        self.assertIn("CreationDate -ge $since", script)

    def test_validation_failure_does_not_sweep(self):
        """校验失败就收工的那一批没起过 PowerShell，不许去扫现场。"""
        worker = Mock()
        self.window._sweep_excel_leftovers_worker = worker
        self.window._set_busy_ui()
        self.assertIsNotNone(self.window._batch_started_at)
        self.window._restore_idle_ui()
        self.assertIsNone(self.window._batch_started_at)
        worker.assert_not_called()

    def test_batch_end_sweeps_once(self):
        called = threading.Event()
        seen = []

        def fake_worker(since):
            seen.append(since)
            called.set()

        self.window._sweep_excel_leftovers_worker = fake_worker
        stamp = datetime(2026, 12, 11, 14, 0, 0)
        self.window._batch_started_at = stamp
        self.window._excel_runs_started = 2
        self.window._restore_idle_ui()
        self.assertTrue(called.wait(2), "清扫线程没有跑起来")
        self.window._restore_idle_ui()
        self.assertEqual(seen, [stamp])
        self.assertEqual(self.window._excel_runs_started, 0)

    def test_close_window_sweeps_synchronously(self):
        """关窗时进程马上退出，后台线程来不及，必须同步清扫一次。"""
        window = self.open_app()
        seen = []
        window._sweep_excel_leftovers_worker = lambda since: seen.append(since)
        stamp = datetime(2026, 12, 11, 14, 0, 0)
        window._batch_started_at = stamp
        window._excel_runs_started = 1
        window.destroy()
        self.assertEqual(seen, [stamp])


if __name__ == "__main__":
    unittest.main()
