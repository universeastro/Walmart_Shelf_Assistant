"""Exercise real modal dialogs, including movement while a dialog is open."""
import ctypes
from ctypes import wintypes
from pathlib import Path
import tempfile
import tkinter as tk
import unittest

from app import MessageDialog, ShelfAssistant


class MessageDialogTests(unittest.TestCase):
    def test_warning_and_error_follow_parent(self):
        with tempfile.TemporaryDirectory() as directory:
            window = ShelfAssistant(settings_path=Path(directory) / "settings.json")
            try:
                window.geometry("900x760+30+40")
                window.update()
                baseline = window.bind("<Configure>")
                errors = []

                def rect(widget):
                    user32 = ctypes.WinDLL("user32")
                    user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
                    user32.GetAncestor.restype = wintypes.HWND
                    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
                    result = wintypes.RECT()
                    self.assertTrue(user32.GetWindowRect(user32.GetAncestor(widget.winfo_id(), 2), ctypes.byref(result)))
                    return result

                def check(dialog):
                    a, b = rect(window), rect(dialog)
                    self.assertLessEqual(abs(a.left + a.right - b.left - b.right), 2)
                    self.assertLessEqual(abs(a.top + a.bottom - b.top - b.bottom), 2)

                for show, close in ((MessageDialog.showwarning, "<Return>"),
                                    (MessageDialog.showerror, "<Escape>")):
                    # 把本轮的两个值绑成默认参数：after 回调是**本轮**的，不能让它
                    # 迟到时读到下一轮循环的 close/show（B023）。
                    def inspect(show=show, close=close):
                        dialog = next(child for child in window.winfo_children() if isinstance(child, MessageDialog))
                        try:
                            self.assertEqual(dialog.title(), "Test message")
                            self.assertEqual(window.grab_current(), dialog)
                            check(dialog)
                            window.geometry("950x700+260+150")
                            window.update()
                            check(dialog)
                            dialog.confirm.focus_force()
                            dialog.event_generate(close)
                        except BaseException as exc:
                            errors.append(exc)
                        finally:
                            if dialog.winfo_exists():
                                dialog.destroy()

                    window.after(150, inspect)
                    self.assertEqual(show("Test message", "Message body", parent=window), "ok")
                    self.assertEqual(window.bind("<Configure>"), baseline)
                    self.assertIsNone(window.grab_current())
                    window.geometry("900x760+30+40")
                    window.update()
                if errors:
                    raise errors[0]
            finally:
                tk.Tk.destroy(window)


if __name__ == "__main__":
    unittest.main()
