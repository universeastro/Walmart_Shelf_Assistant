"""截图核对两个浮窗的观感（T101）。产物落在 %TEMP%\\t101_*.png。"""

import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app import COMBO_LABEL, ShelfAssistant
from PIL import ImageGrab

OUT = Path(tempfile.gettempdir())


def grab(name, window):
    window.update()
    x, y = window.winfo_rootx(), window.winfo_rooty()
    w, h = window.winfo_width(), window.winfo_height()
    path = OUT / f"t101_{name}.png"
    ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(path)
    print("saved", path, (w, h))


def main():
    temp = tempfile.TemporaryDirectory()
    window = ShelfAssistant(settings_path=Path(temp.name) / "settings.json")
    window.geometry("1100x800+120+90")
    window.update()

    steps = []

    def step_main():
        window.profile_var.set("商品基础数据")
        window.update()
        grab("main", window)

    def step_log():
        window.mainline_log_view_button.invoke()
        window.update()
        grab("log_window", window.log_window)
        grab("main_with_log", window)

    def step_constants():
        window.profile_var.set("商品基础数据")
        window.update()
        window.mainline_constants_view_button.invoke()
        window.update()
        grab("constants_window", window.constants_window)

    def step_combo():
        window.constants_window.hide()
        window.log_window.hide()
        window.profile_var.set(COMBO_LABEL)
        window.update()
        grab("combo_page", window)

    def finish():
        window.destroy()

    for delay, fn in ((400, step_main), (900, step_log), (1500, step_constants), (2100, step_combo)):
        window.after(delay, fn)
    window.after(2700, finish)
    window.mainloop()
    temp.cleanup()


if __name__ == "__main__":
    main()
