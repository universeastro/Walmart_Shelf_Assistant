"""截图核对「文件 A（初始数据）」在三个构建处都一致（T117）。产物 %TEMP%\\t117_*.png。"""

import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from PIL import ImageGrab

from app import CHAIN_LABEL, COMBO_LABEL, PROFILE_ORDER, SOURCE_LABEL, ShelfAssistant

OUT = Path(tempfile.gettempdir())


def grab(name, window):
    window.update()
    x, y = window.winfo_rootx(), window.winfo_rooty()
    w, h = window.winfo_width(), window.winfo_height()
    path = OUT / f"t117_{name.replace('/', '_')}.png"
    ImageGrab.grab(bbox=(x, y, x + w, y + h)).save(path)
    print("saved", path, (w, h))


def main():
    temp = tempfile.TemporaryDirectory()
    window = ShelfAssistant(settings_path=Path(temp.name) / "settings.json")
    window.geometry("1100x800+120+90")
    window.update()

    for index, profile in enumerate(PROFILE_ORDER):
        window.profile_var.set(profile)
        window.update()
        page = window._profile_pages[profile]
        labels = []
        for widget in page.winfo_children():
            pass
        # 单方案页的标签在 panel 里，合并/链页直接画在 page 上，两层都扫。
        stack = [page]
        while stack:
            node = stack.pop()
            text = ""
            try:
                text = str(node.cget("text"))
            except Exception:
                pass
            if text.startswith("文件 A"):
                labels.append(text)
            stack.extend(node.winfo_children())
        flag = "OK " if labels == [SOURCE_LABEL] else "BAD"
        print(f"{flag} {profile:<14} {labels}")
        grab(f"{index}_{profile}", window)

    print("SOURCE_LABEL =", SOURCE_LABEL)
    window.destroy()
    temp.cleanup()


if __name__ == "__main__":
    main()
