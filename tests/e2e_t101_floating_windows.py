"""T101/T102/T104 端到端：真实 mainloop 下跑一次并行，检查两个浮窗的开合与内容，
并确认两个子进程拿到的是同一份共用文件 A。

用法：python tests/e2e_t101_floating_windows.py
"""

import sys
import tempfile
import time
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app import COMBO_LABEL, ShelfAssistant

FILES = ROOT / "文件"
SKU_A = FILES / "02" / "A模板01.xls"
SKU_B = FILES / "02" / "B模板.xls"
SHIP_B = FILES / "05" / "模板B.xlsx"


def main():
    temp = tempfile.TemporaryDirectory()
    out_sku = Path(temp.name) / "out_sku.xls"
    out_ship = Path(temp.name) / "out_ship.xlsx"
    window = ShelfAssistant(settings_path=Path(temp.name) / "settings.json")
    window.geometry("1100x800+200+120")

    started = {}
    state = {"phase": "run", "ticks": 0}

    def configure():
        window.profile_var.set(COMBO_LABEL)
        window._profile_path_vars["自定义SKU"]["source"].set(str(SKU_A))
        window._profile_path_vars["自定义SKU"]["target"].set(str(SKU_B))
        window._profile_path_vars["自定义SKU"]["output"].set(str(out_sku))
        # T104：合并页只有一行共用文件 A，物流那一侧会被拉齐到选品的 A；
        # 这里故意先写一个别的值，用来验证开跑前确实被覆盖。
        window._profile_path_vars["物流数据"]["source"].set(str(SKU_B))
        window._profile_path_vars["物流数据"]["target"].set(str(SHIP_B))
        window._profile_path_vars["物流数据"]["output"].set(str(out_ship))
        window.update_idletasks()

    def poll():
        state["ticks"] += 1
        if state["phase"] == "run":
            if window.running:
                if state["ticks"] > 600:
                    fail("超时：两个任务 60s 内未结束")
                window.after(100, poll)
                return
            started["log_open_after_success"] = window.log_window.is_open()
            started["constants_open_after_success"] = window.constants_window.is_open()
            started["elapsed"] = round(time.monotonic() - started.get("started_at", 0), 1)
            started["summary"] = window.summary_var.get()
            started["status"] = window.status_var.get()
            started["outputs"] = (out_sku.exists(), out_ship.exists())
            started["sku_source"] = window._profile_path_vars["自定义SKU"]["source"].get()
            started["shipping_source"] = window._profile_path_vars["物流数据"]["source"].get()
            started["shared_source_ok"] = started["sku_source"] == started["shipping_source"] == str(SKU_A)
            # 跑完再打开处理记录，确认内容都在、主窗口布局不变
            before = window.page_view.winfo_height()
            window.mainline_log_view_button.invoke()
            window.update()
            started["log_open_after_click"] = window.log_window.is_open()
            started["page_height_delta"] = window.page_view.winfo_height() - before
            started["log_text"] = window.log.get("1.0", "end")
            started["log_height"] = window.log.winfo_height()
            # 合并页没有常量列，切到「物流数据」验证两个窗口互斥
            window.profile_var.set("物流数据")
            window.update()
            window.mainline_constants_view_button.invoke()
            window.update()
            started["constants_open_after_switch"] = window.constants_window.is_open()
            started["log_open_after_switch"] = window.log_window.is_open()
            window.mainline_constants_view_button.invoke()
            window.update()
            started["constants_open_after_second_click"] = window.constants_window.is_open()
            state["phase"] = "done"
            window.after(100, finish)
            return
        window.after(100, poll)

    def fail(message):
        started["error"] = message
        state["phase"] = "done"
        window.after(100, finish)

    def finish():
        window.destroy()

    def boot():
        configure()
        started["log_open_at_start"] = window.log_window.is_open()
        started["constants_open_at_start"] = window.constants_window.is_open()
        started["started_at"] = time.monotonic()
        window.after(100, window.run_mapping)
        window.after(200, poll)

    window.after(300, boot)
    try:
        window.mainloop()
    finally:
        temp.cleanup()

    print("=== T101/T102/T104 端到端 ===")
    for key in (
        "log_open_at_start", "constants_open_at_start",
        "log_open_after_success", "constants_open_after_success",
        "log_open_after_click", "constants_open_after_switch", "log_open_after_switch",
        "constants_open_after_second_click",
        "page_height_delta", "log_height", "elapsed", "summary", "status", "outputs",
        "sku_source", "shipping_source", "shared_source_ok", "error", "ticks",
    ):
        if key in started:
            print(f"{key}: {started[key]}")
    log_text = started.get("log_text", "")
    for needle in ("[自定义SKU]", "[物流数据]"):
        print(f"log_has_{needle}: {needle in log_text}")
    print("log_lines:", len([line for line in log_text.splitlines() if line.strip()]))

    ok = (
        "error" not in started
        and started.get("log_open_at_start") is False
        and started.get("constants_open_at_start") is False
        and started.get("log_open_after_success") is False
        and started.get("log_open_after_click") is True
        and started.get("constants_open_after_switch") is True
        and started.get("log_open_after_switch") is False
        and started.get("constants_open_after_second_click") is False
        and started.get("page_height_delta") == 0
        and started.get("shared_source_ok") is True
        and all(started.get("outputs", (False, False)))
    )
    print("RESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
