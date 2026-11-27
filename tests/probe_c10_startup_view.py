"""T79 独立复核：C10/T77「三个常量方案统一启动视图」的行为探针。

> **已作废（T101 / C14）**：常量列与处理记录已改为独立浮窗，`_*_detail_mode` 字段与
> `_show_*_detail` 方法均已删除，本探针现在会抛 AttributeError。保留原文仅作历史证据，
> 现行契约见 `PROJECT.md` 的 C14 与 `tests/test_detail_window.py`。

**不沿用 Codex 在 `tests/test_path_settings.py` / `tests/test_ui_layout.py` 的自测断言。**
本探针按 C10 原文逐条验证，并额外验证「切视图不写盘」这一**静态读不到的**性质。

字段名一律从 app 实例现读（不手写英文/中文键名），避免手打漏字造成假 FAIL。

用法：py tests/probe_c10_startup_view.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import json
import sys
import tempfile
import tkinter as tk
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass

from app import PROFILE_KEYS, PROFILE_LABELS, ShelfAssistant  # noqa: E402

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def fresh(settings_path: Path) -> ShelfAssistant:
    app = ShelfAssistant(settings_path=settings_path)
    app.update()
    return app


def main() -> int:
    tmp = Path(tempfile.mkdtemp())
    settings = tmp / "settings.json"

    # ── 阶段 A：先起一个实例，取出真实字段名与三个方案的标签/键 ─────────────
    probe = fresh(settings)
    ml_keys = list(probe._mainline_constant_vars.keys())
    r4_keys = list(probe._req04_unit_vars.keys())
    r5_keys = list(probe._profile_req05_vars["物流数据"].keys())
    # 取三个方案中「支持常量视图」的标签
    ml_label = PROFILE_KEYS["Mainline"]
    r4_label = PROFILE_KEYS["Req04"]
    r5_label = PROFILE_KEYS["Req05"]
    probe.destroy()

    check("阶段 A 取到真实字段名（主线/支线04 常量非空、支线05 参数非空）",
          bool(ml_keys) and bool(r4_keys) and bool(r5_keys),
          (len(ml_keys), len(r4_keys), len(r5_keys)))

    # ── 阶段 B：构造「旧口径」配置：三个 *_detail_mode 都写 constants ────────
    # 同时放在**顶层**与**各方案内部**，覆盖两种可能的历史落盘位置。
    # ⚠ source/target 必须是**真实存在**的文件：`_validated_path_value`（app.py:319-327）
    #   会把不存在的 source/target 主动清空（README 第 77 行的既定行为），
    #   用假路径会让「路径是否恢复」测成假 FAIL。
    real_file = str(Path("excel_mapper.ps1").resolve())
    legacy = {
        "version": 2,
        "last_profile": "Mainline",
        "profiles": {
            "Mainline": {
                "source": real_file, "target": real_file, "output": "C:/x/o.xlsx",
                "row_mode": "visible",
                "mainline_constants": {ml_keys[0]: "ACME-LOGO"},
                "mainline_detail_mode": "constants",
            },
            "Req04": {
                "source": real_file, "target": real_file, "output": "C:/x/o.xlsx",
                "row_mode": "visible",
                "req04_unit_constants": {r4_keys[0]: "cm"},
                "req04_detail_mode": "constants",
            },
            "Req05": {
                "source": real_file, "target": real_file, "output": "C:/x/o.xlsx",
                "row_mode": "visible",
                "req05": {r5_keys[0]: "TPL-1"},
                "req05_detail_mode": "constants",
            },
        },
        "mainline_detail_mode": "constants",
        "req04_detail_mode": "constants",
        "req05_detail_mode": "constants",
    }
    settings.write_text(json.dumps(legacy, ensure_ascii=False), encoding="utf-8")

    w = fresh(settings)

    # ── C10 保留项：路径与 last_profile 仍恢复 ───────────────────────────────
    # ⚠ 必须在**任何方案切换之前**断言：下面遍历面板的循环本身会把活动方案改掉。
    check("C10 路径与 last_profile 仍恢复（启动瞬间，未做任何切换）",
          w._profile_path_vars[ml_label]["source"].get() == real_file
          and w._active_profile_label == ml_label,
          (w._profile_path_vars[ml_label]["source"].get(), w._active_profile_label,
           w.profile_var.get()))

    # ── C10-1：三个方案**都**以「处理记录」启动（忽略旧 detail_mode 键）────
    modes = {"主线": w._mainline_detail_mode, "支线04": w._req04_detail_mode,
             "支线05": w._req05_detail_mode}
    check("C10 三个方案的内部视图态初值均为 log",
          set(modes.values()) == {"log"}, modes)

    # 逐个方案走一遍：面板未 place、运行按钮可见
    panels = {ml_label: w.mainline_constants_panel, r4_label: w.req04_constants_panel,
              r5_label: w.req05_panel}
    seen = {}
    for lbl, panel in panels.items():
        w.profile_var.set(lbl)
        w.update()
        seen[lbl] = (panel.winfo_manager(), w.run_button.winfo_viewable())
    check("C10 启动后逐方案：常量面板未 place（不在常量视图）",
          all(mgr == "" for mgr, _ in seen.values()),
          {k: v[0] for k, v in seen.items()})
    check("C10 启动后逐方案：运行按钮可见（处理记录视图未被常量面板顶掉）",
          all(viewable for _, viewable in seen.values()),
          {k: v[1] for k, v in seen.items()})

    # 旧键被忽略的**直接**证据：加载后三个 pref 都不是 constants
    prefs = {"主线": w._mainline_detail_mode_pref, "支线04": w._req04_detail_mode_pref,
             "支线05": w._req05_detail_mode_pref}
    check("C10 旧 `*_detail_mode=constants`（顶层+方案内）均未被读取",
          set(prefs.values()) == {"log"}, prefs)

    # ── C10-2：常量值仍恢复 ────────────────────────────────────────────────
    restored = {
        "主线": w._mainline_constant_vars[ml_keys[0]].get(),
        "支线04": w._req04_unit_vars[r4_keys[0]].get(),
        "支线05": w._profile_req05_vars[r5_label][r5_keys[0]].get(),
    }
    check("C10 常量值仍从旧配置恢复（主线/支线04/支线05 三处）",
          restored == {"主线": "ACME-LOGO", "支线04": "cm", "支线05": "TPL-1"}, restored)

    # ── C10-3：本会话内手动选择的视图**被记住** ────────────────────────────
    w.profile_var.set(ml_label)
    w.update()
    w.mainline_constants_view_button.invoke()
    w.update()
    check("C10 会话内：点「常量列」后主线面板已 place 且进入常量视图",
          w._mainline_detail_mode == "constants"
          and w.mainline_constants_panel.winfo_manager() == "place",
          (w._mainline_detail_mode, w.mainline_constants_panel.winfo_manager()))

    # 切走再切回。机制：app.py:932 在**离开**主线时用 persist=False 把瞬态
    # `_mainline_detail_mode` 复位为 "log"；会话内选择存在 pref 里，返回时 app.py:961 按 pref 重放。
    # C10 要求的是「返回后仍是常量列」这一**用户可见结果**，不是休眠瞬态的值。
    w.profile_var.set(r4_label)
    w.update()
    away_pref, away_transient = w._mainline_detail_mode_pref, w._mainline_detail_mode
    w.profile_var.set(ml_label)
    w.update()
    check("C10 会话内：切到支线04 时主线**偏好**保留 constants（瞬态按设计复位 log）",
          away_pref == "constants" and away_transient == "log",
          (away_pref, away_transient))
    check("C10 会话内：返回主线后**用户可见结果**仍是「常量列」（模式 + 面板已 place）",
          w._mainline_detail_mode == "constants"
          and w.mainline_constants_panel.winfo_manager() == "place",
          (w._mainline_detail_mode, w.mainline_constants_panel.winfo_manager()))

    # ── C10-4：视图选择**不写入 settings** ────────────────────────────────
    # 强制触发一次真实写盘（否则 _paths_dirty=False 会提前 return，测不到写入内容）
    w._paths_dirty = True
    w._save_paths()
    written = json.loads(settings.read_text(encoding="utf-8"))
    flat = json.dumps(written, ensure_ascii=False)

    def keys_with_mode(node, acc):
        if isinstance(node, dict):
            for k, v in node.items():
                if "detail_mode" in str(k):
                    acc.append(k)
                keys_with_mode(v, acc)
        elif isinstance(node, list):
            for v in node:
                keys_with_mode(v, acc)
        return acc

    found = keys_with_mode(written, [])
    check("C10 写盘后的 settings 中不存在任何 `*_detail_mode` 键",
          not found, found)
    check("C10 写盘后的 settings 中不含字面量 \"constants\"（视图态未落盘）",
          '"constants"' not in flat, flat.count("constants"))
    check("C10 写盘后常量值**确实**落盘（视图不存但值存）",
          written["profiles"]["Mainline"].get("mainline_constants", {}).get(ml_keys[0]) == "ACME-LOGO",
          written["profiles"]["Mainline"].get("mainline_constants"))

    # ── C10-5：即使当前停在「常量列」视图并写盘，重启仍回「处理记录」────────
    check("C10 前置：写盘时主线仍停在常量视图（否则本项无意义）",
          w._mainline_detail_mode == "constants", w._mainline_detail_mode)
    w.destroy()

    w2 = fresh(settings)
    check("C10 重启（配置由停在常量视图的实例写出）后仍为「处理记录」",
          w2._mainline_detail_mode == "log"
          and w2.mainline_constants_panel.winfo_manager() == ""
          and w2.run_button.winfo_viewable(),
          (w2._mainline_detail_mode, w2.mainline_constants_panel.winfo_manager(),
           w2.run_button.winfo_viewable()))

    # ── C10-6：非法枚举回落 log（回归保护）────────────────────────────────
    w2.destroy()
    bad = json.loads(settings.read_text(encoding="utf-8"))
    bad["profiles"]["Mainline"]["mainline_detail_mode"] = "bogus"
    settings.write_text(json.dumps(bad, ensure_ascii=False), encoding="utf-8")
    w3 = fresh(settings)
    check("C10 非法枚举值（bogus）不使启动崩溃且仍为 log",
          w3._mainline_detail_mode == "log",
          w3._mainline_detail_mode)
    w3.destroy()

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        if not ok:
            print(f"  FAIL  {name}")
            if detail is not None:
                print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
