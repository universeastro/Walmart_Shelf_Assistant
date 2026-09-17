"""垂直余量度量门（T73/T74）。

背景：`tests/test_ui_layout.py:23-44` 在 `720x620` 下断言 `log.winfo_height() >= 60`，
而实测只有 **66 px** —— `log_frame` 是唯一的 `pack(fill="both", expand=True)` 控件，
其余控件任何垂直加高都从这 6 px 里扣。所以任何改变垂直尺寸的改动都必须附前后对照。

用法（仓库根目录）：
    py tests/measure_ui_budget.py            # 打印表格 + 与基线对照 + 门限判定
    py tests/measure_ui_budget.py --json     # 机器可读

退出码：0 = 全部门限通过；1 = 有门限失败。

⚠ 两个数不可混用：**处理记录视图**的 `log` 在 `720x620` 下是 66 px，
而**常量列视图**下同一 widget 是 456 px（该视图把固定栈全部 `pack_forget()` 了）。相差 7 倍。
"""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

# Windows 控制台默认不是 UTF-8，中文结论会变成乱码。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass


from app import PROFILE_LABELS, ShelfAssistant  # noqa: E402

SIZES = ("720x620", "880x680", "1100x800")
ASCII_NAME = {label: name for label, name in PROFILE_LABELS.items()}

# 2026-09-16 基线，app.py md5 846922071b4d3370551b6bc4f9ec3ef5（含 Codex T72 改动）。
# logview_log_h 采集自「处理记录视图」，constview_log_h 仅作参考（不参与断言）。
BASELINE = {
    "720x620": {"logview_log_h": 66, "constview_log_h": 456, "ratio": 1.054},
    "880x680": {"logview_log_h": 126, "constview_log_h": 516, "ratio": 1.201},
    "1100x800": {"logview_log_h": 246, "constview_log_h": 636, "ratio": 1.496},
}

LOG_MIN_HEIGHT = 60          # 断言要求 `>= 60`；门限要求严格大于它
RATIO_MIN = 8 / 11           # test_ui_layout.py:702 的 `>= 8/11`


def measure() -> dict:
    window = ShelfAssistant(settings_path=Path(tempfile.mkdtemp()) / "settings.json")
    window.update()
    rows = []
    try:
        for size in SIZES:
            window.geometry(size)
            window.update()
            for label, name in ASCII_NAME.items():
                window.profile_var.set(label)
                window.update()

                # 处理记录视图 —— 断言测的就是这个
                window.mainline_log_view_button.invoke()
                window.update()
                logview_log_h = window.log.winfo_height()

                # 常量列视图 —— 固定栈被 pack_forget，整块高度归 log_frame
                window.mainline_constants_view_button.invoke()
                window.update()
                constview_log_h = window.log.winfo_height()
                canvas_h = window.mainline_constants_canvas.winfo_height()
                inner_h = window.mainline_constants_inner.winfo_reqheight()

                rows.append({
                    "size": size,
                    "profile": name,
                    "logview_log_h": logview_log_h,
                    "constview_log_h": constview_log_h,
                    "canvas_h": canvas_h,
                    "inner_h": inner_h,
                    "ratio": round(canvas_h / inner_h, 3) if inner_h else None,
                })
    finally:
        window.destroy()
    return {"rows": rows, "baseline": BASELINE}


def main() -> int:
    as_json = "--json" in sys.argv
    data = measure()
    rows, failures = data["rows"], []

    if as_json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(f"{'size':>9}  {'profile':<9} {'logview':>7} {'constview':>9} "
              f"{'canvas':>7} {'inner':>6} {'ratio':>6}   vs baseline")
        for r in rows:
            base = BASELINE[r["size"]]
            d_log = r["logview_log_h"] - base["logview_log_h"]
            d_ratio = r["ratio"] - base["ratio"]
            print(f"{r['size']:>9}  {r['profile']:<9} {r['logview_log_h']:>7} "
                  f"{r['constview_log_h']:>9} {r['canvas_h']:>7} {r['inner_h']:>6} "
                  f"{r['ratio']:>6.3f}   log{d_log:+d} ratio{d_ratio:+.3f}")

    # 门限 1：`720x620` 下处理记录视图的 log 必须严格大于断言下限
    tight = [r for r in rows if r["size"] == "720x620"]
    for r in tight:
        if r["logview_log_h"] <= LOG_MIN_HEIGHT:
            failures.append(
                f"{r['size']} {r['profile']}: logview_log_h={r['logview_log_h']} "
                f"<= {LOG_MIN_HEIGHT}（断言要求 >= {LOG_MIN_HEIGHT}，已无余量）"
            )

    # 门限 2：五个方案在同一尺寸下的 log 高度必须相等（否则是某方案把高度吃掉了）
    for size in SIZES:
        heights = {r["logview_log_h"] for r in rows if r["size"] == size}
        if len(heights) != 1:
            failures.append(f"{size}: 五个方案的 logview_log_h 不一致：{sorted(heights)}")

    # 门限 3：常量面板 canvas/inner 比值
    for r in rows:
        if r["ratio"] is None:
            failures.append(f"{r['size']} {r['profile']}: inner_h 为 0，无法计算比值")
        elif r["ratio"] < RATIO_MIN:
            failures.append(
                f"{r['size']} {r['profile']}: canvas/inner={r['ratio']:.3f} < {RATIO_MIN:.3f}"
            )

    if not as_json:
        print()
        if failures:
            print(f"FAIL —— {len(failures)} 项门限未过：")
            for f in failures:
                print(f"  - {f}")
        else:
            print("PASS —— 全部门限通过"
                  f"（720x620 logview_log_h={tight[0]['logview_log_h']} > {LOG_MIN_HEIGHT}，"
                  f"比值下限 {RATIO_MIN:.3f}）")

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
