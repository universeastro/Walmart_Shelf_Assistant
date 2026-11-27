"""垂直余量度量门（T73/T74，2026-11-26 T101 改口径）。

背景：早期日志区嵌在主窗口里，`tests/test_ui_layout.py` 在 `720x620` 下断言
`log.winfo_height() >= 60`，而当时实测只有 66 px —— 任何垂直加高都从这点余量里扣，
所以任何改变垂直尺寸的改动都必须附前后对照。

**T101 / C14 之后日志区已移入独立浮窗，`log_frame` 与 `LOG_AREA_MIN_HEIGHT` 都不存在了**，
本脚本改为度量仍然吃垂直空间的页面区，并额外确认「打开浮窗不改变主窗口布局」：

- 门限 1：每个方案在每个尺寸下 `page_view` 高度 >= `PAGE_AREA_MIN_HEIGHT`（120）。
- 门限 2：同一尺寸下五个单方案页的 `page_view` 高度必须相等（否则是某方案把高度吃掉了）。
  合并页内容更高（459 px），只记录、不参与这条等值判定。
- 门限 3：打开常量列浮窗后 `page_view` 高度不变（浮窗不抢主窗口空间）。
- 门限 4：常量面板 canvas/inner 比值 >= 8/11（面板内容没有被过度裁剪）。

用法（仓库根目录）：
    py tests/measure_ui_budget.py            # 打印表格 + 门限判定
    py tests/measure_ui_budget.py --json     # 机器可读

退出码：0 = 全部门限通过；1 = 有门限失败。
"""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import COMBO_LABEL, PAGE_AREA_MIN_HEIGHT, PROFILE_LABELS, ShelfAssistant

SIZES = ("720x620", "880x680", "1100x800")
ASCII_NAME = {label: name for label, name in PROFILE_LABELS.items()}
# 合并页内容最高、也是唯一会滚动的页面，单独记一行（name 用短的英文便于对齐）。
COMBO_NAME = "Combo"
CONSTANTS_PROFILE = "商品基础数据"   # 常量最多的一页，用来量面板 canvas/inner
RATIO_MIN = 8 / 11                   # 与 pages 滚动视口的历史下限一致


def measure() -> dict:
    window = ShelfAssistant(settings_path=Path(tempfile.mkdtemp()) / "settings.json")
    window.geometry("+4000+4000")
    window.update()
    rows = []
    try:
        for size in SIZES:
            window.geometry(size)
            window.update()
            extended = [(COMBO_LABEL, COMBO_NAME)]
            for label, name in list(ASCII_NAME.items()) + extended:
                combo = label == COMBO_LABEL
                window.profile_var.set(label)
                window.update()
                page_h = window.page_view.winfo_height()
                canvas_h = window.page_canvas.winfo_height()
                before = page_h
                # 有常量的方案才打开浮窗；打开后主窗口高度不得变化。
                # 合并页的物流常量是行内折叠面板，没有这个按钮，直接跳过。
                if label != COMBO_LABEL and window.mainline_constants_view_button.winfo_manager():
                    window.mainline_constants_view_button.invoke()
                    window.update()
                    after = window.page_view.winfo_height()
                    window.mainline_constants_view_button.invoke()
                    window.update()
                else:
                    after = before
                rows.append({
                    "size": size,
                    "profile": name,
                    "combo": combo,
                    "extended": label == COMBO_LABEL,
                    "page_h": page_h,
                    "canvas_h": canvas_h,
                    "page_h_with_window": after,
                    # 本页自身的内容高度：pages 是所有页面叠在同一个格子里，
                    # 直接读 pages.winfo_reqheight() 拿到的是「最高的那一页」，
                    # 会把合并页误记成别的页面的高度。
                    "content_h": window._profile_pages[label].winfo_reqheight(),
                })

        # 常量面板 canvas/inner（最大的一页，窗口打开时才量得准）
        window.geometry("1100x800")
        window.profile_var.set(CONSTANTS_PROFILE)
        window.update()
        window.mainline_constants_view_button.invoke()
        window.update()
        canvas_h = window.mainline_constants_canvas.winfo_height()
        inner_h = window.mainline_constants_inner.winfo_reqheight()
        window.mainline_constants_view_button.invoke()
        window.update()
    finally:
        window.destroy()
    return {
        "rows": rows,
        "constants_panel": {
            "canvas_h": canvas_h,
            "inner_h": inner_h,
            "ratio": round(canvas_h / inner_h, 3) if inner_h else None,
        },
    }


def main() -> int:
    as_json = "--json" in sys.argv
    data = measure()
    rows, failures = data["rows"], []
    panel = data["constants_panel"]

    if as_json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(f"{'size':>9}  {'profile':<9} {'page_h':>7} {'canvas':>7} {'with_window':>12} {'content':>8}")
        for r in rows:
            content = str(r["content_h"])
            print(f"{r['size']:>9}  {r['profile']:<9} {r['page_h']:>7} "
                  f"{r['canvas_h']:>7} {r['page_h_with_window']:>12} {content:>8}")

    # 门限 1：页面区不得低于下限
    for r in rows:
        if r["page_h"] < PAGE_AREA_MIN_HEIGHT:
            failures.append(
                f"{r['size']} {r['profile']}: page_h={r['page_h']} < {PAGE_AREA_MIN_HEIGHT}"
            )

    # 门限 2：同一尺寸下五个单方案页面区高度一致（合并页只记录，不参与等值判定）
    for size in SIZES:
        heights = {r["page_h"] for r in rows if r["size"] == size and not r["extended"]}
        if len(heights) != 1:
            failures.append(f"{size}: 五个单方案页的 page_h 不一致：{sorted(heights)}")

    # 门限 3：打开常量列浮窗不改变主窗口布局
    for r in rows:
        if r["page_h_with_window"] != r["page_h"]:
            failures.append(
                f"{r['size']} {r['profile']}: 打开浮窗后 page_h 从 {r['page_h']} "
                f"变为 {r['page_h_with_window']}"
            )

    # 门限 4：常量面板 canvas/inner 比值
    if panel["ratio"] is None:
        failures.append("常量面板 inner_h 为 0，无法计算比值")
    elif panel["ratio"] < RATIO_MIN:
        failures.append(f"常量面板 canvas/inner={panel['ratio']:.3f} < {RATIO_MIN:.3f}")

    if not as_json:
        print()
        if failures:
            print(f"FAIL —— {len(failures)} 项门限未过：")
            for item in failures:
                print(f"  - {item}")
        else:
            tight = [r for r in rows if r["size"] == "720x620"]
            fit_note = []
            for name in (COMBO_NAME,):
                row = [r for r in rows if r["profile"] == name and r["size"] == "1100x800"][0]
                fits = "不需滚动" if row["content_h"] <= row["page_h"] else "需滚动"
                fit_note.append(
                    f"{row['profile']} 1100x800 内容 {row['content_h']} px / 视口 {row['page_h']} px，{fits}"
                )
            print("PASS —— 全部门限通过"
                  f"（720x620 page_h={tight[0]['page_h']} >= {PAGE_AREA_MIN_HEIGHT}，"
                  f"常量面板比值 {panel['ratio']:.3f} >= {RATIO_MIN:.3f}；" + "；".join(fit_note) + "）")

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
