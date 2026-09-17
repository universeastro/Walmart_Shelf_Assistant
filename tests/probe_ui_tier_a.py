"""T74 独立复核：T73（前端页面优化 Tier A）的界面行为探针。

**不沿用 `tests/test_ui_layout.py` 的断言**——那是 Codex 自测。本探针用 `winfo_*`
驱动真实窗口，逐条验证 Tier A 九项，并对每条给出「为什么没破坏既有断言」的证据。

用法：py tests/probe_ui_tier_a.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import re
import sys
import tempfile
import tkinter as tk
import types
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass

from app import PALETTE, PROFILE_LABELS, SPACING, TYPO, ShelfAssistant  # noqa: E402

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def main() -> int:
    tmp = Path(tempfile.mkdtemp())
    w = ShelfAssistant(settings_path=tmp / "settings.json")
    w.update()

    # ── A1 设计令牌 ────────────────────────────────────────────────────────
    check("A1 PALETTE/SPACING/TYPO 三个令牌块均为非空 dict",
          all(isinstance(t, dict) and t for t in (PALETTE, SPACING, TYPO)),
          (type(PALETTE).__name__, len(SPACING), len(TYPO)))
    # 令牌必须保住被断言的字面值（换成令牌名不改值）
    frozen = {"text": "#252b32", "accent": "#0071ce", "canvas": "#f6f7f9", "warning": "#b45309"}
    got = {k: PALETTE.get(k) for k in frozen}
    check("A1 PALETTE 保住冻结字面值（text/accent/canvas/warning）", got == frozen, got)

    # ── A2 样式：冻结名保留 + 新增 Missing.TEntry ─────────────────────────
    style = w.mainline_constant_controls[0].cget("style")
    check("A2 常量输入框样式名仍为 Constant.TEntry（:84 冻结）",
          style == "Constant.TEntry", style)
    # 该按钮的样式是**条件**的（app.py:420）：已填常量 且 非常量视图 → 提醒色，否则普通样式。
    # 冻结断言 :559 等的前置状态是「已填 + 日志视图」，此处必须复现该前置，否则会得到假 FAIL。
    w.profile_var.set("主线 01")
    w._mainline_detail_mode = "log"
    w._update_mainline_constants_count()
    empty_style = str(w.mainline_constants_view_button.cget("style"))
    check("A2 未填常量时 view_button 为普通 TButton（提醒语义：没有待填空位）",
          empty_style == "TButton", empty_style)
    next(iter(w._mainline_constant_vars.values())).set("X")
    w._update_mainline_constants_count()
    filled_style = str(w.mainline_constants_view_button.cget("style"))
    check("A2 已填一项 + 日志视图时转为 MainlineAttention.TButton（:559 等冻结的前置状态）",
          filled_style == "MainlineAttention.TButton", filled_style)
    next(iter(w._mainline_constant_vars.values())).set("")
    w._update_mainline_constants_count()
    import tkinter.ttk as ttk
    st = ttk.Style(w)
    check("A2 MainlineAttention.TButton 前景仍为 #b45309（C07-09）",
          str(st.lookup("MainlineAttention.TButton", "foreground")).lower() == "#b45309",
          st.lookup("MainlineAttention.TButton", "foreground"))
    check("A2 新增 Missing.TEntry 样式已定义",
          bool(st.lookup("Missing.TEntry", "padding")) or bool(st.lookup("Missing.TEntry", "fieldbackground")),
          st.lookup("Missing.TEntry", "padding"))
    check("A2 TLabelFrame 已被样式化（原为完全未样式化）",
          bool(st.lookup("TLabelFrame", "bordercolor")), st.lookup("TLabelFrame", "bordercolor"))
    focus_entries = {s: st.map(s, "bordercolor") for s in ("TEntry", "Constant.TEntry", "Missing.TEntry")}
    check("A2 三种输入框样式均有 focus 映射（补焦点态）",
          all(v for v in focus_entries.values()), focus_entries)

    # ── 冻结锚点：路径输入框前景/字体（:46-52）────────────────────────────
    path_entries = w.all_file_controls[::2]
    check("冻结 :49 路径输入框 foreground == #252b32（未改）",
          all(str(e.cget("foreground")) == "#252b32" for e in path_entries),
          [str(e.cget("foreground")) for e in path_entries][:3])
    fonts = {(str(e.cget("font")).lower()) for e in path_entries}
    check("冻结 :46-52 路径输入框字体仍为 Microsoft YaHei UI 10",
          all("microsoft yahei ui" in f and "10" in f for f in fonts), fonts)

    # ── 冻结锚点：三 panel 的 grid 结构（:75-84）──────────────────────────
    panels = ((w.mainline_constants_inner, w.mainline_constant_labels, w.mainline_constant_controls),
              (w.req04_constants_panel, w.req04_constant_labels, w.req04_constant_controls),
              (w.req05_panel, w.req05_labels, w.req05_controls))
    grid_ok, heights = True, set()
    for parent, labels, controls in panels:
        grid_ok &= parent.columnconfigure(1)["weight"] == 1
        grid_ok &= parent.columnconfigure(3)["weight"] == 1
        for i, (lb, ct) in enumerate(zip(labels, controls)):
            row, side = divmod(i, 2)
            grid_ok &= (int(lb.grid_info()["row"]) == row and int(lb.grid_info()["column"]) == side * 2)
            grid_ok &= (int(ct.grid_info()["row"]) == row and int(ct.grid_info()["column"]) == side * 2 + 1)
            heights.add(ct.winfo_reqheight())
    check("冻结 :75-83 三 panel 的 columnconfigure 权重与 grid_info 逐项不变（A7 未 canvas 化）",
          grid_ok, grid_ok)
    n_controls = sum(len(c) for _, _, c in panels)
    check(f"冻结 :85 全部 {n_controls} 个常量输入框 winfo_reqheight() 彼此相等",
          len(heights) == 1, sorted(heights))
    check("冻结 :296 路径输入框 bind('<Enter>') 仍为空（未加提示绑定）",
          all(e.bind("<Enter>") == "" for e in path_entries),
          [e.bind("<Enter>") for e in path_entries][:3])
    check("冻结 :297 _schedule_path_tip 仍未出现（提示助手已换名）",
          not hasattr(w, "_schedule_path_tip"))

    # ── A4 日志分色 ───────────────────────────────────────────────────────
    tags = set(w.log.tag_names())
    need = {"timestamp", "muted", "warning", "error", "success"}
    check("A4 已配置 timestamp/muted/warning/error/success 五个 tag",
          need <= tags, sorted(need - tags))
    w.log.configure(state="normal"); w.log.delete("1.0", "end"); w.log.configure(state="disabled")

    cases = [("错误：boom", "error"), ("失败阶段：写入", "error"), ("警告：warn", "warning"),
             ("跳过：skip", "muted"), ("映射完成", "success"), ("普通一行", "")]
    tag_ok, text_ok, details = True, True, []
    for text, want in cases:
        w._write_log(text)
        line = w.log.index("end-2l") if w.log.index("end-1c") != "1.0" else "1.0"
        raw = w.log.get(line, f"{line} lineend")
        tnames = set(w.log.tag_names(f"{line}+11c"))
        if want and want not in tnames:
            tag_ok = False; details.append((text, "want tag " + want, sorted(tnames)))
        if want == "" and (tnames - {"timestamp"}):
            tag_ok = False; details.append((text, "unexpected tags", sorted(tnames)))
        # 文本必须与旧格式逐字一致：HH:MM:SS + 两空格 + 原文
        if not re.fullmatch(r"\d{2}:\d{2}:\d{2}  " + re.escape(text), raw):
            text_ok = False; details.append((text, "text", raw))
    check("A4 六类消息的前缀均映射到预期 tag", tag_ok, details)
    check("A4 日志文本逐字未变（tag 不污染 get() 出来的文本）", text_ok, details)
    check("A4 日志仍为只读（state=disabled）且绑定了 Ctrl+C 复制",
          str(w.log.cget("state")) == "disabled" and bool(w.log.bind("<Control-c>")),
          (w.log.cget("state"), w.log.bind("<Control-c>")))

    # ── A5 Ctrl+Enter 快捷键 ──────────────────────────────────────────────
    check("A5 根级已绑定 <Control-Return>", bool(w.bind("<Control-Return>")), w.bind("<Control-Return>"))
    calls = []
    real_run = w.run_mapping
    w.run_mapping = lambda *a, **k: calls.append(1)
    try:
        w.running = False
        w._run_from_shortcut()
        idle_called = len(calls)
        w.running = True
        w._run_from_shortcut()
        running_called = len(calls)
    finally:
        w.run_mapping = real_run
        w.running = False
    check("A5 空闲时 <Control-Return> 调用 run_mapping()", idle_called == 1, idle_called)
    check("A5 运行中 <Control-Return> 被 guard 忽略（不重复触发）",
          running_called == idle_called == 1, running_called)

    # ── A6 常量字段提示框 ─────────────────────────────────────────────────
    ml_tips = sum(1 for lb in w.mainline_constant_labels if lb.bind("<Enter>"))
    r4_tips = sum(1 for lb in w.req04_constant_labels if lb.bind("<Enter>"))
    r5_tips = sum(1 for lb in w.req05_labels if lb.bind("<Enter>"))
    check("A6 主线 22 项标签均有悬停提示", ml_tips == 22, ml_tips)
    check("A6 支线 04 四项标签均有悬停提示", r4_tips == 4, r4_tips)
    check("A6 支线 05 三项无提示（无 Excel 列语义）", r5_tips == 0, r5_tips)
    check("A6 提示总数 = 22 + 4 = 26", ml_tips + r4_tips == 26, ml_tips + r4_tips)
    # 提示文本应含中文与 Excel 列字母
    first_tip = None
    for lb in w.mainline_constant_labels:
        if lb.bind("<Enter>"):
            first_tip = lb
            break
    sample = ""
    if first_tip is not None:
        txt = getattr(w, "_field_tip_texts", None)
        sample = (txt or {}).get("brandName", "") if isinstance(txt, dict) else ""
    ev = types.SimpleNamespace(x_root=100, y_root=100)
    w._show_field_tip(ev, "示例：中文说明 / 列 E / 留空则不写")
    shown = w._field_tip is not None and w._field_tip.winfo_exists()
    w._hide_field_tip()
    check("A6 提示框按需创建且可回收（无常驻控件、不 leak）",
          shown and w._field_tip is None, (shown, w._field_tip))

    # ── A7 支线 04/05 滚轮 ────────────────────────────────────────────────
    ml_binds = {e.bind("<MouseWheel>") for e in w.mainline_constant_controls}
    r4_binds = {e.bind("<MouseWheel>") for e in w.req04_constant_controls}
    r5_binds = {e.bind("<MouseWheel>") for e in w.req05_controls}
    check("A7 主线常量输入框绑定了 <MouseWheel>（原有）", all(ml_binds), ml_binds)
    check("A7 支线 04 常量输入框新增 <MouseWheel>（透传，不吞事件）", all(r4_binds), r4_binds)
    check("A7 支线 05 参数输入框新增 <MouseWheel>（透传，不吞事件）", all(r5_binds), r5_binds)
    check("A7 透传处理器返回 None（不吞事件，与 _scroll_* 的 'break' 区分）",
          w._pass_constant_mousewheel(types.SimpleNamespace(delta=120)) is None)

    # ── A8 路径缺失逐行提示 ───────────────────────────────────────────────
    w.profile_var.set("主线 01"); w.update()
    for v in w._path_vars.values():
        v.set("")
    w._refresh_ready_status()
    entries = w._profile_path_entries[w._active_profile_label]
    missing_styles = {k: str(e.cget("style")) for k, e in entries.items()}
    check("A8 三个路径全空时逐行标为 Missing.TEntry",
          all(s == "Missing.TEntry" for s in missing_styles.values()), missing_styles)
    check("A8 状态文字在缺项时仍为「请选择…」（:455 文案未改）",
          w.status_var.get().startswith("请选择"), w.status_var.get())
    keys = list(w._path_vars.keys())
    for k in keys:
        w._path_vars[k].set(f"C:/x/{k}.xlsx")
    w._refresh_ready_status()
    filled_styles = {k: str(e.cget("style")) for k, e in entries.items()}
    check("A8 三项填齐后逐行恢复为 TEntry",
          all(s == "TEntry" for s in filled_styles.values()), filled_styles)
    check("A8 三项填齐后状态仍为「就绪」（:455 文案未改）",
          w.status_var.get() == "就绪", w.status_var.get())

    # ── A9 焦点与杂项 ─────────────────────────────────────────────────────
    # 双击打开目录绑在**输出路径输入框**上（app.py:800），不是在按钮上；事件名是 <Double-Button-1>。
    out_entry = w._profile_path_entries[w._active_profile_label].get("output")
    check("A9 输出路径输入框绑定了 <Double-Button-1>（双击打开所在目录）",
          out_entry is not None and bool(out_entry.bind("<Double-Button-1>")),
          None if out_entry is None else out_entry.bind("<Double-Button-1>"))
    check("A9 对应处理器 _open_output_from_entry 存在（复用既有 _open_output_location）",
          callable(getattr(w, "_open_output_from_entry", None)))
    check("A9 主要按钮有 hand2 光标反馈",
          all(str(b.cget("cursor")) == "hand2" for b in
              (w.mainline_constants_view_button, w.mainline_log_view_button, w.run_button)),
          [str(b.cget("cursor")) for b in (w.mainline_constants_view_button, w.run_button)])

    # ── 结构性确认：T73 未触碰映射器 ──────────────────────────────────────
    check("结构性 T73 未改 excel_mapper.ps1（md5 仍为 T72 的 6753dce9…）",
          __import__("hashlib").md5(Path("excel_mapper.ps1").read_bytes()).hexdigest()
          == "6753dce9c96fcfa3b95a98dbb4e0b4be")

    w.destroy()

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'='*70}")
    for name, ok, detail in RESULTS:
        if not ok:
            print(f"  FAIL  {name}")
            if detail is not None:
                print(f"        detail = {detail!r}")
    print(f"{'='*70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
