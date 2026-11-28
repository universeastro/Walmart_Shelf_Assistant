"""验证可滚动区域「框内滚轮即可滑动」的滚动逻辑（直接调用方法，绕过 event_generate 限制）。

event_generate("<MouseWheel>") 无法在无头环境可靠模拟真实滚轮（tkinter 限制），
因此这里直接调用 _scroll_constants / _scroll_page_view / _global_mousewheel，
验证滚动逻辑正确：方向、命中、放行、canvas 边界。
"""
import sys, tempfile
from pathlib import Path
sys.path.insert(0, r"D:\Walmart Shelf Assistant")
from app import ShelfAssistant


class WheelEvent:
    def __init__(self, delta, widget=None, x_root=0, y_root=0):
        self.delta = delta
        self.widget = widget
        self.x_root = x_root
        self.y_root = y_root


def main():
    t = tempfile.TemporaryDirectory()
    w = ShelfAssistant(settings_path=Path(t.name) / "s.json")
    w.geometry("900x680+4000+4000")
    w.update()

    results = []
    def check(name, ok):
        results.append(ok)
        print(f"  [{'PASS' if ok else 'FAIL'}] {name}")

    def scrolled(canvas, before):
        after = canvas.yview()
        return abs(after[0] - before[0]) > 1e-6 or abs(after[1] - before[1]) > 1e-6

    # ===== 主页面（一键生成，内容溢出 880 > 视口 400）=====
    # 一键生成页不再有行内物流常量面板（2026-11-28 裁决：物流常量只在「常量列」浮窗里填），
    # 页面高度只由三块任务的行决定。滚轮向上验证需要先从底部开始，故先 moveto(1.0)。
    w._show_profile_page("一键生成"); w.update()
    w.page_canvas.yview_moveto(1.0)
    w.update_idletasks()

    print("=== 主页面 ===")
    print("  page_canvas yview:", w.page_canvas.yview())

    # 向上滚（页面在底部，delta>0 向上有效）
    b = w.page_canvas.yview()
    w._scroll_page_view(WheelEvent(120))
    w.update_idletasks()
    check(f"普通控件 _scroll_page_view 向上滚 ({b}->{w.page_canvas.yview()})", scrolled(w.page_canvas, b))

    # 全局兜底命中主页面 entry（直接传控件验证 _is_descendant 命中链；坐标命中
    # 依赖真实屏幕坐标，无头 +4000 离屏环境不可靠，已在 _verify_coord_hit 单独验证）
    entry = w._triple_entries["req02_target"]
    b = w.page_canvas.yview()
    w._global_mousewheel(WheelEvent(120, entry))
    w.update_idletasks()
    check(f"全局兜底命中普通输入框 ({b}->{w.page_canvas.yview()})", scrolled(w.page_canvas, b))

    # ===== 一键生成常量弹窗（22 + 4 + 3，物流组在最下方，要能滚到）=====
    w._select_constants_panel("一键生成"); w.update()
    w.constants_window.show(); w.update(); w.update_idletasks()

    print("\n=== 一键生成常量弹窗 ===")
    tc = w.triple_constants_canvas
    print("  triple canvas yview:", tc.yview())

    # 全局兜底命中物流常量输入框（浮窗内第三组）→ 滚动该弹窗的画布
    b = tc.yview()
    w._global_mousewheel(WheelEvent(-120, w.triple_req05_controls[0]))
    w.update_idletasks()
    check(f"全局兜底命中物流常量输入框 ({b}->{tc.yview()})", scrolled(tc, b))

    # ===== 常量弹窗（上架全流程，内容 592 > 视口 478）=====
    w._show_profile_page("上架全流程"); w.update()
    w._select_constants_panel("上架全流程"); w.update()
    w.constants_window.show(); w.update(); w.update_idletasks()

    print("\n=== 上架全流程常量弹窗 ===")
    print("  chain canvas yview:", w.chain_constants_canvas.yview())

    c = w.chain_constants_canvas
    # 向下滚（在顶部，delta<0 向下有效）
    b = c.yview()
    w._scroll_constants(WheelEvent(-120), c)
    w.update_idletasks()
    check(f"常量 entry _scroll_constants 向下滚 ({b}->{c.yview()})", scrolled(c, b))

    # 全局兜底命中 chain entry（直接传控件验证命中链）
    b = c.yview()
    w._global_mousewheel(WheelEvent(-120, w.chain_mainline_controls[0]))
    w.update_idletasks()
    check(f"全局兜底命中 chain 常量输入框 ({b}->{c.yview()})", scrolled(c, b))

    # 全局兜底命中 hint label
    b = c.yview()
    w._global_mousewheel(WheelEvent(-120, w.chain_hint_label))
    w.update_idletasks()
    check(f"全局兜底命中 hint label ({b}->{c.yview()})", scrolled(c, b))

    # ===== 日志 Text 放行 =====
    print("\n=== 日志 Text 放行 ===")
    check("日志 Text 滚轮放行（返回 None 不拦截）", w._global_mousewheel(WheelEvent(-120, w.log)) is None)

    w.destroy()
    t.cleanup()

    passed = sum(results)
    print(f"\n=== 总计 {passed}/{len(results)} 通过 ===")
    return passed == len(results)


if __name__ == "__main__":
    sys.exit(0 if main() else 1)
