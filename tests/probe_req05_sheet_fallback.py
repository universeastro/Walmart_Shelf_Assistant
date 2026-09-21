"""T79 独立复核：T78「填充物流信息 源工作表优先 Sheet0，缺失时按表头选唯一候选」。

**独立于 `tests/verify_req05.ps1`（Codex 自测）**：本探针自建夹具、自跑映射器、自断言。
夹具用 pywin32 构造（而非像 Codex 那样补丁 `模板A.xls` 的副本），四个场景互不相同：

  A 改名成功   —— 无 `Sheet0`，唯一表头候选  → 应成功 306 行
  B 零候选     —— 无任何表头候选            → 应失败且**不留输出**
  C 多候选     —— 无 `Sheet0`，两个表头候选  → 应失败且**不留输出**
  D **优先 Sheet0** —— `Sheet0` 与另一候选**同时存在** → 应**选中 `Sheet0` 成功**，不得报歧义

D 是 Codex 未覆盖的一条（它的「改名成功」夹具里根本没有 `Sheet0`）。若实现里
`Sheet0` 的早返回被去掉，A/B/C 仍会全绿，只有 D 会红——这正是本探针的价值。

用法：py tests/probe_req05_sheet_fallback.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass

import win32com.client  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
SRC_TEMPLATE = ROOT / "文件" / "05" / "模板A.xls"
TGT_TEMPLATE = ROOT / "文件" / "05" / "模板B.xlsx"
MAPPER = ROOT / "excel_mapper.ps1"

HEADER = "自定义"
RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def md5(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def run_mapper(source: Path, out: Path) -> tuple[int, dict | str]:
    """跑映射器；返回 (退出码, 末行 JSON 或原文)。"""
    cmd = [
        "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
        "-SourcePath", str(source), "-TargetPath", str(TGT_TEMPLATE), "-OutputPath", str(out),
        "-Profile", "Req05", "-ShippingTemplateId", "x", "-FulfillmentCenterId", "y",
        "-ActionType", "z",
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    raw = lines[-1] if lines else ""
    try:
        return proc.returncode, json.loads(raw)
    except (ValueError, json.JSONDecodeError):
        return proc.returncode, raw


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="t79-req05-"))
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    fixtures: dict[str, Path] = {}

    def copy_template(name: str) -> Path:
        destination = tmp / name
        shutil.copyfile(SRC_TEMPLATE, destination)
        return destination

    try:
        # ── 场景 A：把 Sheet0 改名 → 无 Sheet0，唯一表头候选（col D 的「自定义」）──
        renamed = copy_template("renamed.xls")
        book = excel.Workbooks.Open(str(renamed))
        try:
            book.Worksheets.Item("Sheet0").Name = "我的选品表"
            book.Save()
        finally:
            book.Close(False)
        fixtures["A 改名（无 Sheet0，唯一候选）"] = renamed

        # ── 场景 B：无任何表头候选（清掉 D1 的「自定义」）────────────────────
        zero = copy_template("zero.xls")
        book = excel.Workbooks.Open(str(zero))
        try:
            book.Worksheets.Item("Sheet0").Name = "无表头表"
            book.Worksheets.Item("无表头表").Cells(1, 4).Value = "Not SKU"
            book.Save()
        finally:
            book.Close(False)
        fixtures["B 零候选"] = zero

        # ── 场景 C：无 Sheet0，两个候选 → 歧义 ──────────────────────────────
        multi = copy_template("multi.xls")
        book = excel.Workbooks.Open(str(multi))
        try:
            book.Worksheets.Item("Sheet0").Name = "候选甲"
            second = book.Worksheets.Add(After=book.Worksheets.Item(book.Worksheets.Count))
            second.Name = "候选乙"
            second.Cells(1, 4).Value = HEADER
            book.Save()
        finally:
            book.Close(False)
        fixtures["C 多候选（无 Sheet0）"] = multi

        # ── 场景 D：Sheet0 **存在**，同时另有一个候选 → 必须选中 Sheet0 ──────
        priority = copy_template("priority.xls")
        book = excel.Workbooks.Open(str(priority))
        try:
            extra = book.Worksheets.Add(After=book.Worksheets.Item(book.Worksheets.Count))
            extra.Name = "另一候选"
            extra.Cells(1, 4).Value = HEADER
            book.Save()
        finally:
            book.Close(False)
        fixtures["D Sheet0 优先"] = priority
    finally:
        excel.Quit()

    check("夹具就绪：四个场景的工作簿均已生成",
          len(fixtures) == 4 and all(p.is_file() for p in fixtures.values()),
          {k: v.name for k, v in fixtures.items()})

    src_hash_before = md5(SRC_TEMPLATE)

    # ── A：改名后应成功，306 行 ────────────────────────────────────────────
    out_a = tmp / "out_a.xlsx"
    code_a, res_a = run_mapper(fixtures["A 改名（无 Sheet0，唯一候选）"], out_a)
    check("A 无 Sheet0、唯一表头候选 → 退出码 0",
          code_a == 0, (code_a, res_a if isinstance(res_a, str) else res_a.get("message")))
    check("A 写入摘要 rowsRead/rowsWritten 均为 306",
          isinstance(res_a, dict) and res_a.get("rowsRead") == 306 and res_a.get("rowsWritten") == 306,
          res_a if isinstance(res_a, str) else {k: res_a.get(k) for k in ("rowsRead", "rowsWritten")})
    check("A 输出文件已生成", out_a.is_file(), str(out_a))

    # ── B：零候选 → 失败且不留输出 ─────────────────────────────────────────
    out_b = tmp / "out_b.xlsx"
    code_b, res_b = run_mapper(fixtures["B 零候选"], out_b)
    check("B 零候选 → 退出码非 0", code_b != 0, code_b)
    check("B 零候选 → **不留输出文件**", not out_b.exists(), str(out_b))
    check("B 零候选 → 提示可读且指明未找到表头",
          isinstance(res_b, dict) and "未找到包含" in str(res_b.get("message", ""))
          and "自定义SKU" in str(res_b.get("message", "")),
          res_b.get("message") if isinstance(res_b, dict) else res_b)

    # ── C：多候选且无 Sheet0 → 失败且不留输出 ──────────────────────────────
    out_c = tmp / "out_c.xlsx"
    code_c, res_c = run_mapper(fixtures["C 多候选（无 Sheet0）"], out_c)
    check("C 多候选（无 Sheet0）→ 退出码非 0", code_c != 0, code_c)
    check("C 多候选（无 Sheet0）→ **不留输出文件**", not out_c.exists(), str(out_c))
    check("C 多候选 → 提示列出候选工作表名（候选甲/候选乙）",
          isinstance(res_c, dict) and "多个源工作表" in str(res_c.get("message", ""))
          and "候选甲" in str(res_c.get("message", "")) and "候选乙" in str(res_c.get("message", "")),
          res_c.get("message") if isinstance(res_c, dict) else res_c)

    # ── D：Sheet0 与另一候选并存 → 必须选 Sheet0 成功（优先规则）────────────
    out_d = tmp / "out_d.xlsx"
    code_d, res_d = run_mapper(fixtures["D Sheet0 优先"], out_d)
    check("D Sheet0 与另一候选并存 → 退出码 0（优先 Sheet0，不报歧义）",
          code_d == 0, (code_d, res_d if isinstance(res_d, str) else res_d.get("message")))
    check("D 写入摘要 306 行（证明选中的是 Sheet0 那张含 306 行的表）",
          isinstance(res_d, dict) and res_d.get("rowsRead") == 306
          and res_d.get("rowsWritten") == 306,
          res_d if isinstance(res_d, str) else {k: res_d.get(k) for k in ("rowsRead", "rowsWritten")})
    check("D 输出文件已生成", out_d.is_file(), str(out_d))

    # ── 原始文件未被修改 ───────────────────────────────────────────────────
    check("四个场景全程未修改原始 文件/05/模板A.xls（md5 不变）",
          md5(SRC_TEMPLATE) == src_hash_before, md5(SRC_TEMPLATE))

    # ── 失败路径不留映射器临时文件 ─────────────────────────────────────────
    leftovers = list(tmp.glob(".walmart_shelf_assistant_*"))
    check("失败路径未留下映射器临时文件", not leftovers, [p.name for p in leftovers])

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        if not ok:
            print(f"  FAIL  {name}")
            if detail is not None:
                print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    print(f"夹具目录（保留供人工复核）：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
