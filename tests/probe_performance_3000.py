"""T79 独立复核：优化 01 标准 6 / 优化 02 标准 9 —— 「3000 行规模下总耗时不劣化到 40 秒门槛以上」。

契约原文（`PROJECT.md`）：
  · 优化 01 标准 6：「3000 行规模下总耗时不劣化到 40 秒门槛以上（T55/T58 门槛）」
  · 优化 02 标准 9：同上

**只计映射器本身的墙钟时间**（`subprocess` 前后的 `time.perf_counter()`），
不含夹具生成、不含结果校验——那两者在 T55/T58 的口径里不算「总耗时」。

夹具：
  · 商品基础数据：用现成工具 `tests/make_multirow_fixture.ps1 -Rows 3000` 生成。
  · 上传价格数据 / 物流数据：现成 verify 脚本把行数硬编码成 306，无 3000 行夹具，
    故本探针**用各自真实 A 模板的既有数据行循环填充**到 3000 行（只写值，不复制格式；
    性能测试不需要格式）。这样测的是**同一份真实表头结构**下的规模效应。

用法：py tests/probe_performance_3000.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass

import win32com.client  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
MAPPER = ROOT / "excel_mapper.ps1"
MAKE_MULTIROW = ROOT / "tests" / "make_multirow_fixture.ps1"
XL_UP = -4162
TARGET_ROWS = 3000
LIMIT_SECONDS = 40.0

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def extend_source(excel, source: Path, destination: Path, sheet_names, rows: int) -> dict:
    """把 source 复制一份，对每个 sheet 用其既有数据行循环填充到 rows 行（只写值）。"""
    shutil.copyfile(source, destination)
    book = excel.Workbooks.Open(str(destination))
    info = {}
    try:
        for name in sheet_names:
            sheet = book.Worksheets.Item(name)
            last = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
            header_row = 1
            ncols = sheet.UsedRange.Columns.Count
            first_data = header_row + 1
            if last < first_data:
                info[name] = {"rows": 0, "note": "无数据行"}
                continue
            # 取实际用到的列数（上限 60，避免 255 列的噪声）
            ncols = min(ncols, 60)
            block = sheet.Range(sheet.Cells(first_data, 1), sheet.Cells(last, ncols)).Value
            block = [list(r) for r in (block if isinstance(block, tuple) else [block])]
            # ⚠ 两处夹具陷阱（初版都踩了，均非产品缺陷）：
            #   ① UsedRange 里混有**整行空白**（样式撑出来的）→ 循环后会产生空行，
            #      被映射器按既有规则跳过，写入行数不足 3000；
            #   ② 循环会**重复 SKU**，而映射器对重复 SKU 是 fail-closed 直接报错的
            #      （这是正确的防错设计，不是缺陷）。
            #   故：滤掉空行，并给第 1 列（各表都是 SKU 列）加**按下标唯一**的后缀。
            #   两张表用同一条后缀规则 → 按 SKU 的连接关系不被破坏。
            block = [r for r in block if r and r[0] not in (None, "")]
            if not block:
                info[name] = {"rows": 0, "note": "无有效数据行"}
                continue

            #   ③ SKU 后缀必须**只按下标**生成、且不掺入原值：上传价格数据 的两张源表
            #      有效行数不同，若用「原值+下标」两张表在第 i 行就对不上，按 SKU 的连接会断。
            # block 绑成默认参数：这是本轮的数据块，不该被下一轮循环覆盖（B023）。
            def cycle(i: int, block=block) -> list:
                row = list(block[i % len(block)])
                row[0] = f"SEED{i:05d}"
                return row

            sheet.Range(sheet.Cells(first_data, 1),
                        sheet.Cells(first_data + rows - 1, ncols)).Value = tuple(
                tuple(cycle(i)) for i in range(rows))
            #   ④ 模板自带**筛选隐藏行**（`模板A.xls` 的 Sheet0 有 66 行隐藏：
            #      原表 Visible=306 / All=372）。扩展后这些行号落在写入区内，
            #      `Visible` 模式会把它们跳过 → 写入行数差 66。性能测试要的是 3000 行工作量，
            #      故把扩展区整行取消隐藏、并清掉自动筛选状态。
            sheet.Range(sheet.Cells(1, 1), sheet.Cells(first_data + rows - 1, ncols)) \
                 .EntireRow.Hidden = False
            if sheet.AutoFilterMode:
                sheet.AutoFilterMode = False
            info[name] = {"模板有效数据行": len(block), "写出行": rows, "列数": ncols}
        book.Save()
    finally:
        book.Close(False)
    return info


def time_mapper(source: Path, target: Path, out: Path, profile: str,
                extra: list[str]) -> tuple[float, int, dict | str]:
    cmd = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
           "-SourcePath", str(source), "-TargetPath", str(target), "-OutputPath", str(out),
           "-Profile", profile, "-RowMode", "Visible", "-OutputMode", "Replace", *extra]
    start = time.perf_counter()
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    elapsed = time.perf_counter() - start
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    raw = lines[-1] if lines else ""
    try:
        return elapsed, proc.returncode, json.loads(raw)
    except (ValueError, json.JSONDecodeError):
        return elapsed, proc.returncode, raw


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="t79-perf-"))

    # ── 商品基础数据：现成工具生成 3000 行夹具 ──────────────────────────────────
    mainline_src = tmp / "A_multirow_3000.xlsx"
    gen = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                          "-File", str(MAKE_MULTIROW), "-OutputPath", str(mainline_src),
                          "-Rows", str(TARGET_ROWS)],
                         capture_output=True, text=True, encoding="utf-8", errors="replace")
    check("商品基础数据：3000 行夹具已生成（tests/make_multirow_fixture.ps1）",
          mainline_src.is_file(), (gen.returncode, (gen.stdout or "")[-300:]))

    # ── 上传价格数据 / 05：扩展各自真实 A 模板 ──────────────────────────────────
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        req04_src = tmp / "A_req04_3000.xls"
        req04_info = extend_source(excel, ROOT / "文件" / "04" / "A模板.xls", req04_src,
                                   ["导入 单位转换", "价格"], TARGET_ROWS)
        req05_src = tmp / "A_req05_3000.xls"
        req05_info = extend_source(excel, ROOT / "文件" / "05" / "模板A.xls", req05_src,
                                   ["Sheet0"], TARGET_ROWS)
    finally:
        excel.Quit()

    check("上传价格数据：两张源表均已扩展到 3000 行", all(
        v.get("写出行") == TARGET_ROWS for v in req04_info.values()), req04_info)
    check("物流数据：Sheet0 已扩展到 3000 行",
          req05_info.get("Sheet0", {}).get("写出行") == TARGET_ROWS, req05_info)

    cases = [
        ("商品基础数据", "Mainline", mainline_src, ROOT / "文件" / "01" / "B模板02.xlsx", []),
        ("上传价格数据（含四项 Unit 常量）", "Req04", req04_src, ROOT / "文件" / "04" / "B模板.xlsx",
         ["-Req04UnitConstantsBase64", ""]),
        ("物流数据", "Req05", req05_src, ROOT / "文件" / "05" / "模板B.xlsx",
         ["-ShippingTemplateId", "202609999003334741",
          "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]),
    ]

    for label, profile, source, target, extra in cases:
        out = tmp / f"out_{profile}{target.suffix}"
        elapsed, code, res = time_mapper(source, target, out, profile, extra)
        ok = code == 0 and isinstance(res, dict) and res.get("success") is True
        check(f"{label}：3000 行跑通", ok,
              (code, round(elapsed, 2),
               res if isinstance(res, str) else res.get("message")))
        if not ok:
            continue
        written = res.get("rowsWritten")
        check(f"{label}：写入行数达到 3000（实测 {written}）", written == TARGET_ROWS, written)
        check(f"{label}：映射器墙钟耗时 {elapsed:.2f}s < {LIMIT_SECONDS:.0f}s 门槛",
              elapsed < LIMIT_SECONDS, round(elapsed, 2))

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
