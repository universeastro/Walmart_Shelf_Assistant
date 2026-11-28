"""5000 行规模压力测试（在 T79 的 3000 行探针基础上提量到 5000，并补齐 5 个 profile）。

契约背景（`PROJECT.md`）：性能门槛只对 3000 行有明确约定（< 40s，T55/T58）。
5000 行无既有契约，采用「线性质控 + 绝对上限」的口径：

  · 绝对上限：任一 profile 的映射器墙钟耗时 > 60s 判失败；
  · 线性质控：3000→5000 的耗时比（= 5000 耗时 / 同 profile 的 3000 基线）> 2.0
    记作「需关注」，不判失败（近线性约 1.67 倍属正常）。

**只计映射器本身墙钟时间**（`subprocess` 前后的 `time.perf_counter()`），不含夹具生成。

夹具：
  · 商品基础数据 / 自定义SKU / 获取价格数据：用现成工具 `tests/make_multirow_fixture.ps1`
    与 `make_req02_fixture.ps1` / `make_req03_fixture.ps1` 生成（后两者是固定小样，无法直接
    5000 行，故用各自真实 A 模板循环填充）。
  · 上传价格数据 / 物流数据：用各自真实 A 模板的既有数据行循环填充到 5000 行
    （只写值，不复制格式；性能测试不需要格式）。

用法：py tests/probe_performance_5000.py    退出码 0 = 全过，1 = 有失败。

真实 A 模板循环填充的 4 个夹具陷阱（与 3000 探针一致，均非产品缺陷）：
  ① UsedRange 混有整行空白 → 滤掉空行；② 循环会重复 SKU → 给 SKU 加按下标唯一的后缀；
  ③ Req04 两张源表同一条后缀规则 → 按 SKU 的连接不被破坏；
  ④ 模板自带筛选隐藏行 → 扩展区取消隐藏、清自动筛选，避免 Visible 模式漏行。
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
TARGET_ROWS = 5000
LIMIT_SECONDS = 60.0
# 3000 行基线（T79 实测，见 PROJECT.md 性能标准与 probe_performance_3000.py）
BASELINE_3000 = {
    "Mainline": 28.39,
    "Req02": None,   # 3000 探针未测 Req02，线性质控对该 profile 跳过
    "Req03": None,   # 3000 探针未测 Req03，线性质控对该 profile 跳过
    "Req04": 15.94,
    "Req05": 10.19,
}
LINEAR_ALERT_RATIO = 2.0

RESULTS: list[tuple[str, bool, object]] = []
ALERTS: list[str] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def alert(name: str):
    ALERTS.append(name)


def extend_source(excel, source: Path, destination: Path, sheet_names, rows: int,
                  key_column: int = 1) -> dict:
    """把 source 复制一份，对每个 sheet 用其既有数据行循环填充到 rows 行（只写值）。

    key_column：主键列号（1-based）。该列会被写入按下标唯一的后缀，避免「循环 SKU
    重复」触发映射器的 fail-closed 重复检测。默认第 1 列（主线/Req02 的 SKU 在 A 列）；
    Req03 的连接键是「自定义SKU」在 D 列（第 4 列），须显式传入。
    """
    shutil.copyfile(source, destination)
    book = excel.Workbooks.Open(str(destination))
    info = {}
    try:
        for name in sheet_names:
            sheet = book.Worksheets.Item(name)
            last = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
            header_row = 1
            first_data = header_row + 1
            if last < first_data:
                info[name] = {"rows": 0, "note": "无数据行"}
                continue
            used = sheet.UsedRange
            ncols = used.Columns.Count
            ncols = min(ncols, 60)
            block = sheet.Range(sheet.Cells(first_data, 1), sheet.Cells(last, ncols)).Value
            block = [list(r) for r in (block if isinstance(block, tuple) else [block])]
            block = [r for r in block if r and r[0] not in (None, "")]

            # block 绑成默认参数：这是本轮的数据块，不该被下一轮循环覆盖（B023）。
            def cycle(i: int, block=block) -> list:
                row = list(block[i % len(block)])
                row[key_column - 1] = f"SEED{i:05d}"
                return row

            if not block:
                info[name] = {"rows": 0, "note": "无有效数据行"}
                continue
            sheet.Range(sheet.Cells(first_data, 1),
                        sheet.Cells(first_data + rows - 1, ncols)).Value = tuple(
                tuple(cycle(i)) for i in range(rows))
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
    tmp = Path(tempfile.mkdtemp(prefix="t5000-perf-"))
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    timings: dict[str, float] = {}

    try:
        # ── 商品基础数据：现成工具生成 5000 行夹具 ──────────────────────────────
        mainline_src = tmp / "A_multirow_5000.xlsx"
        gen = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                              "-File", str(MAKE_MULTIROW), "-OutputPath", str(mainline_src),
                              "-Rows", str(TARGET_ROWS)],
                             capture_output=True, text=True, encoding="utf-8", errors="replace")
        check("商品基础数据：5000 行夹具已生成", mainline_src.is_file(),
              (gen.returncode, (gen.stdout or "")[-300:]))

        # ── Req02/Req03/Req04/Req05：扩展各自真实 A 模板 ────────────────────────
        # Req02 源：文件/02/A模板02.xls（Sheet0 的 SKU@A + 自定义SKU@D，373 行真实数据；
        #   A模板01.xls 只是 10KB 的表头样例、无数据行）
        # Req03 源：文件/03/A模板02.xls（Sheet0 含 SKU价(￥)/重量/长宽高；连接键 自定义SKU@D）
        req02_src = tmp / "A_req02_5000.xlsx"
        req02_info = extend_source(excel, ROOT / "文件" / "02" / "A模板02.xls", req02_src,
                                   ["Sheet0"], TARGET_ROWS, key_column=1)
        req03_src = tmp / "A_req03_5000.xls"
        req03_info = extend_source(excel, ROOT / "文件" / "03" / "A模板02.xls", req03_src,
                                   ["Sheet0"], TARGET_ROWS, key_column=4)
        req04_src = tmp / "A_req04_5000.xls"
        req04_info = extend_source(excel, ROOT / "文件" / "04" / "A模板.xls", req04_src,
                                   ["导入 单位转换", "价格"], TARGET_ROWS)
        req05_src = tmp / "A_req05_5000.xls"
        req05_info = extend_source(excel, ROOT / "文件" / "05" / "模板A.xls", req05_src,
                                   ["Sheet0"], TARGET_ROWS)

        check("自定义SKU：Sheet0 已扩展到 5000 行",
              req02_info.get("Sheet0", {}).get("写出行") == TARGET_ROWS, req02_info)
        check("获取价格数据：Sheet0 已扩展到 5000 行",
              req03_info.get("Sheet0", {}).get("写出行") == TARGET_ROWS, req03_info)
        check("上传价格数据：两张源表均已扩展到 5000 行", all(
            v.get("写出行") == TARGET_ROWS for v in req04_info.values()), req04_info)
        check("物流数据：Sheet0 已扩展到 5000 行",
              req05_info.get("Sheet0", {}).get("写出行") == TARGET_ROWS, req05_info)

        # ── 五个 profile 的映射用例 ──────────────────────────────────────────────
        cases = [
            ("商品基础数据", "Mainline", mainline_src, ROOT / "文件" / "01" / "B模板02.xlsx", []),
            ("自定义SKU", "Req02", req02_src, ROOT / "文件" / "02" / "B模板.xls", []),
            ("获取价格数据", "Req03", req03_src, ROOT / "文件" / "03" / "XPY沃尔玛价格计算.xls", []),
            ("上传价格数据（含四项 Unit 常量）", "Req04", req04_src, ROOT / "文件" / "04" / "B模板.xlsx",
             ["-Req04UnitConstantsBase64", ""]),
            ("物流数据", "Req05", req05_src, ROOT / "文件" / "05" / "模板B.xlsx",
             ["-ShippingTemplateId", "202609999003334741",
              "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]),
        ]

        for case in cases:
            label, profile, source, target, extra = case
            out = tmp / f"out_{profile}{target.suffix}"
            elapsed, code, res = time_mapper(source, target, out, profile, extra)
            timings[profile] = elapsed
            ok = code == 0 and isinstance(res, dict) and res.get("success") is True
            check(f"{label}：5000 行跑通", ok,
                  (code, round(elapsed, 2), res if isinstance(res, str) else res.get("message")))
            if not ok:
                continue
            written = res.get("rowsWritten")
            check(f"{label}：写入行数达到 5000（实测 {written}）", written == TARGET_ROWS, written)
            check(f"{label}：映射器墙钟耗时 {elapsed:.2f}s < {LIMIT_SECONDS:.0f}s 上限",
                  elapsed < LIMIT_SECONDS, round(elapsed, 2))

            base = BASELINE_3000.get(profile)
            if base:
                ratio = elapsed / base
                if ratio > LINEAR_ALERT_RATIO:
                    alert(f"{label}：3000→5000 耗时比 {ratio:.2f} 倍 > {LINEAR_ALERT_RATIO:.0f}，需关注")

    finally:
        excel.Quit()

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print()
    print("=" * 72)
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    if timings:
        print("-" * 72)
        for profile, sec in timings.items():
            base = BASELINE_3000.get(profile)
            ratio = f"{sec / base:.2f}x" if base else "基线未测"
            print(f"  耗时 {profile:<8} 5000 行 {sec:6.2f}s   （3000 行基线 {base or '—'}s，比值 {ratio}）")
    for item in ALERTS:
        print(f"  [需关注] {item}")
    print("=" * 72)
    print(f"{passed}/{len(RESULTS)} 项通过" + (f"，{len(ALERTS)} 项需关注" if ALERTS else ""))
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
