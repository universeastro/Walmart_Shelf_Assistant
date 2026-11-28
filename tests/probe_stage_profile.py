"""T150 阶段级耗时归因探针（**只测量，不改产品代码**）。

既有 `probe_performance_3000/5000` 与 `probe_stress_overload` 只给「墙钟总耗时」，
无法回答「13 秒里到底是 Excel 启动、打开工作簿、写值、还是 SaveAs 花的」。
本探针把 `excel_mapper.ps1` **复制到临时目录**并注入阶段打点（每个 `$stage = ...`
赋值处插 `Enter-StageBlock $stage`），仓库里的产品代码不动一个字节。

口径：
  · 阶段名沿用映射器自身的 `$stage` 文案，因此与失败提示里的阶段一一对应；
  · 同一阶段多次进入（如逐行循环内）按名字累加，`hits` 记录进入次数；
  · `totalMs` 由探针自己的秒表给出，含 finally 里的关工作簿 / GC；
  · 墙钟（subprocess）比 totalMs 多出 PowerShell 进程启动与 PS 解析时间，两者都列出。

用法：py tests/probe_stage_profile.py [--rows 1000,5000,20000] [--profile Mainline]
退出码 0 = 全部用例跑通（不判定性能阈值，只看归因）。
"""

from __future__ import annotations

import argparse
import json
import re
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

ROOT = Path(__file__).resolve().parent.parent
MAPPER = ROOT / "excel_mapper.ps1"
MAKE_MULTIROW = ROOT / "tests" / "make_multirow_fixture.ps1"
POWERSHELL = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"]
XL_UP = -4162

# 物流数据的 A 是 .xls 模板，扩展行数要复制「有效数据行」并给 SKU 加唯一后缀，
# 否则映射器会按重复 SKU 直接 fail-closed（这是正确设计，不是缺陷）。
REQ05_EXTRA = ["-ShippingTemplateId", "202609999003334741",
               "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]


def extend_req05_source(excel, source: Path, destination: Path, rows: int) -> None:
    shutil.copyfile(source, destination)
    book = excel.Workbooks.Open(str(destination))
    try:
        sheet = book.Worksheets.Item("Sheet0")
        last = int(sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row)
        ncols = min(int(sheet.UsedRange.Columns.Count), 60)
        first = 2
        block = sheet.Range(sheet.Cells(first, 1), sheet.Cells(last, ncols)).Value
        block = [list(r) for r in (block if isinstance(block, tuple) else [block])]
        block = [r for r in block if r and r[0] not in (None, "")]
        if not block:
            raise SystemExit("物流数据夹具：模板 Sheet0 没有有效数据行")

        def cycle(index: int, seed=block) -> list:
            row = list(seed[index % len(seed)])
            row[0] = f"SEED{index:05d}"
            return row

        sheet.Range(sheet.Cells(first, 1), sheet.Cells(first + rows - 1, ncols)).Value = tuple(
            tuple(cycle(i)) for i in range(rows))
        sheet.Range(sheet.Cells(1, 1), sheet.Cells(first + rows - 1, ncols)).EntireRow.Hidden = False
        if sheet.AutoFilterMode:
            sheet.AutoFilterMode = False
        book.Save()
    finally:
        book.Close(False)


def make_req05_fixture(dest: Path, rows: int) -> float:
    import win32com.client

    start = time.perf_counter()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        extend_req05_source(excel, ROOT / "文件" / "05" / "模板A.xls", dest, rows)
    finally:
        excel.Quit()
    return time.perf_counter() - start


HELPER = r"""
# ==== T150 阶段打点（仅注入到临时副本，不进入仓库）====
$script:stageMarks = New-Object System.Collections.Generic.List[object]
$script:stageCurrent = $null
$script:stageEntered = 0.0
$script:stageWatch = [System.Diagnostics.Stopwatch]::StartNew()
function Enter-StageBlock([string]$Name) {
    $now = $script:stageWatch.Elapsed.TotalMilliseconds
    if ($null -ne $script:stageCurrent) {
        $script:stageCurrent.ms += ($now - $script:stageEntered)
        $script:stageCurrent.hits++
    }
    $item = [pscustomobject]@{ stage = $Name; ms = 0.0; hits = 1 }
    $script:stageMarks.Add($item)
    $script:stageCurrent = $item
    $script:stageEntered = $now
}
"""

DUMP = r"""try {
    if ($null -ne $script:stageCurrent) {
        $script:stageCurrent.ms += ($script:stageWatch.Elapsed.TotalMilliseconds - $script:stageEntered)
    }
    $script:timingRows = @(foreach ($group in ($script:stageMarks | Group-Object stage)) {
        [ordered]@{
            stage = $group.Name
            ms    = [math]::Round((($group.Group | Measure-Object -Property ms -Sum).Sum), 1)
            hits  = $group.Count
        }
    })
    $result.timings = $script:timingRows
    $result.totalMs = [math]::Round($script:stageWatch.Elapsed.TotalMilliseconds, 1)
} catch {}
"""


CELLCACHE_HELPER = r"""
# ==== 原型 A：表头扫描改用「一次批量读取 + 内存命中」====
$script:textCache = @{}
function Get-CellTextFast($Worksheet, [int]$Row, [int]$Column) {
    if ($Row -lt 1 -or $Column -lt 1 -or $Row -gt 25 -or $Column -gt 200) {
        return Get-CellText $Worksheet $Row $Column
    }
    $key = [string]$Worksheet.Name
    if (-not $script:textCache.ContainsKey($key)) {
        $block = $null
        $corner = $null
        $range = $null
        try {
            $corner = $Worksheet.Range('A1')
            $range = $corner.Resize(25, 200)
            $block = $range.Value2
        } catch {
            $block = $null
        } finally {
            if ($null -ne $range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            if ($null -ne $corner) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($corner) }
        }
        $script:textCache[$key] = $block
    }
    $cached = $script:textCache[$key]
    if ($null -eq $cached) { return Get-CellText $Worksheet $Row $Column }
    if ($cached -is [System.Array]) { return [string]$cached.GetValue($Row, $Column) }
    return [string]$cached
}
"""

CALC_PATCH = (
    ("    $stage = '匹配并写入数据'",
     "    try { $excel.Calculation = -4135 } catch {}  # 原型 B：xlCalculationManual\n"
     "    $stage = '匹配并写入数据'"),
    ("    $stage = '保存输出文件'",
     "    try { $excel.Calculate() } catch {}  # 原型 B：写入期间手动计算，保存前统一重算一次\n"
     "    $stage = '保存输出文件'"),
)


def _apply(text: str, old: str, new: str) -> str:
    """按文件实际的行尾风格插入，避免 CRLF/LF 混排导致锚点匹配失败。"""
    for old_v, new_v in ((old.replace("\n", "\r\n"), new.replace("\n", "\r\n")),
                         (old, new)):
        if old_v in text:
            return text.replace(old_v, new_v, 1)
    raise SystemExit(f"原型注入失败：找不到锚点 {old.strip()[:48]}")


def apply_patch(text: str, name: str) -> str:
    if name == "cellcache":
        text = text.replace("Normalize-Text (Get-CellText ",
                            "Normalize-Text (Get-CellTextFast ", )
        anchor = "function Get-CellText($Worksheet, [int]$Row, [int]$Column) {"
        if anchor not in text:
            raise SystemExit("原型 cellcache 注入失败：找不到 Get-CellText 定义")
        return _apply(text, anchor, CELLCACHE_HELPER.replace("\n", "\r\n") + anchor)
    if name == "calc":
        for old, new in CALC_PATCH:
            text = _apply(text, old, new)
        return text
    if name == "tailmark":
        # 主 try 的 finally 里全是关工作簿 / Quit / GC，把这段时间单独打点，
        # 用来区分「阶段内」与「收尾」的耗时。
        return _apply(text,
                      "    # A disconnected Excel instance must not suppress the original result.",
                      "    Enter-StageBlock '__收尾（关闭/GC）__'\n"
                      "    # A disconnected Excel instance must not suppress the original result.")
    raise SystemExit(f"未知原型：{name}")


def build_instrumented(target_dir: Path, patches: set[str]) -> Path:

    """把映射器复制一份并注入阶段打点，返回临时副本路径。"""
    text = MAPPER.read_text(encoding="utf-8-sig")
    marker = "$ErrorActionPreference = 'Stop'\r\n"
    if marker not in text:
        marker = "$ErrorActionPreference = 'Stop'\n"
        if marker not in text:
            raise SystemExit("注入失败：找不到 $ErrorActionPreference 锚点")
    text = text.replace(marker, marker + HELPER.replace("\n", "\r\n"), 1)

    # 每个 $stage = ... 赋值之后立刻打点。`$stage = if (...) {...} else {...}`
    # 这种形式同样适用——赋值语句在本行结束前已完成。
    pattern = re.compile(r"^([ \t]*\$stage = .*)$", re.MULTILINE)

    def add_mark(match: re.Match) -> str:
        line = match.group(1)
        if "Enter-StageBlock" in line:
            return line
        return f"{line}; Enter-StageBlock $stage"

    text, count = pattern.subn(add_mark, text)
    if count < 10:
        raise SystemExit(f"注入失败：只找到 {count} 个 $stage 赋值点")

    for name in sorted(patches):
        text = apply_patch(text, name)

    dump_anchor = "$result | ConvertTo-Json -Depth 8 -Compress"
    if dump_anchor not in text:
        raise SystemExit("注入失败：找不到结果输出锚点")
    text = text.replace(dump_anchor, DUMP.replace("\n", "\r\n") + dump_anchor, 1)

    out = target_dir / "excel_mapper_profiled.ps1"
    # PS 5.1 只认带 BOM 的 UTF-8，否则中文按 GBK 解析、花括号会失衡。
    out.write_bytes(b"\xef\xbb\xbf" + text.encode("utf-8"))
    return out


def make_fixture(dest: Path, rows: int) -> float:
    start = time.perf_counter()
    proc = subprocess.run(POWERSHELL + [str(MAKE_MULTIROW),
                                        "-OutputPath", str(dest), "-Rows", str(rows)],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    elapsed = time.perf_counter() - start
    if not dest.is_file() or proc.returncode != 0:
        raise SystemExit(f"夹具生成失败 rows={rows}：{(proc.stdout or '')[-500:]}{(proc.stderr or '')[-500:]}")
    return elapsed


def run_mapper(mapper: Path, source: Path, target: Path, out: Path, profile: str, extra: list | None = None):
    cmd = POWERSHELL + [str(mapper),
                        "-SourcePath", str(source), "-TargetPath", str(target),
                        "-OutputPath", str(out), "-Profile", profile,
                        "-RowMode", "Visible", "-OutputMode", "Replace", *(extra or [])]
    start = time.perf_counter()
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    wall = time.perf_counter() - start
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    raw = lines[-1] if lines else ""
    try:
        payload = json.loads(raw)
    except (ValueError, json.JSONDecodeError):
        payload = {"success": False, "message": f"无法解析输出：{raw[:300]}"}
    return wall, proc.returncode, payload


def report(label: str, wall: float, code: int, payload: dict) -> None:
    print(f"\n=== {label} ===")
    print(f"  墙钟 {wall:6.2f}s | 退出码 {code} | 行数 {payload.get('rowsWritten')}"
          f" | 成功 {payload.get('success')}")
    if not payload.get("success"):
        print(f"  失败原因：{str(payload.get('message'))[:300]}")
    timings = payload.get("timings") or []
    total = payload.get("totalMs") or 0.0
    if not timings:
        print(f"  !! 无阶段打点，message={str(payload.get('message'))[:200]}")
        return
    accounted = sum(t["ms"] for t in timings)
    print(f"  {'阶段':<18}{'毫秒':>9}{'占比':>8}{'次数':>6}")
    for item in timings:
        share = (item["ms"] / total * 100) if total else 0.0
        print(f"  {item['stage']:<18}{item['ms']:>9.1f}{share:>7.1f}%{item['hits']:>6}")
    print(f"  {'合计(totalMs)':<16}{total:>9.1f}  未打点尾部 {total - accounted:.1f}ms")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--rows", default="1000,5000")
    parser.add_argument("--profile", default="Mainline")
    parser.add_argument("--patch", default="",
                        help="逗号分隔的原型：cellcache（表头批量读）、calc（手动计算）")
    parser.add_argument("--fixture-dir", default="",
                        help="复用已有夹具目录（A_mainline_<rows>.xlsx），省掉夹具生成时间")
    args = parser.parse_args()
    row_list = [int(x) for x in args.rows.split(",") if x.strip()]
    patches = {p.strip() for p in args.patch.split(",") if p.strip()}

    tmp = Path(tempfile.mkdtemp(prefix="t150-profile-"))
    mapper = build_instrumented(tmp, patches)
    tag = "+".join(sorted(patches)) or "baseline"
    print(f"临时副本：{mapper}（原型：{tag}）")

    fixture_dir = Path(args.fixture_dir) if args.fixture_dir else None
    if args.profile == "Req05":
        target = ROOT / "文件" / "05" / "模板B.xlsx"
        extra = REQ05_EXTRA
        prefix = "A_req05"
    else:
        target = ROOT / "文件" / "01" / "B模板02.xlsx"
        extra = []
        prefix = "A_mainline"
    if not target.is_file():
        print(f"缺少目标模板：{target}")
        return 1

    for rows in row_list:
        cached = fixture_dir / f"{prefix}_{rows}.xlsx" if fixture_dir else None
        if cached is not None and cached.is_file():
            source = cached
            fixture_seconds = 0.0
        elif args.profile == "Req05":
            source = tmp / f"{prefix}_{rows}.xlsx"
            fixture_seconds = make_req05_fixture(source, rows)
        else:
            source = tmp / f"{prefix}_{rows}.xlsx"
            fixture_seconds = make_fixture(source, rows)
        out = tmp / f"out_{prefix}_{rows}{target.suffix}"
        wall, code, payload = run_mapper(mapper, source, target, out, args.profile, extra)
        report(f"{args.profile} / {rows} 行（夹具 {fixture_seconds:.1f}s，产物 "
               f"{out.stat().st_size if out.is_file() else 0} B）", wall, code, payload)

    print(f"\n临时目录：{tmp}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
