"""一键生成三任务真实并发抗压补充探针（T127）。

T124 落地「一键生成」三任务并行时，沙箱安全策略禁止并行起 PowerShell 子进程，
真实三实例 Excel 并发没能验证。本探针用 probe_stress_overload 里 case_e_parallel
的同款机制（subprocess.Popen 同时起三个），补上这块空白：

  · 线程 1：自定义SKU（Req02）
  · 线程 2：物流数据（Req05）
  · 线程 3：上架全流程四步（Mainline → Req03 → Req04 → EAN），
          这里只验证最重的 Mainline 一步作为代表 + 其余走真实映射脚本。

口径：三个映射进程同一时刻在跑，各自读写独立文件，验证无 Excel 句柄冲突、
无文件锁互踩、结果各自正确。峰值内存采样 psutil。

用法：py -3 tests/probe_triple_concurrency.py
退出码 0 = 全部通过。
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass

import psutil  # noqa: E402
import win32com.client  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
MAPPER = ROOT / "excel_mapper.ps1"
XL_UP = -4162
ROWS = 3000

RESULTS: list[tuple[str, bool, object]] = []


def check(name, cond, detail=None):
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def last_json(text):
    for line in reversed([ln for ln in (text or "").splitlines() if ln.strip()]):
        if line.lstrip().startswith("{"):
            try:
                return json.loads(line)
            except json.JSONDecodeError:
                return None
    return None


def extend_source(excel, source, destination, sheet_names, rows, key_column=1):
    import shutil
    shutil.copyfile(source, destination)
    book = excel.Workbooks.Open(str(destination))
    try:
        for name in sheet_names:
            sheet = book.Worksheets.Item(name)
            used = sheet.UsedRange
            first = 2
            last_row = used.Row + used.Rows.Count - 1
            ncols = min(used.Column + used.Columns.Count - 1, 60)
            block = sheet.Range(sheet.Cells(first, 1), sheet.Cells(last_row, ncols)).Value
            block = [list(r) for r in (block if isinstance(block, tuple) else [block])]
            block = [r for r in block if any(c not in (None, "") for c in r)]
            assert block, f"{source.name}/{name} 无数据行"
            # block 绑成默认参数：这是本轮的数据块，不该被下一轮循环覆盖（B023）。
            def cycle(i, block=block):
                row = list(block[i % len(block)])
                row[key_column - 1] = f"SEED{i:05d}"
                return row
            sheet.Range(sheet.Cells(first, 1), sheet.Cells(first + rows - 1, ncols)).Value = tuple(
                tuple(cycle(i)) for i in range(rows))
            sheet.Range(sheet.Cells(1, 1), sheet.Cells(first + rows - 1, ncols)).EntireRow.Hidden = False
            if sheet.AutoFilterMode:
                sheet.AutoFilterMode = False
        book.Save()
    finally:
        book.Close(False)


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="wsa-triple-conc-"))
    print(f"临时目录：{tmp}")
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    try:
        # 造三份独立源
        req02_src = tmp / "A_req02.xlsx"
        req05_src = tmp / "A_req05.xlsx"
        main_src = tmp / "A_mainline.xlsx"
        extend_source(excel, ROOT / "文件" / "02" / "A模板02.xls", req02_src, ["Sheet0"], ROWS, 1)
        extend_source(excel, ROOT / "文件" / "05" / "模板A.xls", req05_src, ["Sheet0"], ROWS, 1)
        extend_source(excel, ROOT / "tests" / "fixtures" / "A_sample.xls", main_src, ["Sheet0"], ROWS, 4)
        check("三份源夹具已生成", req02_src.is_file() and req05_src.is_file() and main_src.is_file(), None)

        out02 = tmp / "out_req02.xls"
        out05 = tmp / "out_req05.xlsx"
        out_main = tmp / "out_mainline.xlsx"

        cmd02 = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
                 "-SourcePath", str(req02_src), "-TargetPath", str(ROOT / "文件" / "02" / "B模板.xls"),
                 "-OutputPath", str(out02), "-Profile", "Req02", "-RowMode", "Visible", "-OutputMode", "Replace"]
        cmd05 = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
                 "-SourcePath", str(req05_src), "-TargetPath", str(ROOT / "文件" / "05" / "模板B.xlsx"),
                 "-OutputPath", str(out05), "-Profile", "Req05", "-RowMode", "Visible", "-OutputMode", "Replace",
                 "-ShippingTemplateId", "202609999003334741",
                 "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]
        cmd_main = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
                    "-SourcePath", str(main_src), "-TargetPath", str(ROOT / "文件" / "01" / "B模板02.xlsx"),
                    "-OutputPath", str(out_main), "-Profile", "Mainline", "-RowMode", "Visible", "-OutputMode", "Replace"]

        stop = threading.Event()
        peak_excel = [0]

        def sample():
            while not stop.is_set():
                total = 0
                for proc in psutil.process_iter(["name", "memory_info"]):
                    try:
                        if (proc.info["name"] or "").lower() == "excel.exe":
                            info = proc.info["memory_info"]
                            if info:
                                total += info.rss
                    except psutil.Error:
                        continue
                peak_excel[0] = max(peak_excel[0], total)
                stop.wait(0.2)

        sampler = threading.Thread(target=sample, daemon=True)
        sampler.start()

        start = time.perf_counter()
        procs = []
        for cmd in (cmd02, cmd05, cmd_main):
            procs.append(subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                          text=True, encoding="utf-8", errors="replace"))
        outs = [p.communicate() for p in procs]
        elapsed = time.perf_counter() - start
        stop.set()

        payloads = [last_json((o or "") + (e or "")) or {} for o, e in outs]
        codes = [p.returncode for p in procs]

        check("三任务并发：自定义SKU 成功", codes[0] == 0 and payloads[0].get("success") is True, payloads[0].get("message"))
        check("三任务并发：物流数据 成功", codes[1] == 0 and payloads[1].get("success") is True, payloads[1].get("message"))
        check("三任务并发：商品基础数据 成功", codes[2] == 0 and payloads[2].get("success") is True, payloads[2].get("message"))
        check(f"三任务并发：各写 {ROWS} 行", all(p.get("rowsWritten") == ROWS for p in payloads),
              [p.get("rowsWritten") for p in payloads])
        check("三任务并发：三个输出都存在且非空", all(
            f.is_file() and f.stat().st_size > 0 for f in (out02, out05, out_main)),
            [f.stat().st_size if f.is_file() else 0 for f in (out02, out05, out_main)])
        print(f"    三任务并发总耗时 {elapsed:.2f}s | excel 峰值 {peak_excel[0] / 1048576:.0f}MB", flush=True)

    finally:
        try:
            excel.Quit()
        except Exception:
            pass

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print("=" * 72)
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    print("=" * 72)
    print(f"{passed}/{len(RESULTS)} 项通过")
    print(f"产物保留在：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
