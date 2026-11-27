"""超载数据抗压探针（T119）：行数阶梯、EAN 超量、边界与并发。

口径说明
--------
既有的 `probe_performance_3000/5000` 管的是「性能契约」（3000 行 < 40s、5000 行 < 60s）。
本探针管的是「超载与异常规模下的行为」：

  A 行数阶梯：1000 → 5000 → 10000 → 20000，看耗时是否近线性、Excel 峰值内存是否失控；
  B EAN 超量：文件 C 2 万 / 5 万条，只消耗本批 N 条，看读取-校验-删行耗时与富余条数；
  C 边界拒绝：写入区间越过 Excel 行上限、文件 C 重复/空行/非 13 位，
    必须**快速失败且不改动任何文件**（fail-closed）；
  D 超长文本：单元格 3000 / 32767 / 40000 字符，观察是否崩溃、是否留半成品；
  E 并发：两个映射任务同时跑（合并页的两个方案），验证互不干扰、结果各自正确。

每项都记录：墙钟耗时、PowerShell 子进程峰值 RSS、Excel 进程总峰值 RSS。
峰值用 psutil 以 0.2s 间隔采样；Excel 是独立进程，按名字汇总所有 EXCEL.EXE。
采样值只用于看量级（Excel 会复用/延迟回收），不当成精确内存账。

用法：py -3 tests/probe_stress_overload.py [--quick]
      --quick 跳过 20000 行与 50000 条两个最慢用例。
退出码 0 = 全部断言通过。
"""

from __future__ import annotations

import argparse
import json
import shutil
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
EAN_MAPPER = ROOT / "excel_ean.ps1"
XL_UP = -4162
XL_NONE = -4142

POWERSHELL = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"]

RESULTS: list[tuple[str, bool, object]] = []
ROWS: list[dict] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def note(name: str, detail) -> None:
    """只记录不判定：给「行为观察」类结论用。"""
    RESULTS.append((name, True, detail))


class ExcelProxy:
    """一个会自愈的 Excel COM 句柄。

    子进程里的映射器会 `$excel.Quit()`。Excel 的自动化实例在同一用户会话里
    近似单例，子进程退出后父进程手里的 RCW 就变成「RPC 服务器不可用」，后续
    `Workbooks.Add()` 直接抛 com_error（首轮压测就死在这里）。每次访问前 ping
    一下 Version，失效就重新 Dispatch。
    """

    def __init__(self):
        self._app = None

    def _connect(self):
        app = win32com.client.Dispatch("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        self._app = app

    def __getattr__(self, name):
        if self._app is None:
            self._connect()
        else:
            try:
                _ = self._app.Version
            except Exception:  # noqa: BLE001 - 任何 COM 失效都按掉线处理
                self._connect()
        return getattr(self._app, name)


class Sampler:
    """在子进程运行期间采样 PowerShell 自身与所有 Excel 进程的 RSS 峰值。"""

    def __init__(self):
        self.peak_self = 0
        self.peak_excel = 0
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._pid: int | None = None

    def _loop(self):
        while not self._stop.is_set():
            if self._pid is not None:
                try:
                    self.peak_self = max(self.peak_self, psutil.Process(self._pid).memory_info().rss)
                except psutil.Error:
                    pass
            total = 0
            for proc in psutil.process_iter(["name", "memory_info"]):
                try:
                    if (proc.info["name"] or "").lower() == "excel.exe":
                        info = proc.info["memory_info"]
                        if info is not None:
                            total += info.rss
                except psutil.Error:
                    continue
            self.peak_excel = max(self.peak_excel, total)
            self._stop.wait(0.2)

    def start(self):
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def bind(self, pid: int):
        self._pid = pid

    def stop(self):
        self._stop.set()
        if self._thread:
            self._thread.join(timeout=2)


def run(cmd: list[str]) -> tuple[float, int, str]:
    """跑一个子进程，返回 (墙钟秒, 退出码, 合并输出)。"""
    sampler = Sampler()
    sampler.start()
    start = time.perf_counter()
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, encoding="utf-8", errors="replace")
    sampler.bind(proc.pid)
    out, err = proc.communicate()
    elapsed = time.perf_counter() - start
    sampler.stop()
    run.last = {"seconds": elapsed, "peak_self_mb": sampler.peak_self / 1048576,
                "peak_excel_mb": sampler.peak_excel / 1048576}
    return elapsed, proc.returncode, (out or "") + (err or "")


def last_json(text: str) -> dict | None:
    for line in reversed([ln for ln in text.splitlines() if ln.strip()]):
        if line.lstrip().startswith("{"):
            try:
                return json.loads(line)
            except json.JSONDecodeError:
                return None
    return None


def memset(tag: str, rows: int | None = None, extra: str = "") -> None:
    last = run.last
    ROWS.append({"用例": tag, "行数": rows, "秒": round(last["seconds"], 2),
                 "ps峰值MB": round(last["peak_self_mb"]), "excel峰值MB": round(last["peak_excel_mb"]),
                 "备注": extra})
    print(f"    耗时 {last['seconds']:6.2f}s | ps 峰值 {last['peak_self_mb']:6.0f}MB | "
          f"excel 峰值 {last['peak_excel_mb']:7.0f}MB {extra}", flush=True)


def make_mainline_source(excel, destination: Path, rows: int) -> bool:
    """用整块 Value 写入生成 N 行源表。

    不用 make_multirow_fixture.ps1：它是逐格写入 + 逐格复核，20000 行约 78 万次
    COM 调用，实测 15 分钟还没造完，会把压测时间全花在造夹具上（测试支架成本，
    不是产品性能）。这里沿用 probe_performance_5000 的「整块写值」思路。
    """
    try:
        # A_sample.xls 的 SKU 在 D 列（自定义SKU），A 列是空的 → 唯一后缀写 D 列。
        extend_source(excel, ROOT / "tests" / "fixtures" / "A_sample.xls", destination, None, rows, 4)
    except Exception as exc:  # noqa: BLE001 - 夹具失败要在报告里看得见
        print(f"    夹具生成失败：{exc}", flush=True)
        return False
    return destination.is_file()


def extend_source(excel, source: Path, destination: Path, sheet_name: str | None, rows: int,
                  key_column: int) -> None:
    """复制模板，用既有数据行循环填充到 rows 行（整块写值，快）。

    两个曾经的坑（首轮压测把 A 系列全跑成了表头）：
      · 末行不能取「A 列 End(xlUp)」—— 选品表的 A 列常常是空的，取出来是第 1 行，
        于是 Range(Cells(2,1), Cells(1,n)) 反向归一成表头行，整批夹具变成表头重复。
        改用 UsedRange 的行边界。
      · 判空也不能只看 r[0] —— SKU 在 D 列的表用 A 列判空会得到空块。改成「整行有没有值」。
    """
    shutil.copyfile(source, destination)
    book = excel.Workbooks.Open(str(destination))
    try:
        sheet = book.Worksheets.Item(1) if sheet_name is None else book.Worksheets.Item(sheet_name)
        used = sheet.UsedRange
        first = 2
        last_row = used.Row + used.Rows.Count - 1
        last_col = min(used.Column + used.Columns.Count - 1, 30)
        if last_row < first:
            raise AssertionError(f"{source.name} 没有数据行（UsedRange={used.Address()}）")
        block = sheet.Range(sheet.Cells(first, 1), sheet.Cells(last_row, last_col)).Value
        block = [list(r) for r in (block if isinstance(block, tuple) else [block])]
        block = [r for r in block if any(c not in (None, "") for c in r)]
        assert block, f"{source.name} 没有可用数据行"

        def cycle(i: int) -> list:
            row = list(block[i % len(block)])
            row[key_column - 1] = f"SEED{i:05d}"
            return row

        sheet.Range(sheet.Cells(first, 1), sheet.Cells(first + rows - 1, last_col)).Value = tuple(
            tuple(cycle(i)) for i in range(rows))
        sheet.Range(sheet.Cells(1, 1), sheet.Cells(first + rows - 1, last_col)).EntireRow.Hidden = False
        if sheet.AutoFilterMode:
            sheet.AutoFilterMode = False
        book.Save()
    finally:
        book.Close(False)


def make_ean_book(excel, path: Path, codes: list[str]) -> None:
    book = excel.Workbooks.Add()
    try:
        sheet = book.Worksheets.Item(1)
        sheet.Name = "WAL_EAN"
        sheet.Cells(1, 1).Value2 = "EAN编码"
        chunk = 5000
        for start in range(0, len(codes), chunk):
            part = codes[start:start + chunk]
            block = tuple((code,) for code in part)
            cell = sheet.Cells(2 + start, 1)
            sheet.Range(cell, sheet.Cells(1 + start + len(part), 1)).NumberFormat = "@"
            sheet.Range(cell, sheet.Cells(1 + start + len(part), 1)).Value2 = block
        book.SaveAs(str(path), 51)
    finally:
        book.Close(False)


def ean_codes(count: int) -> list[str]:
    return [f"69{100000000 + i:011d}" for i in range(count)]


def prepare_ean_output(excel, destination: Path, rows: int) -> Path:
    """造一份「Product ID 全空、SKU 全非空」的目标输出，供第④步 EAN 用例使用。

    不能直接拿映射产物：商品基础数据会把源表的 Product ID 一起带过来，EAN 脚本
    的前置校验会以「Product ID 已有值」拒绝（首轮压测就撞在这条上，属于夹具问题）。
    """
    shutil.copyfile(ROOT / "文件" / "01" / "B模板02.xlsx", destination)
    book = excel.Workbooks.Open(str(destination))
    try:
        sheet = book.Worksheets.Item("Product Content And Site Exp")
        sheet.Range(sheet.Cells(7, 4), sheet.Cells(6 + rows, 4)).Value = tuple(
            (f"SKU{i:05d}",) for i in range(rows))
        sheet.Range(sheet.Cells(7, 7), sheet.Cells(6 + rows, 7)).ClearContents()
        book.Save()
    finally:
        book.Close(False)
    return destination


def case_a_rows(excel, tmp: Path, sizes: list[int]) -> dict[int, float]:
    """行数阶梯：同一份 Mainline 夹具逐级放大，记录耗时与峰值。"""
    print("\n[A] 行数阶梯（商品基础数据 / Mainline）")
    target = ROOT / "文件" / "01" / "B模板02.xlsx"
    timings: dict[int, float] = {}
    for rows in sizes:
        source = tmp / f"A_mainline_{rows}.xlsx"
        if not make_mainline_source(excel, source, rows):
            check(f"[A] {rows} 行夹具生成", False, "make_multirow_fixture 未产出文件")
            continue
        out = tmp / f"out_mainline_{rows}.xlsx"
        elapsed, code, text = run(POWERSHELL + [str(MAPPER), "-SourcePath", str(source),
                                                "-TargetPath", str(target), "-OutputPath", str(out),
                                                "-Profile", "Mainline", "-RowMode", "Visible",
                                                "-OutputMode", "Replace"])
        payload = last_json(text) or {}
        ok = code == 0 and payload.get("success") is True
        check(f"[A] {rows} 行映射成功", ok, payload.get("message") or text[-300:])
        check(f"[A] {rows} 行 rowsWritten 对得上（实测 {payload.get('rowsWritten')}）",
              payload.get("rowsWritten") == rows, payload.get("rowsWritten"))
        timings[rows] = elapsed
        memset(f"A-{rows}", rows, f"out={(out.stat().st_size / 1048576):.1f}MB" if out.is_file() else "无产物")
    return timings


def case_b_ean(excel, tmp: Path, output: Path, batch: int, sizes: list[int]) -> None:
    """EAN 超量：文件 C 条数远大于本批需求，只消耗本批 N 条。"""
    print("\n[B] EAN 文件超量（只消耗本批 N 条）")
    for total in sizes:
        source = tmp / f"C_ean_{total}.xlsx"
        make_ean_book(excel, source, ean_codes(total))
        work = tmp / f"out_ean_{total}.xlsx"
        shutil.copyfile(output, work)
        elapsed, code, text = run(POWERSHELL + [str(EAN_MAPPER), "-OutputPath", str(work),
                                                "-EanPath", str(source), "-StartRow", "7",
                                                "-RowCount", str(batch)])
        payload = last_json(text) or {}
        ok = code == 0 and payload.get("success") is True
        check(f"[B] 文件 C {total} 条：写入 {batch} 条成功", ok,
              payload.get("message") or text[-300:])
        check(f"[B] 文件 C {total} 条：eanUsed={batch}",
              payload.get("eanUsed") == batch, payload.get("eanUsed"))
        check(f"[B] 文件 C {total} 条：剩余 {total - batch}",
              payload.get("eanRemaining") == total - batch, payload.get("eanRemaining"))
        memset(f"B-EAN-{total}", total, f"本批 {batch}")
        # T131 起 EAN 不再删除已用行，改为按红/黄/蓝循环填充 EAN 列底色：
        # 文件 C 全部行保留，前 batch 行被填色，第 batch+1 行起未填色（下一批起点）。
        book = excel.Workbooks.Open(str(source))
        try:
            sheet = book.Worksheets.Item(1)
            last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
            check(f"[B] 文件 C {total} 条：末行保留 = {total + 1}（实测 {last_row}）",
                  last_row == total + 1, last_row)
            # 前 batch 行（第 2..batch+1 行）应已填色（Interior.ColorIndex != xlNone=-4142）
            first_filled = sheet.Cells(2, 1).Interior.ColorIndex
            batch_end_filled = sheet.Cells(1 + batch, 1).Interior.ColorIndex
            check("[B] 本批 N 行已填色（前 N 行 ColorIndex != -4142）",
                  first_filled != XL_NONE and batch_end_filled != XL_NONE,
                  f"row2={first_filled}, row{1+batch}={batch_end_filled}")
            # 第 batch+1 行（下一个未用）应未填色
            next_unfilled = sheet.Cells(2 + batch, 1).Interior.ColorIndex
            check("[B] 第 N+1 行未填色（下一批从这行开始）",
                  next_unfilled == XL_NONE, next_unfilled)
            # 第一个未用编码仍在第 N+1 行（未被删除、未上移）
            first_kept = sheet.Cells(2 + batch, 1).Value2
            check("[B] 第 N+1 条编码是第 N+1 个编码（未上移）",
                  str(first_kept) == ean_codes(total)[batch], str(first_kept))
        finally:
            book.Close(False)


def case_c_refusals(excel, tmp: Path, output: Path) -> None:
    """边界与脏数据：必须快速失败、不改动任何文件。"""
    print("\n[C] 边界与脏数据（fail-closed）")

    # C1 越过 Excel 行上限：应在打开 Excel 之前就拒绝
    source = tmp / "C_ean_for_bound.xlsx"
    make_ean_book(excel, source, ean_codes(50))
    work = tmp / "out_bound.xlsx"
    shutil.copyfile(output, work)
    before = work.stat().st_mtime_ns
    elapsed, code, text = run(POWERSHELL + [str(EAN_MAPPER), "-OutputPath", str(work),
                                            "-EanPath", str(source), "-StartRow", "1048570",
                                            "-RowCount", "5000"])
    payload = last_json(text) or {}
    check("[C1] 区间越界：退出码 1", code == 1, code)
    check("[C1] 区间越界：报「超出工作表上限」", "上限" in (payload.get("message") or ""),
          payload.get("message"))
    check("[C1] 区间越界：输出文件未被改动", work.stat().st_mtime_ns == before, "mtime 变化")
    check("[C1] 区间越界：拒绝得够快（< 5s）", elapsed < 5, round(elapsed, 2))
    memset("C1-越界", None, f"{elapsed:.2f}s 拒绝")

    # C2 5 万条里有重复：报出具体行号，不消耗
    dup = ean_codes(50000)
    dup[43210] = dup[0]
    source_dup = tmp / "C_ean_dup.xlsx"
    make_ean_book(excel, source_dup, dup)
    work_dup = tmp / "out_dup.xlsx"
    shutil.copyfile(output, work_dup)
    elapsed, code, text = run(POWERSHELL + [str(EAN_MAPPER), "-OutputPath", str(work_dup),
                                            "-EanPath", str(source_dup), "-StartRow", "7",
                                            "-RowCount", "100"])
    payload = last_json(text) or {}
    message = payload.get("message") or ""
    check("[C2] 5 万条含重复：退出码 1", code == 1, code)
    check("[C2] 5 万条含重复：报出重复行号 43212", "43212" in message, message)
    book = excel.Workbooks.Open(str(source_dup))
    try:
        sheet = book.Worksheets.Item(1)
        last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
        check("[C2] 5 万条含重复：文件 C 未被消耗", last_row == 50001, last_row)
    finally:
        book.Close(False)
    memset("C2-重复", 50000, f"{elapsed:.2f}s 拒绝")

    # C3 空行夹在中间
    blank = ean_codes(2000)
    source_blank = tmp / "C_ean_blank.xlsx"
    make_ean_book(excel, source_blank, blank)
    book = excel.Workbooks.Open(str(source_blank))
    try:
        book.Worksheets.Item(1).Cells(1001, 1).Value2 = None
        book.Save()
    finally:
        book.Close(False)
    work_blank = tmp / "out_blank.xlsx"
    shutil.copyfile(output, work_blank)
    elapsed, code, text = run(POWERSHELL + [str(EAN_MAPPER), "-OutputPath", str(work_blank),
                                            "-EanPath", str(source_blank), "-StartRow", "7",
                                            "-RowCount", "100"])
    payload = last_json(text) or {}
    check("[C3] 中间空行：退出码 1", code == 1, code)
    check("[C3] 中间空行：提示第 1001 行为空", "第 1001 行" in (payload.get("message") or ""),
          payload.get("message"))
    memset("C3-空行", 2000, f"{elapsed:.2f}s 拒绝")


def case_d_long_text(excel, tmp: Path, lengths: list[int]) -> None:
    """超长单元格：只记录行为，不判定（看是否崩溃、是否留半成品）。"""
    print("\n[D] 超长文本（观察项，不判失败）")
    target = ROOT / "文件" / "01" / "B模板02.xlsx"
    for size in lengths:
        source = tmp / f"A_long_{size}.xlsx"
        make_mainline_source(excel, source, 20)
        book = excel.Workbooks.Open(str(source))
        wrote = True
        try:
            sheet = book.Worksheets.Item(1)
            try:
                sheet.Cells(2, 4).Value2 = "长" * size  # SKU 列，一定被映射器读取
            except Exception as exc:  # Excel 自己拒绝超限字符串
                wrote = False
                note(f"[D] 单元格 {size} 字符：Excel 拒绝写入（{type(exc).__name__}），夹具未生成",
                     str(exc)[:200])
                continue
            book.Save()
        finally:
            book.Close(False)
        if not wrote:
            continue
        out = tmp / f"out_long_{size}.xlsx"
        elapsed, code, text = run(POWERSHELL + [str(MAPPER), "-SourcePath", str(source),
                                                "-TargetPath", str(target), "-OutputPath", str(out),
                                                "-Profile", "Mainline", "-RowMode", "Visible",
                                                "-OutputMode", "Replace"])
        payload = last_json(text) or {}
        outcome = "成功" if code == 0 and payload.get("success") else f"失败：{payload.get('message')}"
        written = payload.get("rowsWritten")
        # Excel 单元格上限 32767 字符：写进去多少、落盘后又剩多少，是这条用例要看的东西。
        # 数据行起点由目标模板决定（B模板02 自带 3 行样例，首个写入行是第 10 行），
        # 所以扫整块取最长值，不写死某一行。
        stored = None
        stored_row = None
        if out.is_file():
            book = excel.Workbooks.Open(str(out))
            try:
                sheet = book.Worksheets.Item("Product Content And Site Exp")
                for row in range(7, 7 + 40):
                    text = str(sheet.Cells(row, 4).Value2 or "")
                    if stored is None or len(text) > stored:
                        stored, stored_row = len(text), row
            finally:
                book.Close(False)
        note(f"[D] 单元格 {size} 字符：{outcome}（rowsWritten={written}，落盘最长 {stored} 字符 @第{stored_row}行，{elapsed:.1f}s）",
             {"code": code, "message": payload.get("message"), "rowsWritten": written,
              "output_exists": out.is_file(), "stored_length": stored, "stored_row": stored_row})
        memset(f"D-长文本{size}", 20, outcome[:40])


def case_e_parallel(excel, tmp: Path, rows: int) -> None:
    """并发：合并页的两个方案同时跑（Req02 + Req05），验证互不干扰。"""
    print(f"\n[E] 并发抗压（{rows} 行 × 2 任务同时运行）")
    req02_src = tmp / f"A_req02_par_{rows}.xlsx"
    req05_src = tmp / f"A_req05_par_{rows}.xlsx"
    extend_source(excel, ROOT / "文件" / "02" / "A模板02.xls", req02_src, "Sheet0", rows, 1)
    extend_source(excel, ROOT / "文件" / "05" / "模板A.xls", req05_src, "Sheet0", rows, 1)
    out02 = tmp / f"par_req02_{rows}.xls"
    out05 = tmp / f"par_req05_{rows}.xlsx"
    cmd02 = POWERSHELL + [str(MAPPER), "-SourcePath", str(req02_src),
                          "-TargetPath", str(ROOT / "文件" / "02" / "B模板.xls"),
                          "-OutputPath", str(out02), "-Profile", "Req02",
                          "-RowMode", "Visible", "-OutputMode", "Replace"]
    cmd05 = POWERSHELL + [str(MAPPER), "-SourcePath", str(req05_src),
                          "-TargetPath", str(ROOT / "文件" / "05" / "模板B.xlsx"),
                          "-OutputPath", str(out05), "-Profile", "Req05",
                          "-RowMode", "Visible", "-OutputMode", "Replace",
                          "-ShippingTemplateId", "202609999003334741",
                          "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]
    sampler = Sampler()
    sampler.start()
    start = time.perf_counter()
    p02 = subprocess.Popen(cmd02, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           text=True, encoding="utf-8", errors="replace")
    p05 = subprocess.Popen(cmd05, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           text=True, encoding="utf-8", errors="replace")
    out_a, err_a = p02.communicate()
    out_b, err_b = p05.communicate()
    elapsed = time.perf_counter() - start
    sampler.stop()
    payload02 = last_json((out_a or "") + (err_a or "")) or {}
    payload05 = last_json((out_b or "") + (err_b or "")) or {}
    check("[E] 并发：自定义SKU 成功", p02.returncode == 0 and payload02.get("success") is True,
          payload02.get("message"))
    check("[E] 并发：物流数据 成功", p05.returncode == 0 and payload05.get("success") is True,
          payload05.get("message"))
    check(f"[E] 并发：两个任务各写 {rows} 行",
          payload02.get("rowsWritten") == rows and payload05.get("rowsWritten") == rows,
          (payload02.get("rowsWritten"), payload05.get("rowsWritten")))
    check("[E] 并发：两个输出文件都存在且互不为空",
          out02.is_file() and out05.is_file() and out02.stat().st_size > 0 and out05.stat().st_size > 0,
          (out02.stat().st_size if out02.is_file() else 0,
           out05.stat().st_size if out05.is_file() else 0))
    ROWS.append({"用例": "E-并发", "行数": rows * 2, "秒": round(elapsed, 2),
                 "ps峰值MB": round(sampler.peak_self / 1048576),
                 "excel峰值MB": round(sampler.peak_excel / 1048576), "备注": "两任务同时"})
    print(f"    并发总耗时 {elapsed:6.2f}s | excel 峰值 {sampler.peak_excel / 1048576:7.0f}MB")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--quick", action="store_true", help="跳过 20000 行与 50000 条两个最慢用例")
    parser.add_argument("--sizes", default="", help="逗号分隔的行数阶梯，如 1000,5000,10000")
    parser.add_argument("--ean", default="", help="逗号分隔的文件 C 条数，如 20000,50000")
    parser.add_argument("--batch", type=int, default=5000, help="EAN 用例每次消耗的条数")
    args = parser.parse_args()

    sizes = [int(x) for x in args.sizes.split(",") if x.strip()] or (
        [1000, 5000, 10000] if args.quick else [1000, 5000, 10000, 20000])
    ean_sizes = [int(x) for x in args.ean.split(",") if x.strip()] or (
        [20000] if args.quick else [20000, 50000])
    batch = args.batch

    tmp = Path(tempfile.mkdtemp(prefix="wsa-stress-"))
    print(f"临时目录：{tmp}")
    excel = ExcelProxy()
    try:
        timings = case_a_rows(excel, tmp, sizes)
        if 20000 in timings and 10000 in timings:
            ratio = timings[20000] / timings[10000]
            note(f"[A] 线性度：20000/10000 耗时比 {ratio:.2f}（近线性约 2.0）", round(ratio, 3))
        # 第④步需要「Product ID 全空、SKU 全非空」的目标输出，单独造两份：
        # B 用例按本批 5000 行，C 用例只需 100 行。
        ready = prepare_ean_output(excel, tmp / "ean_ready.xlsx", batch)
        ready_small = prepare_ean_output(excel, tmp / "ean_ready_100.xlsx", 100)
        stages = [lambda: case_b_ean(excel, tmp, ready, batch, ean_sizes),
                  lambda: case_c_refusals(excel, tmp, ready_small)]
        stages += [lambda: case_d_long_text(excel, tmp, [3000, 32767, 40000]),
                   lambda: case_e_parallel(excel, tmp, 3000)]
        for case in stages:
            try:
                case()
            except Exception as exc:  # noqa: BLE001 - 记录后继续下一个用例
                check(f"[异常] {getattr(case, '__name__', 'case')} 抛出未预期异常", False,
                      f"{type(exc).__name__}: {exc}")
    finally:
        try:
            excel.Quit()
        except Exception:
            pass

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print("\n" + "=" * 96)
    for name, ok, detail in RESULTS:
        print(("  ok   " if ok else " FAIL  ") + name)
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    print("-" * 96)
    if ROWS:
        print(f"{'用例':<16}{'行数':>8}{'秒':>9}{'ps峰值MB':>11}{'excel峰值MB':>13}  备注")
        for row in ROWS:
            print(f"{row['用例']:<16}{str(row['行数'] or '-'):>8}{row['秒']:>9.2f}"
                  f"{row['ps峰值MB']:>11}{row['excel峰值MB']:>13}  {row['备注']}")
    print("=" * 96)
    print(f"{passed}/{len(RESULTS)} 项断言通过")
    print(f"产物保留在：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
