"""T79 独立复核：T76/C06-07「仅商品基础数据 的 Warranty Text 常量写入数据格使用水平对齐=填充(5)」。

**独立于 `tests/verify_mainline_constants.ps1`（Codex 自测）**：自跑映射器、自读对齐、自选基线。

基线很重要（这正是本探针两次假 FAIL 的教训）：
  · 「既有字段对齐规则**保持不变**」的基线是**改动前的映射器**，不是模板。
    实测 B02 的 20 个既有映射列在写入行的对齐是 1→5（`color` 为 1→-4131），
    但用 `HEAD`（99daca4，T76 之前）的映射器跑同一组参数得到**完全相同**的结果
    → 该行为**先于 T76 存在**，不是本轮引入。
  · 「写入格变为 Fill」在同一模板上未必**可观测**：B02 的 Warranty Text 列本来就是 Fill，
    所以要看 B01（该列基线为 General）。两个模板都测，才能既证「结果正确」又证「改动有效」。

判据（README 第 25 行 / C06-07）：Warranty Text 常量**仅**对**本批实际写入的数据单元格**用 Fill(5)；
表头、已有数据、未写入单元格不应用；其余 21 个常量列与既有映射列的对齐规则保持不变。

用 COM 读对齐（不用 openpyxl——它不解析列样式继承，会得出相反结论）。

用法：py tests/probe_warranty_alignment.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import base64
import json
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
from openpyxl.utils import column_index_from_string as c2i  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "tests" / "fixtures" / "A_sample.xls"
TARGET_02 = ROOT / "文件" / "01" / "B模板02.xlsx"
TARGET_01 = ROOT / "文件" / "01" / "B模板01.xlsx"
MAPPER = ROOT / "excel_mapper.ps1"
SHEET = "Product Content And Site Exp"
XL_FILL = 5
PRE_T76_COMMIT = "99daca4"      # 最后一次改动 excel_mapper.ps1 的提交（在 T76 之前）

SCAN_ROWS = 26
SCAN_COLS = 95

CONSTANTS = {
    "SpecProductType": "Gadget", "ProductIdType": "UPC", "BrandName": "ACME-LOGO",
    "CountryOfOrigin": "CN", "Condition": "New", "FulfillmentCenterId": "10003242131",
    "InventoryQuantity": "7", "CountPerPack": "1", "MultipackQuantity": "1",
    "Prop65WarningRequired": "No", "HasWrittenWarranty": "Yes", "Unit": "Inch",
    "Measure": "5", "AdditionalFeatures": "F1", "Prop65WarningText": "W",
    "WarrantyText": "1 Year Limited", "VariantAttributeName1": "Color",
    "VariantAttributeName2": "Size", "SwatchVariantAttribute": "Color",
    "FulfillmentLagTime": "2", "ShipsInOriginalPackaging": "No", "MustShipAlone": "No",
}

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def run_mapper(mapper: Path, out: Path, target: Path, constants: dict | None,
               output_mode: str = "Replace") -> tuple[int, dict | str]:
    cmd = [
        "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(mapper),
        "-SourcePath", str(SOURCE), "-TargetPath", str(target), "-OutputPath", str(out),
        "-Profile", "Mainline", "-RowMode", "All", "-OutputMode", output_mode,
    ]
    if constants:
        cmd += ["-MainlineConstantsBase64",
                base64.b64encode(json.dumps(constants).encode("utf-8")).decode("ascii")]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    raw = lines[-1] if lines else ""
    try:
        return proc.returncode, json.loads(raw)
    except (ValueError, json.JSONDecodeError):
        return proc.returncode, raw


def read_grid(excel, path: Path) -> dict:
    """(行,列) -> (水平对齐, 显示文本)，只读打开，绝不写回。"""
    book = excel.Workbooks.Open(str(path), 0, True)
    try:
        sheet = book.Worksheets.Item(SHEET)
        snapshot = {}
        for row in range(1, SCAN_ROWS + 1):
            for col in range(1, SCAN_COLS + 1):
                snapshot[(row, col)] = (int(sheet.Cells(row, col).HorizontalAlignment),
                                        sheet.Cells(row, col).Value2)
        return snapshot
    finally:
        book.Close(False)


def excel_session():
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    return excel


def const_specs(res: dict) -> list[tuple[str, str]]:
    """22 个常量列；**按列表**保留，不按 targetField 建 dict
    （VariantAttributeName1/2 共用同一个 targetField，建 dict 会塌成 21 条）。"""
    return [(m["targetField"], m["targetColumn"])
            for m in res["mappings"] if m.get("sourceMethod") == "parameter"]


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="t79-warranty-"))
    out_02 = tmp / "b02.xlsx"

    code, res = run_mapper(MAPPER, out_02, TARGET_02, CONSTANTS, "Replace")
    check("B02：映射器退出码 0 且 success=true",
          code == 0 and isinstance(res, dict) and res.get("success") is True,
          (code, res if isinstance(res, str) else res.get("message")))
    if not isinstance(res, dict) or res.get("success") is not True:
        print("映射未成功，后续断言无法进行。")
        return _report(tmp)

    specs = const_specs(res)
    check("B02：从 mappings 取到 22 个已解析常量列（sourceMethod=parameter）",
          len(specs) == 22, len(specs))
    const_keys = {f"{f}#{c}": c2i(c) for f, c in specs}
    bs_col_02 = c2i(next(c for f, c in specs if f == "warranty text"))
    const_cols_02 = set(const_keys.values())
    row_written = int(res["writeStartRow"])
    written_rows = list(range(row_written, row_written + int(res["rowsWritten"])))
    check("B02：写入区为单行（A_sample 夹具仅 1 行数据）→「写入格」定义清晰",
          len(written_rows) == 1, (row_written, res["rowsWritten"]))

    # ── 基线 1：模板 ────────────────────────────────────────────────────────
    excel = excel_session()
    try:
        tpl_02 = read_grid(excel, TARGET_02)
        out_02_grid = read_grid(excel, out_02)
    finally:
        excel.Quit()

    # 1. 结果正确性：Warranty Text 写入格必须是 Fill
    check("B02：Warranty Text 写入格的水平对齐为 Fill(5)",
          all(out_02_grid[(r, bs_col_02)][0] == XL_FILL for r in written_rows),
          {r: out_02_grid[(r, bs_col_02)][0] for r in written_rows})

    # 2. 唯一性：其余 21 个常量写入格都**不是** Fill
    others = {k: out_02_grid[(written_rows[0], c)][0]
              for k, c in const_keys.items() if c != bs_col_02}
    check("B02：其余 21 个常量列的写入格均**未**使用 Fill(5)",
          all(v != XL_FILL for v in others.values()),
          {k: v for k, v in others.items() if v == XL_FILL})

    # 3. 非空断言：22 个常量格确实写入（否则第 1/2 项是空断言）
    empty = [k for k, c in const_keys.items()
             if out_02_grid[(written_rows[0], c)][1] in (None, "")]
    check("B02：写入行的 22 个常量格全部有值（证明对齐断言不是对着空格做的）",
          not empty, empty)

    # 4. 窄作用域：Warranty Text 列表头行与写入区外的行都未改动
    before = [(r, bs_col_02) for r in range(1, row_written)]
    after = [(r, bs_col_02) for r in range(written_rows[-1] + 1, SCAN_ROWS + 1)]
    changed_before = {r: (tpl_02[(r, bs_col_02)][0], out_02_grid[(r, bs_col_02)][0])
                      for r, _ in before if tpl_02[(r, bs_col_02)][0] != out_02_grid[(r, bs_col_02)][0]}
    changed_after = {r: (tpl_02[(r, bs_col_02)][0], out_02_grid[(r, bs_col_02)][0])
                     for r, _ in after if tpl_02[(r, bs_col_02)][0] != out_02_grid[(r, bs_col_02)][0]}
    check("B02：Warranty Text 列的表头行与已有数据行（写入行之前）对齐未改动",
          not changed_before, changed_before)
    check("B02：Warranty Text 列在写入区之后的行对齐未改动",
          not changed_after, changed_after)

    # ── 基线 2：**T76 之前**的映射器（契约「保持不变」的正确基线）──────────
    head_mapper = tmp / "mapper_pre_t76.ps1"
    blob = subprocess.run(["git", "show", f"{PRE_T76_COMMIT}:excel_mapper.ps1"],
                          capture_output=True, cwd=str(ROOT))
    head_mapper.write_bytes(blob.stdout)
    check(f"取到 T76 之前的映射器（{PRE_T76_COMMIT}）用于基线对比",
          len(blob.stdout) > 10000, len(blob.stdout))

    out_head = tmp / "b02_pre_t76.xlsx"
    code_h, res_h = run_mapper(head_mapper, out_head, TARGET_02, None, "Replace")
    check(f"T76 之前的映射器（{PRE_T76_COMMIT}）可独立跑通同一组参数",
          code_h == 0 and out_head.is_file(),
          (code_h, res_h if isinstance(res_h, str) else res_h.get("message")))

    if code_h == 0 and out_head.is_file():
        excel = excel_session()
        try:
            head_grid = read_grid(excel, out_head)
        finally:
            excel.Quit()
        # 只比较**非**常量列（老映射器不写常量列）
        nonconst = [(r, c) for r in range(1, SCAN_ROWS + 1) for c in range(1, SCAN_COLS + 1)
                    if c not in const_cols_02]
        drift = {k: (head_grid[k][0], out_02_grid[k][0])
                 for k in nonconst if head_grid[k][0] != out_02_grid[k][0]}
        check("B02：20 个既有映射列（及全部其它非常量列）的对齐与 T76 之前**逐格一致**"
              "（证明「既有字段对齐规则保持不变」；可见的 1→5 系历史行为，非本轮引入）",
              not drift, dict(list(drift.items())[:12]))

    # ── 可观测性：在 Warranty Text 列基线**非** Fill 的 B01 上验证 ──────────
    out_01 = tmp / "b01.xlsx"
    code_1, res_1 = run_mapper(MAPPER, out_01, TARGET_01, CONSTANTS, "Replace")
    check("B01：映射器退出码 0 且 success=true",
          code_1 == 0 and isinstance(res_1, dict) and res_1.get("success") is True,
          (code_1, res_1 if isinstance(res_1, str) else res_1.get("message")))

    if isinstance(res_1, dict) and res_1.get("success") is True:
        specs_01 = const_specs(res_1)
        bs_col_01 = c2i(next(c for f, c in specs_01 if f == "warranty text"))
        keys_01 = {f"{f}#{c}": c2i(c) for f, c in specs_01}
        row_01 = int(res_1["writeStartRow"])
        rows_01 = list(range(row_01, row_01 + int(res_1["rowsWritten"])))

        excel = excel_session()
        try:
            tpl_01 = read_grid(excel, TARGET_01)
            out_01_grid = read_grid(excel, out_01)
        finally:
            excel.Quit()

        base_bs = tpl_01[(row_01, bs_col_01)][0]
        final_bs = out_01_grid[(row_01, bs_col_01)][0]
        check("B01：Warranty Text 列基线**不是** Fill（否则本项无观测力）",
              base_bs != XL_FILL, base_bs)
        check("B01（可观测）：写入格的水平对齐由非 Fill 变为 Fill(5)",
              final_bs == XL_FILL, (base_bs, final_bs))

        b01_drift = {r: (tpl_01[(r, bs_col_01)][0], out_01_grid[(r, bs_col_01)][0])
                     for r in list(range(1, row_01)) + list(range(rows_01[-1] + 1, SCAN_ROWS + 1))
                     if tpl_01[(r, bs_col_01)][0] != out_01_grid[(r, bs_col_01)][0]}
        check("B01：Warranty Text 列的表头/已有数据/未写入格对齐均未改动",
              not b01_drift, b01_drift)

        other_01 = {k: out_01_grid[(row_01, c)][0]
                    for k, c in keys_01.items() if c != bs_col_01}
        check("B01：其余 21 个常量列的写入格均未使用 Fill(5)",
              all(v != XL_FILL for v in other_01.values()),
              {k: v for k, v in other_01.items() if v == XL_FILL})

    # ── 追加批同样覆盖 ─────────────────────────────────────────────────────
    # ⚠ `AppendExisting` 是「在**已有输出**末尾追加」，必须先用 Replace 造出该文件。
    out_append = tmp / "append.xlsx"
    seed_code, seed_res = run_mapper(MAPPER, out_append, TARGET_02, CONSTANTS, "Replace")
    check("追加批前置：先用 Replace 生成输出文件",
          seed_code == 0 and out_append.is_file(),
          (seed_code, seed_res if isinstance(seed_res, str) else seed_res.get("message")))
    code_2, res_2 = run_mapper(MAPPER, out_append, TARGET_02, CONSTANTS, "AppendExisting")
    if code_2 == 0 and isinstance(res_2, dict) and res_2.get("success") is True:
        start_2 = int(res_2["writeStartRow"])
        new_rows = list(range(start_2, start_2 + int(res_2["rowsWritten"])))
        excel = excel_session()
        try:
            app_grid = read_grid(excel, out_append)
        finally:
            excel.Quit()
        check("追加批：新增数据行的 Warranty Text 格同样为 Fill(5)",
              bool(new_rows) and all(app_grid[(r, bs_col_02)][0] == XL_FILL for r in new_rows),
              {r: app_grid[(r, bs_col_02)][0] for r in new_rows})
    else:
        check("追加批映射成功（AppendExisting）", False,
              (code_2, res_2 if isinstance(res_2, str) else res_2.get("message")))

    return _report(tmp)


def _report(tmp: Path) -> int:
    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        if not ok:
            print(f"  FAIL  {name}")
            if detail is not None:
                print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    print(f"产物目录（保留供人工复核）：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
