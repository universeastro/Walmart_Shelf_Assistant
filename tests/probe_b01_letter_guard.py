"""T79 独立复核：优化 01 标准 3 / C06-05 —— 「B模板01 上不得把值写进字母相同但语义不同的列」。

契约原文（`PROJECT.md`，两处）：
  · 优化 01 标准 3（列字母错位防护）：`B模板01.xlsx` 上运行时，不得把值写进与需求文档
    所列列字母相同、但语义不同的列。
  · C06-05：在 `B模板01` 上运行商品基础数据，缺列**计入 `skipped` + 警告后继续**，不整体阻断；
    但 `BW`（第 2 个 `Variant Attribute Names (+)`）缺失**必须**出现在 JSON 摘要与日志中，
    **不得静默**。

**为什么这条风险最高**：文档 01 的 22 个列字母描述的是 `B模板02`（已实测 22/22 命中），
而 `B模板01` 是它的真子集（91/100 列），列字母整体左移。实测 B01 上多数常量解析到的字母
与文档字母不同（如 `unit` 文档 `AC` → B01 `AA`；`warranty text` 文档 `BS` → B01 `BK`）。
若实现按文档字母硬写，就会错位。

**期望值一律从原文取，不手打**（本仓库踩过手打中文漏字造成假 FAIL 的坑）：
  · 契约字母表 —— 从 `PROJECT.md` 正文的「E 列标题 …」段落正则解析；
  · 实现字母表 —— 从 `excel_mapper.ps1` 的 `$constantDefinitions` 正则解析；
  两者**先互相校验**，不一致即为缺陷，再进入行为断言。

**方法**：给 22 个常量各一个唯一哨兵值（`ZZ00`…`ZZ21`），跑一次 B01，在写入行逐列扫描：
  ① 每个哨兵恰好出现一次，且只在它**实际解析到**的列；
  ② 该常量的**文档字母**那一列不含它的哨兵（除非文档字母 = 解析字母）；
  ③ 没有解析到列的常量（B01 缺列）必须出现在 `skipped`/`warnings` 中，且其哨兵不落任何列。
用哨兵而非真实值，是为排除 `1`/`No` 这类通用值在列间碰撞造成的假阳性。

用法：py tests/probe_b01_letter_guard.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

import base64
import json
import re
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
MAPPER = ROOT / "excel_mapper.ps1"
PROJECT = ROOT / "PROJECT.md"
SOURCE = ROOT / "tests" / "fixtures" / "A_sample.xls"
TARGET_B01 = ROOT / "文件" / "01" / "B模板01.xlsx"
SHEET = "Product Content And Site Exp"

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def contract_letters() -> list[tuple[str, str]]:
    """从 PROJECT.md 正文解析 22 条「<字母> 列标题 <叶子名>」，保持原文顺序。"""
    text = PROJECT.read_text(encoding="utf-8")
    pairs = re.findall(r"([A-Z]{1,2}) 列标题 ([^、\n]+?)(?=[、\n])", text)
    # 只取优化 01 那一段的 22 条（首条为 E 列标题 Spec Product Type）
    start = next((i for i, (letter, leaf) in enumerate(pairs)
                  if letter == "E" and leaf.startswith("Spec Product Type")), None)
    if start is None:
        return []
    return [(letter, leaf.strip()) for letter, leaf in pairs[start:start + 22]]


def mapper_letters() -> list[dict]:
    """从 excel_mapper.ps1 的 $constantDefinitions 解析实现自己的定义表。"""
    text = MAPPER.read_text(encoding="utf-8-sig")
    pattern = re.compile(
        r"Key\s*=\s*'(\w+)';\s*Leaf\s*=\s*'([^']+)';\s*Path\s*=\s*'[^']*';\s*"
        r"Occurrence\s*=\s*(\d+);\s*ValueType\s*=\s*'(\w+)';\s*Requested\s*=\s*'([A-Z]+)'")
    return [{"key": m.group(1), "leaf": m.group(2), "occurrence": int(m.group(3)),
             "value_type": m.group(4), "requested": m.group(5)}
            for m in pattern.finditer(text)]


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="t79-b01guard-"))

    # ── 期望值来源校验：契约表 vs 实现表 ────────────────────────────────────
    contract = contract_letters()
    definitions = mapper_letters()
    check("从 PROJECT.md 解析出 22 条常量列字母（契约原表）",
          len(contract) == 22, len(contract))
    check("从 excel_mapper.ps1 解析出 22 条常量定义（实现原表）",
          len(definitions) == 22, len(definitions))

    # 注意：这条列表推导只有在**真的发现漂移**时才会求值。原先写成 {"契约": c, ...}
    # 引用了一个不存在的名字，一旦契约与实现不一致就抛 NameError，反而报不出漂移表。
    drift = [{"契约": (c_letter, c_leaf), "实现": (d["requested"], d["leaf"])}
             for (c_letter, c_leaf), d in zip(contract, definitions)
             if c_letter != d["requested"] or c_leaf.lower() != d["leaf"].lower()]
    check("契约字母表与实现字母表**逐条一致**（含顺序与叶子名）", not drift, drift)
    if not (len(contract) == 22 and len(definitions) == 22 and not drift):
        return _report(tmp)

    # ── 跑一次 B01，22 个唯一哨兵 ──────────────────────────────────────────
    sentinels = {d["key"]: f"ZZ{i:02d}" for i, d in enumerate(definitions)}
    out = tmp / "b01_sentinel.xlsx"
    b64 = base64.b64encode(json.dumps(sentinels).encode("utf-8")).decode("ascii")
    proc = subprocess.run(
        ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(MAPPER),
         "-SourcePath", str(SOURCE), "-TargetPath", str(TARGET_B01), "-OutputPath", str(out),
         "-Profile", "Mainline", "-RowMode", "All", "-OutputMode", "Replace",
         "-MainlineConstantsBase64", b64],
        capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    try:
        res = json.loads(lines[-1]) if lines else {}
    except (ValueError, json.JSONDecodeError):
        res = {}

    check("B01：22 个哨兵常量下映射器跑通（缺列不整体阻断，C06-05）",
          proc.returncode == 0 and res.get("success") is True,
          (proc.returncode, lines[-1][:300] if lines else "无输出"))
    if res.get("success") is not True:
        return _report(tmp)

    # ── 建立「定义 → 实际解析列」的对应 ────────────────────────────────────
    param_mappings = [m for m in res["mappings"] if m.get("sourceMethod") == "parameter"]
    by_leaf: dict[str, list[str]] = {}
    for m in param_mappings:
        by_leaf.setdefault(str(m["targetField"]).lower(), []).append(m["targetColumn"])

    resolution: dict[str, dict] = {}
    for d in definitions:
        cols = by_leaf.get(d["leaf"].lower(), [])
        idx = d["occurrence"] - 1
        resolution[d["key"]] = {
            "leaf": d["leaf"], "requested": d["requested"],
            "resolved": cols[idx] if idx < len(cols) else None,
        }

    resolved_n = sum(1 for r in resolution.values() if r["resolved"])
    moved = {k: (r["requested"], r["resolved"]) for k, r in resolution.items()
             if r["resolved"] and r["resolved"] != r["requested"]}
    missing = {k: r for k, r in resolution.items() if not r["resolved"]}
    print(f"  B01：{resolved_n}/22 个常量解析到列；其中 {len(moved)} 个字母与文档不同；"
          f"{len(missing)} 个未解析")
    for k, (req, got) in moved.items():
        print(f"    {k:<26} 文档 {req:>3} → B01 {got}")

    check("B01：确有多个常量的解析字母与文档字母不同（本项因此不是空断言）",
          len(moved) >= 10, moved)

    # ── C06-05：未解析的必须出现在 skipped/warnings，且点名 BW ─────────────
    notes = json.dumps({"skipped": res.get("skipped"), "warnings": res.get("warnings")},
                       ensure_ascii=False)
    # ⚠ 期望串从**解析到的定义**取，不手打内部 Key 名（首版手打 `VariantAttributeName2`
    #   造成假 FAIL：实现按契约报告的是「请求字母 / 叶子名」这一人读形式，不是内部键名）。
    silent = []
    for key, r in missing.items():
        token = f"{r['requested']} / {r['leaf']}"
        if token not in notes:
            silent.append({"key": key, "期望串": token})
    check("C06-05：未解析的常量全部以「请求字母 / 叶子名」出现在 skipped/warnings（无静默缺列）",
          not silent, {"未解析": list(missing), "未命中": silent, "摘要": notes[:500]})
    bw = next((r for k, r in missing.items() if r["requested"] == "BW"), None)
    check("C06-05：BW（第 2 个 Variant Attribute Names (+)）缺失被显式点名，未静默",
          bw is not None and f"BW / {bw['leaf']}" in notes, notes[:400])

    # ── 读回输出：逐列扫描哨兵 ─────────────────────────────────────────────
    row = int(res["writeStartRow"])
    letters = {c2i(letter) for letter, _ in contract}
    letters |= {c2i(r["resolved"]) for r in resolution.values() if r["resolved"]}
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        book = excel.Workbooks.Open(str(out), 0, True)
        try:
            sheet = book.Worksheets.Item(SHEET)
            rowvals = {c: sheet.Cells(row, c).Value2 for c in sorted(letters)}
        finally:
            book.Close(False)
    finally:
        excel.Quit()

    misplaced, absent, leaked = {}, [], {}
    for key, r in resolution.items():
        sentinel = sentinels[key]
        found = [c for c, v in rowvals.items() if v == sentinel]
        if r["resolved"] is None:
            if found:
                leaked[key] = {"哨兵": sentinel, "却在列": found}
            continue
        if not found:
            absent.append(key)
        elif found != [c2i(r["resolved"])]:
            misplaced[key] = {"哨兵": sentinel, "应在": r["resolved"],
                              "实际": found, "文档字母": r["requested"]}

    check("B01：已解析常量的哨兵全部落盘（后续断言不是对着空格做的）", not absent, absent)
    check("B01：每个哨兵**只**出现在其解析列（无错位写入）", not misplaced, misplaced)
    check("B01：未解析的常量其哨兵**不落任何列**（缺列不误写）", not leaked, leaked)

    # ── 核心：文档字母那一列不得含该常量的值 ───────────────────────────────
    at_doc = {}
    for key, r in resolution.items():
        if r["resolved"] is None or r["resolved"] == r["requested"]:
            continue
        if rowvals.get(c2i(r["requested"])) == sentinels[key]:
            at_doc[key] = {"文档字母": r["requested"], "实际解析": r["resolved"]}
    check("B01：文档字母那一列**不含**该常量的值（未按文档字母硬写，标准 3 核心）",
          not at_doc, at_doc)

    return _report(tmp)


def _report(tmp: Path) -> int:
    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    print(f"产物目录：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
