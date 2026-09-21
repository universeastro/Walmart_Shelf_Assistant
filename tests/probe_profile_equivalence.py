"""T79 独立复核：优化 01 标准 2b / 优化 02 标准 10 / C08 标准 8 —— 「输出逐格不变 / 逐字节等价」。

契约原文（`PROJECT.md`）：
  · 优化 01 标准 2b：「`Req02`/`Req03`/`Req04`/`Req05` 四个方案的既有专项与 GUI 集成回归
    **全绿且输出逐格不变**；不填任何常量值直接跑 `Mainline` 时，输出与改动前**逐字节等价**」
  · 优化 02 标准 10：「上架选品信息、自定义SKU、代入价格计算、填充物流信息 的既有专项与 GUI 集成回归
    **全绿且输出逐格不变**；不填任何常量值直接跑 `Req04` 时，输出与改动前**逐字节等价**」
  · C08 标准 8：「填充物流信息 输出逐格不变」

基线口径（照 `PROJECT.md` 明写的 T59 口径）：`git show <改动前提交>:excel_mapper.ps1`。
取 `99daca4`（最后一次改动 `excel_mapper.ps1` 的提交，早于优化 01 与优化 02），
它与当前版的差异 = 优化 01 + 优化 02 + T72/T76/T78 的全部映射侧改动。

对每个方案跑**两次**（基线映射器 / 当前映射器，参数逐字相同），再：
  ① 比对输出文件**字节**是否相同（「逐字节等价」）；
  ② 用 `tests/compare_value2.ps1` 比对整个已用区域的 `Value2`（「逐格不变」）。

⚠ **「逐字节等价」按字面不可达**（本探针第一节即为该结论的可执行证据）：同一个映射器
连跑三次得到三份不同的字节流（271772 / 271212 / 271135），基线映射器对自己跑两次也不同。
Excel 会非确定性地重新序列化整个 OOXML 包，**任何实现都无法与自身逐字节相等**。
故该项的**可测等价物**是：整表 `Value2` 零差异 + OOXML **部件名集合**无增无减（无丢失）。
两者都在下面逐方案断言。

⚠ 参数里**不传**任何常量值：这正是「新功能的关闭态即旧行为」的判据。

用法：py tests/probe_profile_equivalence.py    退出码 0 = 全过，1 = 有失败。
"""

from __future__ import annotations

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

ROOT = Path(__file__).resolve().parent.parent
MAPPER = ROOT / "excel_mapper.ps1"
COMPARE = ROOT / "tests" / "compare_value2.ps1"
BASELINE_COMMIT = "99daca4"

# (标签, Profile, 源, 目标, 额外参数)  —— 额外参数逐字取自各方案自己的 verify 脚本
CASES = [
    ("上架选品信息（不填常量）", "Mainline",
     ROOT / "tests" / "fixtures" / "A_sample.xls", ROOT / "文件" / "01" / "B模板02.xlsx", []),
    ("自定义SKU", "Req02",
     ROOT / "tests" / "fixtures" / "A_req02_sample.xlsx",
     ROOT / "tests" / "fixtures" / "B_req02_sample.xlsx", ["-WriteMode", "Replace"]),
    ("代入价格计算", "Req03",
     ROOT / "tests" / "fixtures" / "A_req03_sample.xls",
     ROOT / "tests" / "fixtures" / "B_req03_sample.xls", []),
    ("上架价格信息（不填常量）", "Req04",
     ROOT / "文件" / "04" / "A模板.xls", ROOT / "文件" / "04" / "B模板.xlsx", []),
    ("填充物流信息", "Req05",
     ROOT / "文件" / "05" / "模板A.xls", ROOT / "文件" / "05" / "模板B.xlsx",
     ["-ShippingTemplateId", "202609999003334741",
      "-FulfillmentCenterId", "10003242131", "-ActionType", "Add"]),
]

RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def run_mapper(mapper: Path, source: Path, target: Path, out: Path, profile: str,
               extra: list[str]) -> tuple[int, dict | str]:
    cmd = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(mapper),
           "-SourcePath", str(source), "-TargetPath", str(target), "-OutputPath", str(out),
           "-Profile", profile, "-RowMode", "Visible", "-OutputMode", "Replace", *extra]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = [ln for ln in (proc.stdout or "").splitlines() if ln.strip()]
    raw = lines[-1] if lines else ""
    try:
        return proc.returncode, json.loads(raw)
    except (ValueError, json.JSONDecodeError):
        return proc.returncode, raw


def zip_parts(path: Path) -> set[str]:
    """OOXML 包的部件名集合（用于判「有无丢失」，不比内容——Excel 会重新序列化）。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        return {n for n in z.namelist() if not n.endswith("/")}


def value2_diff(sheet: str, left: Path, right: Path) -> tuple[int | None, str]:
    proc = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                           "-File", str(COMPARE), "-Left", str(left), "-Right", str(right),
                           "-SheetName", sheet],
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (proc.stdout or "") + (proc.stderr or "")
    m = re.search(r"TOTAL DIFF CELLS = (\d+)", out)
    if not m:
        return None, out.strip()[-600:]
    return int(m.group(1)), out.strip()


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="t79-equiv-"))

    baseline = tmp / "excel_mapper_baseline.ps1"
    blob = subprocess.run(["git", "show", f"{BASELINE_COMMIT}:excel_mapper.ps1"],
                          capture_output=True, cwd=str(ROOT))
    baseline.write_bytes(blob.stdout)
    check(f"取到基线映射器 `{BASELINE_COMMIT}`（改动前实现）",
          len(blob.stdout) > 10000, len(blob.stdout))

    # ── 对照实验：「逐字节等价」按字面是否可达？同一个映射器连跑三次 ──────────
    det_runs = []
    for i in range(3):
        det_out = tmp / f"determinism_{i}{CASES[0][3].suffix}"
        code_d, _ = run_mapper(MAPPER, CASES[0][2], CASES[0][3], det_out, "Mainline", [])
        if code_d == 0 and det_out.is_file():
            det_runs.append(det_out.read_bytes())
    check("对照实验：同一个映射器 / 同一组参数连跑 3 次的字节流**不一致** "
          "⇒「逐字节等价」按字面在任何实现上都不可达（故以 Value2 零差异 + 部件无丢失为可测等价物）",
          len(det_runs) == 3 and len(set(det_runs)) > 1,
          {"字节数": [len(b) for b in det_runs],
           "不同字节流数": len(set(det_runs))})

    for label, profile, source, target, extra in CASES:
        for path in (source, target):
            if not path.is_file():
                check(f"{label}：源/目标模板存在", False, str(path))

        out_old = tmp / f"{profile}_old{target.suffix}"
        out_new = tmp / f"{profile}_new{target.suffix}"
        code_o, res_o = run_mapper(baseline, source, target, out_old, profile, extra)
        code_n, res_n = run_mapper(MAPPER, source, target, out_new, profile, extra)

        ok_o = code_o == 0 and isinstance(res_o, dict) and res_o.get("success") is True
        ok_n = code_n == 0 and isinstance(res_n, dict) and res_n.get("success") is True
        check(f"{label}：基线映射器跑通", ok_o,
              (code_o, res_o if isinstance(res_o, str) else res_o.get("message")))
        check(f"{label}：当前映射器跑通", ok_n,
              (code_n, res_n if isinstance(res_n, str) else res_n.get("message")))
        if not (ok_o and ok_n):
            continue

        # ① OOXML 部件名集合无增无减（「逐字节等价」的可测等价物之一）
        parts_old, parts_new = zip_parts(out_old), zip_parts(out_new)
        check(f"{label}：OOXML 部件名集合无增无减（无丢失）",
              parts_old == parts_new,
              {"缺失": sorted(parts_old - parts_new), "新增": sorted(parts_new - parts_old),
               "文件字节数": (out_old.stat().st_size, out_new.stat().st_size)})

        # ② 逐格不变（整表 Value2 A/B）
        sheet = str(res_n.get("targetSheet") or res_o.get("targetSheet") or "")
        diff, raw = value2_diff(sheet, out_old, out_new)
        check(f"{label}：整表 Value2 逐格不变（工作表 {sheet!r}）",
              diff == 0, None if diff is None else raw)
        if diff is None:
            print(f"  [{label}] compare_value2 未产出可解析结果：{raw}")

        # ③ 摘要中的起点/行数与基线逐值相等（标准 4/5 的口径）
        keys = ("rowsRead", "rowsWritten", "writeStartRow", "existingLastRow")
        same_summary = {k: (res_o.get(k), res_n.get(k)) for k in keys
                        if res_o.get(k) != res_n.get(k)}
        check(f"{label}：rowsRead/rowsWritten/writeStartRow/existingLastRow 与改动前逐值相等",
              not same_summary, same_summary)

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print(f"\n{'=' * 70}")
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if not ok and detail is not None:
            print(f"        detail = {detail!r}")
    print(f"{'=' * 70}")
    print(f"{passed}/{len(RESULTS)} 项通过")
    print(f"产物目录（保留供人工复核）：{tmp}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
