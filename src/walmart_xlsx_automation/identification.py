"""Format-based workbook identification, independent of file names.

A workbook is identified by its *structure signature*: sheet names (incl.
hidden states), header-row labels, absolute cell anchors, row prefixes and
column probes (EAN-13 checksums, data-row counts).  Candidates are eliminated
by hard checks; the survivor is the identified role.  Zero survivors or an
ambiguous tie raises TemplateMismatchError with per-candidate reasons, so a
wrong file can never be processed silently.

Signatures live in config/workbook_roles.json (see that file for the schema).
"""
from __future__ import annotations

import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from walmart_xlsx_automation.config import load_json
from walmart_xlsx_automation.ean import is_valid_ean13
from walmart_xlsx_automation.errors import NotAWorkbookError, TemplateMismatchError
from walmart_xlsx_automation.io.workbooks import OLE_MAGIC

_ROW_CAP = 50000
_cache: dict[tuple[str, int, int], dict[str, dict]] = {}


def _normalize(value: Any) -> str:
    """Canonical cell text: NFKC (full/half width), stripped, casefolded."""
    if value is None:
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip().casefold()


def workbook_structure(path: str | Path) -> dict[str, dict]:
    """{sheet_name: {"state": "visible"|"hidden", "rows": [tuple, ...]}}.

    The format is detected from magic bytes, never the file extension, and
    openpyxl is fed a byte buffer so its .xls extension rejection never
    applies to xlsx archives wearing an .xls name.
    """
    path = Path(path)
    key = (str(path), path.stat().st_mtime_ns, path.stat().st_size)
    if key in _cache:
        return _cache[key]
    with path.open("rb") as handle:
        magic = handle.read(8)
    structure: dict[str, dict] = {}
    if magic[:2] == b"PK":
        from io import BytesIO

        import openpyxl

        try:
            with path.open("rb") as stream:
                workbook = openpyxl.load_workbook(
                    BytesIO(stream.read()), read_only=True, data_only=True
                )
        except Exception as exc:
            # A ZIP that is not an xlsx (docx, corrupt download, ...) must not
            # crash identification with an English openpyxl error.
            raise NotAWorkbookError(f"{path} 无法作为 Excel 工作簿读取 ({exc})") from exc
        try:
            for sheet in workbook.worksheets:
                structure[sheet.title] = {
                    "state": "hidden" if sheet.sheet_state == "hidden" else "visible",
                    "rows": [tuple(row) for row in sheet.iter_rows(values_only=True)],
                }
        finally:
            workbook.close()
    elif magic == OLE_MAGIC:
        import xlrd

        try:
            book = xlrd.open_workbook(path, on_demand=True)
        except Exception as exc:
            raise NotAWorkbookError(f"{path} 无法作为 Excel 工作簿读取 ({exc})") from exc
        try:
            for sheet in book.sheets():
                structure[sheet.name] = {
                    "state": "hidden" if sheet.visibility else "visible",
                    "rows": [tuple(sheet.row_values(i)) for i in range(sheet.nrows)],
                }
        finally:
            book.release_resources()
    else:
        raise TemplateMismatchError(f"Unsupported Excel file signature: {path}")
    _cache[key] = structure
    return structure


def _cell_parts(address: str) -> tuple[int, int]:
    """'D4' -> (column, row) as 1-based ints."""
    letters = "".join(ch for ch in address if ch.isalpha()).upper()
    digits = "".join(ch for ch in address if ch.isdigit())
    column = 0
    for ch in letters:
        column = column * 26 + ord(ch) - 64
    return column, int(digits)


def _non_empty_count(rows: list[tuple], start_row: int) -> int:
    total = 0
    for row in rows[start_row - 1 :]:
        if any(value not in (None, "") for value in row):
            total += 1
            if total >= _ROW_CAP:
                break
    return total


def _check_sheets(signature: dict, structure: dict) -> str | None:
    for name in signature.get("sheets", []):
        if name not in structure:
            return f"缺少工作表 {name!r}"
    for name, state in (signature.get("sheet_states") or {}).items():
        info = structure.get(name)
        if info is None:
            return f"缺少工作表 {name!r}"
        if info["state"] != state:
            return f"工作表 {name!r} 状态应为 {state!r}，实际 {info['state']!r}"
    return None


def _check_headers(signature: dict, structure: dict) -> str | None:
    for entry in signature.get("headers", []):
        row_number = entry["row"]
        alternatives = entry.get("any_of") or [entry["labels"]]
        candidates = [entry["sheet"]] if entry.get("sheet") else list(structure)
        first_detail = ""
        for labels in alternatives:
            for name in candidates:
                info = structure.get(name)
                if info is None:
                    continue
                rows = info["rows"]
                if row_number > len(rows):
                    continue
                row = rows[row_number - 1]
                mismatches = []
                for column_text, expected in labels.items():
                    column = int(column_text)
                    actual = row[column - 1] if column <= len(row) else None
                    if _normalize(actual) != _normalize(expected):
                        mismatches.append(f"列{column} 期望 {expected!r} 实际 {actual!r}")
                if not mismatches:
                    break
                if not first_detail:
                    first_detail = f"{name} 第{row_number}行: {'; '.join(mismatches[:8])}"
            else:
                continue
            break
        else:
            return "表头不匹配" + (f": {first_detail}" if first_detail else "")
    return None


def _check_anchors(signature: dict, structure: dict) -> str | None:
    for entry in signature.get("anchors", []):
        name = entry["sheet"]
        info = structure.get(name)
        if info is None:
            return f"缺少工作表 {name!r}"
        column, row_number = _cell_parts(entry["cell"])
        rows = info["rows"]
        if row_number > len(rows):
            return f"{name}!{entry['cell']} 不存在（共 {len(rows)} 行）"
        row = rows[row_number - 1]
        actual = row[column - 1] if column <= len(row) else None
        if _normalize(actual) != _normalize(entry["value"]):
            return f"{name}!{entry['cell']} 期望 {entry['value']!r} 实际 {actual!r}"
    return None


def _check_row_prefix(signature: dict, structure: dict) -> str | None:
    for entry in signature.get("row_prefix", []):
        info = structure.get(entry["sheet"])
        if info is None:
            return f"缺少工作表 {entry['sheet']!r}"
        rows = info["rows"]
        if entry["row"] > len(rows):
            return f"{entry['sheet']} 只有 {len(rows)} 行，无第 {entry['row']} 行"
        row = rows[entry["row"] - 1]
        cell = row[entry["col"] - 1] if entry["col"] <= len(row) else None
        text = _normalize(cell)
        if not text.startswith(_normalize(entry["prefix"])):
            return (
                f"{entry['sheet']}!R{entry['row']}C{entry['col']} 不以 "
                f"{entry['prefix']!r} 开头，实际 {cell!r}"
            )
        for needle in entry.get("contains", []):
            if _normalize(needle) not in text:
                return f"{entry['sheet']}!R{entry['row']}C{entry['col']} 不含 {needle!r}"
    return None


def _probe_rows(signature: dict, structure: dict, probe: dict) -> tuple[list[tuple], str | None]:
    if probe.get("any_sheet"):
        for name, info in structure.items():
            return info["rows"], None
        return [], "工作簿没有任何工作表"
    name = probe.get("sheet")
    info = structure.get(name) if name else None
    if info is None:
        return [], f"缺少工作表 {name!r}"
    return info["rows"], None


def _check_probes(signature: dict, structure: dict) -> str | None:
    for probe in signature.get("probes", []):
        probe_type = probe["type"]
        if probe_type == "data_rows":
            rows, error = _probe_rows(signature, structure, probe)
            if error:
                return error
            count = _non_empty_count(rows, probe.get("start_row", 1))
            minimum = probe.get("min")
            maximum = probe.get("max")
            if minimum is not None and count < minimum:
                return f"数据行 {count} 少于要求 {minimum}"
            if maximum is not None and count > maximum:
                return f"数据行 {count} 多于上限 {maximum}"
        elif probe_type == "ean13":
            rows, error = _probe_rows(signature, structure, probe)
            if error:
                return error
            column = probe["column"]
            sample: list[str] = []
            for row in rows[probe.get("start_row", 1) - 1 :]:
                value = row[column - 1] if column <= len(row) else None
                if value not in (None, ""):
                    sample.append(str(value).strip())
                if len(sample) >= probe.get("min_rows", 5):
                    break
            if len(sample) < probe.get("min_rows", 5):
                return f"列{column} 有效样本不足 {probe.get('min_rows', 5)}"
            pass_rate = sum(is_valid_ean13(value) for value in sample) / len(sample)
            if pass_rate < probe.get("min_pass_rate", 0.9):
                return f"列{column} EAN-13 校验通过率仅 {pass_rate:.0%}"
        elif probe_type == "cell_empty":
            info = structure.get(probe["sheet"])
            if info is None:
                return f"缺少工作表 {probe['sheet']!r}"
            rows = info["rows"]
            if probe["row"] <= len(rows) and probe["col"] <= len(rows[probe["row"] - 1]):
                if _normalize(rows[probe["row"] - 1][probe["col"] - 1]) != "":
                    return f"{probe['sheet']}!R{probe['row']}C{probe['col']} 应为空"
        elif probe_type == "nonempty_col_range":
            rows, error = _probe_rows(signature, structure, probe)
            if error:
                return error
            sample: list[int] = []
            for row in rows[probe.get("start_row", 1) - 1 :]:
                count = sum(1 for value in row if value not in (None, ""))
                if count:
                    sample.append(count)
                if len(sample) >= probe.get("sample_rows", 20):
                    break
            if len(sample) < probe.get("min_sample_rows", 3):
                return "数据样本不足"
            minimum = probe.get("min_cols", 2)
            maximum = probe.get("max_cols", 12)
            pass_rate = sum(minimum <= count <= maximum for count in sample) / len(sample)
            if pass_rate < probe.get("min_pass_rate", 0.8):
                return (
                    f"数据行非空列数 {sorted(set(sample))[:10]} 落入 "
                    f"[{minimum},{maximum}] 的比例仅 {pass_rate:.0%}"
                )
        elif probe_type == "cell_not_in":
            info = structure.get(probe["sheet"])
            if info is None:
                return f"缺少工作表 {probe['sheet']!r}"
            rows = info["rows"]
            if probe["row"] <= len(rows) and probe["col"] <= len(rows[probe["row"] - 1]):
                actual = _normalize(rows[probe["row"] - 1][probe["col"] - 1])
                if actual in {_normalize(value) for value in probe["values"]}:
                    return (
                        f"{probe['sheet']}!R{probe['row']}C{probe['col']} 取值 "
                        f"{rows[probe['row'] - 1][probe['col'] - 1]!r} 命中排除列表"
                    )
        else:
            raise ValueError(f"Unknown probe type: {probe_type}")
    return None


def _check_all(signature: dict, structure: dict) -> str | None:
    for check in (_check_sheets, _check_headers, _check_anchors, _check_row_prefix, _check_probes):
        failure = check(signature, structure)
        if failure:
            return failure
    return None


@dataclass(frozen=True, slots=True)
class Identification:
    """Outcome of identify(): the role and, for failures, every candidate's reason."""

    role: str | None
    failures: dict[str, str] = field(default_factory=dict)


def identify(
    path: str | Path,
    roles: dict[str, dict],
    *,
    expected: str | None = None,
) -> Identification:
    """Identify a workbook by structure.

    expected: when given, only that role is validated and failures are fatal
    (used by strict gates like --ean-pool).
    """
    structure = workbook_structure(path)
    candidates = [expected] if expected else list(roles)
    failures: dict[str, str] = {}
    for role in candidates:
        signature = roles[role]
        failure = _check_all(signature, structure)
        if failure:
            failures[role] = failure
    if expected:
        if failures:
            raise TemplateMismatchError(
                f"{path} 不符合角色 {expected!r}: {failures[expected]}"
            )
        return Identification(expected, {})
    survivors = [role for role in candidates if role not in failures]
    if len(survivors) == 1:
        return Identification(survivors[0], {})
    if not survivors:
        details = "; ".join(f"{role}: {reason}" for role, reason in failures.items())
        raise TemplateMismatchError(f"{path} 无法识别为任何已知角色 ({details})")
    raise TemplateMismatchError(
        f"{path} 识别结果有歧义，同时匹配 {sorted(survivors)}；"
        "请补充更严格的签名或显式指定角色"
    )


def identify_directory(directory: str | Path, roles: dict[str, dict]) -> dict[Path, str]:
    """Identify every Excel file in a directory (non-recursive).

    Temp artifacts (name contains ".tmp.") are skipped: a leftover recalc
    temp must never masquerade as a real result.  Files that are not Excel
    workbooks at all (docx zips, corrupt files) are skipped with a warning;
    only real workbooks of unknown role fail closed.
    """
    result: dict[Path, str] = {}
    for path in sorted(Path(directory).iterdir()):
        if not path.is_file() or ".tmp." in path.name:
            continue
        with path.open("rb") as handle:
            magic = handle.read(8)
        if magic[:2] != b"PK" and magic != OLE_MAGIC:
            continue
        try:
            result[path] = identify(path, roles).role
        except NotAWorkbookError as exc:
            print(f"跳过非 Excel 文件: {path.name}（{exc}）", file=sys.stderr)
    return result


def load_roles(path: str | Path) -> dict[str, dict]:
    return load_json(path)
