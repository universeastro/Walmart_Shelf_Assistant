"""Dump structural signatures of workbooks for template identification.

Usage: py tools/extract_signatures.py <file...>  (xlsx via openpyxl, xls via xlrd)
Prints JSON per file: sheet list with states, first rows of each sheet,
header-row column counts, and column probes for 2-column EAN/SKU sheets.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

MAX_ROWS = 6
MAX_COLS = 30


def probe_rows(rows: list[tuple]) -> dict:
    header = next((r for r in rows if any(v not in (None, "") for v in r)), ())
    header_len = sum(1 for v in header if v not in (None, ""))
    sample = []
    for row in rows[1:8]:
        if not any(v not in (None, "") for v in row):
            continue
        sample.append(["" if v is None else str(v) for v in row[:MAX_COLS]])
        if len(sample) >= 4:
            break
    return {"header_cols": header_len, "data_sample_rows": sample}


def inspect(path: Path) -> dict:
    result: dict = {"file": str(path)}
    with path.open("rb") as handle:
        magic = handle.read(8)
    is_xlsx = magic[:2] == b"PK"
    if is_xlsx:
        import openpyxl

        # Pass a file handle, not a path: openpyxl 3.1.5 rejects ".xls" paths
        # by extension even when the bytes are a valid xlsx archive. The stream
        # must stay open for the whole read because read_only mode reads lazily.
        with path.open("rb") as stream:
            wb = openpyxl.load_workbook(stream, read_only=True, data_only=True)
            try:
                result["sheets"] = {ws.title: ws.sheet_state for ws in wb.worksheets}
                for ws in wb.worksheets:
                    rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
                    first_rows = [["" if v is None else str(v) for v in r[:MAX_COLS]]
                                  for r in rows[:MAX_ROWS] if any(v not in (None, "") for v in r)]
                    result.setdefault("sheets_detail", {})[ws.title] = {
                        "state": ws.sheet_state,
                        "first_rows": first_rows,
                        **probe_rows(rows),
                    }
            finally:
                wb.close()
    else:
        if magic != bytes.fromhex("D0CF11E0A1B11AE1"):
            result["sheets"] = {}
            result["error"] = f"unsupported magic {magic.hex()}"
            return result
        import xlrd

        book = xlrd.open_workbook(path, on_demand=True)
        try:
            result["sheets"] = {s.name: s.visibility for s in book.sheets()}
            for sheet in book.sheets():
                rows = [tuple(sheet.row_values(i)) for i in range(sheet.nrows)]
                first_rows = [["" if v is None else str(v) for v in r[:MAX_COLS]]
                              for r in rows[:MAX_ROWS] if any(v not in (None, "") for v in r)]
                result.setdefault("sheets_detail", {})[sheet.name] = {
                    "state": sheet.visibility,
                    "first_rows": first_rows,
                    **probe_rows(rows),
                }
        finally:
            book.release_resources()
    return result


def main() -> int:
    files = [arg for arg in sys.argv[1:] if not arg.startswith("--")]
    output = None
    if "--out" in sys.argv:
        output = Path(sys.argv[sys.argv.index("--out") + 1])
    results = [inspect(Path(arg)) for arg in files]
    if output:
        output.write_text(
            "\n".join(json.dumps(item, ensure_ascii=False) for item in results),
            encoding="utf-8",
        )
        print(f"wrote {len(results)} files to {output}")
    else:
        for item in results:
            print(json.dumps(item, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
