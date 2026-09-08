from __future__ import annotations

from pathlib import Path
from typing import Any, Iterator

from walmart_xlsx_automation.errors import InputValidationError


OLE_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


def detect_excel_format(path: str | Path) -> str:
    with Path(path).open("rb") as handle:
        magic = handle.read(8)
    if magic[:2] == b"PK":
        return "xlsx"
    if magic == OLE_MAGIC:
        return "xls"
    raise InputValidationError(f"Unsupported Excel file signature: {path}")


def iter_sheet_rows(
    path: str | Path,
    sheet_name: str | None = None,
    *,
    data_only: bool = False,
) -> Iterator[tuple[Any, ...]]:
    path = Path(path)
    file_format = detect_excel_format(path)
    if file_format == "xlsx":
        import openpyxl

        with path.open("rb") as stream:
            workbook = openpyxl.load_workbook(stream, read_only=True, data_only=data_only)
            try:
                sheet = workbook[sheet_name] if sheet_name else workbook.worksheets[0]
                for row in sheet.iter_rows(values_only=True):
                    yield tuple(row)
            finally:
                workbook.close()
        return

    try:
        import xlrd
    except ImportError as exc:
        raise InputValidationError("Reading legacy .xls files requires xlrd>=2.0") from exc

    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_name(sheet_name) if sheet_name else workbook.sheet_by_index(0)
        for row_index in range(sheet.nrows):
            yield tuple(sheet.row_values(row_index))
    finally:
        workbook.release_resources()


def read_records(path: str | Path, sheet_name: str | None = None) -> list[dict[str, Any]]:
    rows = list(iter_sheet_rows(path, sheet_name))
    if not rows:
        raise InputValidationError(f"Workbook has no rows: {path}")
    header_index = next(
        (index for index, row in enumerate(rows) if any(value not in (None, "") for value in row)),
        None,
    )
    if header_index is None:
        raise InputValidationError(f"Workbook has no header row: {path}")
    headers = [str(value).strip() if value not in (None, "") else "" for value in rows[header_index]]
    records: list[dict[str, Any]] = []
    for source_row, row in enumerate(rows[header_index + 1 :], header_index + 2):
        if not any(value not in (None, "") for value in row):
            continue
        record: dict[str, Any] = {"__source_row__": source_row}
        for column_index, value in enumerate(row):
            if column_index < len(headers) and headers[column_index]:
                record[headers[column_index]] = value
        records.append(record)
    return records

