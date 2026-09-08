from __future__ import annotations

from pathlib import Path
from typing import Any

from walmart_xlsx_automation.errors import TemplateMismatchError
from walmart_xlsx_automation.fingerprints import protected_part_hash
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows
from walmart_xlsx_automation.template_registry import TemplateSpec


FORMULA_ERRORS = {
    "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A",
    "#NUM!", "#NULL!", "#SPILL!", "#CALC!",
}


def assert_protected_parts_unchanged(
    template_path: str | Path, output_path: str | Path, writable_sheet: str
) -> None:
    before = protected_part_hash(template_path, {writable_sheet})
    after = protected_part_hash(output_path, {writable_sheet})
    if before != after:
        raise TemplateMismatchError("A protected OOXML part changed outside the writable sheet")


def read_back_rows(path: str | Path, spec: TemplateSpec, count: int) -> list[dict[str, Any]]:
    rows = list(iter_sheet_rows(path, spec.sheet, data_only=False))
    result: list[dict[str, Any]] = []
    for offset in range(count):
        row_number = spec.first_data_row + offset
        if row_number > len(rows):
            raise TemplateMismatchError(f"Missing output row {row_number} in {spec.sheet}")
        raw = rows[row_number - 1]
        result.append({
            field: raw[column - 1] if column <= len(raw) else None
            for field, column in spec.allowed_columns.items()
        })
    return result


def assert_rows_equal(expected: list[dict[str, Any]], actual: list[dict[str, Any]]) -> None:
    if len(expected) != len(actual):
        raise TemplateMismatchError(
            f"Row count mismatch: expected {len(expected)}, received {len(actual)}"
        )
    for index, (expected_row, actual_row) in enumerate(zip(expected, actual), 1):
        for field, expected_value in expected_row.items():
            actual_value = actual_row.get(field)
            if isinstance(expected_value, float) and isinstance(actual_value, (float, int)):
                if abs(expected_value - float(actual_value)) <= 1e-9:
                    continue
            if expected_value != actual_value:
                raise TemplateMismatchError(
                    f"Read-back mismatch at output row {index}, field {field!r}: "
                    f"{expected_value!r} != {actual_value!r}"
                )


def scan_formula_errors(path: str | Path) -> list[str]:
    import openpyxl

    errors: list[str] = []
    with Path(path).open("rb") as stream:
        workbook = openpyxl.load_workbook(stream, read_only=True, data_only=False)
        try:
            for sheet in workbook.worksheets:
                for row in sheet.iter_rows():
                    for cell in row:
                        value = cell.value
                        if isinstance(value, str) and any(token in value for token in FORMULA_ERRORS):
                            errors.append(f"{sheet.title}!{cell.coordinate}: {value}")
        finally:
            workbook.close()
    return errors

