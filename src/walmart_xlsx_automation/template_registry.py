from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from walmart_xlsx_automation.config import load_json
from walmart_xlsx_automation.errors import TemplateMismatchError
from walmart_xlsx_automation.fingerprints import sha256_file, sheet_parts
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


@dataclass(frozen=True, slots=True)
class TemplateSpec:
    template_id: str
    filename: str
    sha256: str
    sheet: str
    first_data_row: int
    style_source_row: int
    allowed_columns: dict[str, int]
    header_row: int = 0
    xml_name_row: int = 0
    expected_cells: dict[str, Any] | None = None
    fixed_cells: dict[str, Any] | None = None

    @classmethod
    def from_dict(cls, template_id: str, data: dict[str, Any]) -> "TemplateSpec":
        return cls(template_id=template_id, **data)


class TemplateRegistry:
    def __init__(self, path: str | Path):
        raw = load_json(path)
        self.raw = raw
        self.templates = {
            key: TemplateSpec.from_dict(key, value)
            for key, value in raw.items()
            if "allowed_columns" in value
        }

    def get(self, template_id: str) -> TemplateSpec:
        try:
            return self.templates[template_id]
        except KeyError as exc:
            raise TemplateMismatchError(f"Unknown template id: {template_id}") from exc

    def validate(self, template_id: str, path: str | Path, *, strict_hash: bool = True) -> None:
        spec = self.get(template_id)
        path = Path(path)
        if strict_hash and sha256_file(path).lower() != spec.sha256.lower():
            raise TemplateMismatchError(f"Template hash mismatch: {path}")
        parts = sheet_parts(path)
        if spec.sheet not in parts:
            raise TemplateMismatchError(f"Missing registered sheet {spec.sheet!r}: {path}")
        if spec.header_row:
            rows = list(iter_sheet_rows(path, spec.sheet))
            header = rows[spec.header_row - 1]
            for field, column in spec.allowed_columns.items():
                if column > len(header):
                    raise TemplateMismatchError(
                        f"Registered column {column} for {field!r} is outside the header"
                    )
            for address, expected in (spec.expected_cells or {}).items():
                import re

                match = re.fullmatch(r"([A-Z]+)(\d+)", address.upper())
                if not match:
                    raise TemplateMismatchError(f"Invalid expected cell address: {address}")
                column = 0
                for char in match.group(1):
                    column = column * 26 + ord(char) - 64
                row_number = int(match.group(2))
                actual = rows[row_number - 1][column - 1]
                if actual != expected:
                    raise TemplateMismatchError(
                        f"Template header mismatch at {spec.sheet}!{address}: "
                        f"expected {expected!r}, received {actual!r}"
                    )
