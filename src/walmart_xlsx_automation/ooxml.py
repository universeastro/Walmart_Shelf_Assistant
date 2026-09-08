from __future__ import annotations

import copy
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from walmart_xlsx_automation.errors import TemplateMismatchError
from walmart_xlsx_automation.fingerprints import NS_MAIN, sheet_parts


ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
NS = f"{{{NS_MAIN}}}"


def column_name(column: int) -> str:
    if column < 1:
        raise ValueError("Column must be positive")
    result = ""
    while column:
        column, remainder = divmod(column - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _cell_column(reference: str) -> int:
    letters = re.match(r"[A-Z]+", reference.upper())
    if not letters:
        raise ValueError(f"Invalid cell reference: {reference}")
    value = 0
    for char in letters.group(0):
        value = value * 26 + ord(char) - 64
    return value


def _set_cell_value(cell: ET.Element, value: Any) -> None:
    for child in list(cell):
        if child.tag in {f"{NS}v", f"{NS}f", f"{NS}is"}:
            cell.remove(child)
    if value is None:
        cell.attrib.pop("t", None)
        return
    if isinstance(value, bool):
        cell.set("t", "b")
        ET.SubElement(cell, f"{NS}v").text = "1" if value else "0"
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        cell.attrib.pop("t", None)
        ET.SubElement(cell, f"{NS}v").text = format(value, ".15g")
    else:
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, f"{NS}is")
        text = ET.SubElement(inline, f"{NS}t")
        rendered = str(value)
        if rendered != rendered.strip() or "\n" in rendered:
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        text.text = rendered


def _row_template(sheet_data: ET.Element, style_source_row: int) -> ET.Element:
    for row in sheet_data.findall(f"{NS}row"):
        if int(row.attrib.get("r", "0")) == style_source_row:
            return copy.deepcopy(row)
    return ET.Element(f"{NS}row", {"r": str(style_source_row)})


def _build_row(template: ET.Element, row_number: int, values: dict[int, Any]) -> ET.Element:
    row = copy.deepcopy(template)
    row.set("r", str(row_number))
    cells_by_column: dict[int, ET.Element] = {}
    for cell in row.findall(f"{NS}c"):
        column = _cell_column(cell.attrib.get("r", "A1"))
        cell.set("r", f"{column_name(column)}{row_number}")
        _set_cell_value(cell, None)
        cells_by_column[column] = cell
    for column, value in values.items():
        cell = cells_by_column.get(column)
        if cell is None:
            cell = ET.Element(f"{NS}c", {"r": f"{column_name(column)}{row_number}"})
            inserted = False
            for index, sibling in enumerate(list(row)):
                if sibling.tag == f"{NS}c" and _cell_column(sibling.attrib["r"]) > column:
                    row.insert(index, cell)
                    inserted = True
                    break
            if not inserted:
                row.append(cell)
        _set_cell_value(cell, value)
    return row


def write_template_copy(
    template_path: str | Path,
    output_path: str | Path,
    sheet_name: str,
    first_data_row: int,
    style_source_row: int,
    rows: list[dict[int, Any]],
    fixed_cells: dict[str, Any] | None = None,
) -> Path:
    template_path = Path(template_path)
    output_path = Path(output_path)
    if template_path.resolve() == output_path.resolve():
        raise TemplateMismatchError("Output path must not overwrite the template")
    if output_path.exists():
        raise TemplateMismatchError(f"Output already exists: {output_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    parts = sheet_parts(template_path)
    if sheet_name not in parts:
        raise TemplateMismatchError(f"Sheet not found: {sheet_name}")
    sheet_part = parts[sheet_name]["part"]

    with zipfile.ZipFile(template_path, "r") as source:
        root = ET.fromstring(source.read(sheet_part))
        sheet_data = root.find(f"{NS}sheetData")
        if sheet_data is None:
            raise TemplateMismatchError(f"Sheet has no sheetData: {sheet_name}")
        template = _row_template(sheet_data, style_source_row)
        for address, value in (fixed_cells or {}).items():
            match = re.fullmatch(r"([A-Z]+)(\d+)", address.upper())
            if not match:
                raise TemplateMismatchError(f"Invalid fixed cell address: {address}")
            target_row_number = int(match.group(2))
            target_column = _cell_column(address)
            target_row = next(
                (
                    item
                    for item in sheet_data.findall(f"{NS}row")
                    if int(item.attrib.get("r", "0")) == target_row_number
                ),
                None,
            )
            if target_row is None:
                target_row = ET.Element(f"{NS}row", {"r": str(target_row_number)})
                sheet_data.append(target_row)
            target_cell = next(
                (
                    item
                    for item in target_row.findall(f"{NS}c")
                    if _cell_column(item.attrib.get("r", "A1")) == target_column
                ),
                None,
            )
            if target_cell is None:
                target_cell = ET.SubElement(
                    target_row,
                    f"{NS}c",
                    {"r": f"{column_name(target_column)}{target_row_number}"},
                )
            _set_cell_value(target_cell, value)
        for existing_row in list(sheet_data.findall(f"{NS}row")):
            if int(existing_row.attrib.get("r", "0")) >= first_data_row:
                sheet_data.remove(existing_row)
        for offset, values in enumerate(rows):
            sheet_data.append(_build_row(template, first_data_row + offset, values))
        dimension = root.find(f"{NS}dimension")
        if dimension is not None:
            end_row = max(first_data_row + len(rows) - 1, first_data_row)
            old_ref = dimension.attrib.get("ref", "A1")
            end_column = re.sub(r"[^A-Z]", "", old_ref.split(":")[-1].upper()) or "A"
            dimension.set("ref", f"A1:{end_column}{end_row}")
        sheet_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

        with tempfile.NamedTemporaryFile(
            dir=output_path.parent, prefix=output_path.stem, suffix=".tmp", delete=False
        ) as temp_handle:
            temp_path = Path(temp_handle.name)
        try:
            with zipfile.ZipFile(temp_path, "w") as target:
                for info in source.infolist():
                    data = sheet_xml if info.filename == sheet_part else source.read(info.filename)
                    target.writestr(info, data)
            temp_path.replace(output_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()
    return output_path


def map_named_rows(rows: list[dict[str, Any]], allowed_columns: dict[str, int]) -> list[dict[int, Any]]:
    unknown = set().union(*(row.keys() for row in rows)) - set(allowed_columns) if rows else set()
    if unknown:
        raise TemplateMismatchError(f"Attempted write outside whitelist: {sorted(unknown)}")
    return [
        {allowed_columns[field]: value for field, value in row.items()}
        for row in rows
    ]
