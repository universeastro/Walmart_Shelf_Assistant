from __future__ import annotations

import sqlite3
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from walmart_xlsx_automation.errors import WorkflowBlockedError
from walmart_xlsx_automation.fingerprints import sheet_parts
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = f"{{{NS_MAIN}}}"
ET.register_namespace("", NS_MAIN)


def load_ean_pool(path: str | Path, sheet_name: str = "WAL_EAN") -> list[tuple[str, str]]:
    result: list[tuple[str, str]] = []
    seen_eans: set[str] = set()
    assigned_skus: dict[str, str] = {}
    for index, row in enumerate(iter_sheet_rows(path, sheet_name), 1):
        if index == 1 or not row or row[0] in (None, ""):
            continue
        ean = str(row[0]).strip()
        sku = str(row[1]).strip() if len(row) > 1 and row[1] not in (None, "") else ""
        if not is_valid_ean13(ean):
            raise WorkflowBlockedError(f"Invalid EAN-13 at {sheet_name}!A{index}: {ean}")
        if ean in seen_eans:
            raise WorkflowBlockedError(f"Duplicate EAN in pool at {sheet_name}!A{index}: {ean}")
        if sku and sku in assigned_skus and assigned_skus[sku] != ean:
            raise WorkflowBlockedError(
                f"SKU {sku} is assigned to multiple EANs: {assigned_skus[sku]}, {ean}"
            )
        seen_eans.add(ean)
        if sku:
            assigned_skus[sku] = ean
        result.append((ean, sku))
    return result


def is_valid_ean13(value: str) -> bool:
    if len(value) != 13 or not value.isdigit():
        return False
    checksum = sum(int(value[index]) * (1 if index % 2 == 0 else 3) for index in range(12))
    return (10 - checksum % 10) % 10 == int(value[-1])


def _column_number(reference: str) -> int:
    letters = "".join(character for character in reference if character.isalpha())
    value = 0
    for character in letters.upper():
        value = value * 26 + ord(character) - 64
    return value


def _shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    return ["".join(node.itertext()) for node in root.findall(f"{NS}si")]


def _cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    value = cell.find(f"{NS}v")
    if value is None:
        inline = cell.find(f"{NS}is")
        return "".join(inline.itertext()) if inline is not None else ""
    raw = value.text or ""
    if cell.attrib.get("t") == "s":
        return shared_strings[int(raw)]
    return raw


def _set_inline_text(cell: ET.Element, value: str) -> None:
    for child in list(cell):
        if child.tag in {f"{NS}v", f"{NS}f", f"{NS}is"}:
            cell.remove(child)
    cell.set("t", "inlineStr")
    inline = ET.SubElement(cell, f"{NS}is")
    text = ET.SubElement(inline, f"{NS}t")
    text.text = value


def mark_ean_pool_copy(
    source_path: str | Path,
    output_path: str | Path,
    allocations: list[tuple[str, str]],
    *,
    sheet_name: str = "WAL_EAN",
    used_style_id: int = 5,
) -> Path:
    """Copy an EAN pool and mark allocated EAN cells without touching the source."""
    source_path = Path(source_path)
    output_path = Path(output_path)
    if source_path.resolve() == output_path.resolve():
        raise WorkflowBlockedError("EAN output must not overwrite the source pool")
    if output_path.exists():
        raise WorkflowBlockedError(f"EAN output already exists: {output_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    sheet_info = sheet_parts(source_path).get(sheet_name)
    if sheet_info is None:
        raise WorkflowBlockedError(f"EAN sheet not found: {sheet_name}")
    sheet_part = sheet_info["part"]
    expected = {str(ean).strip(): str(sku).strip() for ean, sku in allocations}
    if len(expected) != len(allocations):
        raise WorkflowBlockedError("EAN allocations contain duplicate EAN values")
    if len({sku for _, sku in allocations}) != len(allocations):
        raise WorkflowBlockedError("EAN allocations contain duplicate SKU values")

    with zipfile.ZipFile(source_path, "r") as source:
        shared_strings = _shared_strings(source)
        root = ET.fromstring(source.read(sheet_part))
        sheet_data = root.find(f"{NS}sheetData")
        if sheet_data is None:
            raise WorkflowBlockedError(f"EAN sheet has no data: {sheet_name}")
        found: set[str] = set()
        for row in sheet_data.findall(f"{NS}row"):
            cells = {
                _column_number(cell.attrib.get("r", "")): cell
                for cell in row.findall(f"{NS}c")
            }
            ean_cell = cells.get(1)
            if ean_cell is None:
                continue
            ean = _cell_text(ean_cell, shared_strings).strip()
            if ean not in expected:
                continue
            sku_cell = cells.get(2)
            if sku_cell is None:
                sku_cell = ET.SubElement(row, f"{NS}c", {"r": f"B{row.attrib['r']}"})
            existing_sku = _cell_text(sku_cell, shared_strings).strip()
            if existing_sku and existing_sku != expected[ean]:
                raise WorkflowBlockedError(f"EAN {ean} is already assigned to {existing_sku}")
            _set_inline_text(sku_cell, expected[ean])
            ean_cell.set("s", str(used_style_id))
            found.add(ean)
        missing = set(expected) - found
        if missing:
            raise WorkflowBlockedError(f"EANs were not found in pool: {sorted(missing)}")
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


def mark_ean_pool_source(
    source_path: str | Path,
    allocations: list[tuple[str, str]],
    *,
    sheet_name: str = "WAL_EAN",
    used_style_id: int = 5,
) -> Path:
    """Persist allocations in the source pool so later jobs skip used EANs."""
    source_path = Path(source_path)
    temporary_path = source_path.with_name(f".{source_path.stem}.allocation.tmp.xlsx")
    if temporary_path.exists():
        temporary_path.unlink()
    try:
        mark_ean_pool_copy(
            source_path,
            temporary_path,
            allocations,
            sheet_name=sheet_name,
            used_style_id=used_style_id,
        )
        temporary_path.replace(source_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()
    return source_path


class EanRegistry:
    def __init__(self, database_path: str | Path):
        self.path = Path(database_path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.connection = sqlite3.connect(self.path)
        self.connection.execute("PRAGMA journal_mode=WAL")
        self.connection.execute(
            """
            CREATE TABLE IF NOT EXISTS ean_pool (
                ean TEXT PRIMARY KEY,
                sku TEXT UNIQUE,
                assigned_at TEXT,
                task_id TEXT
            )
            """
        )
        self.connection.commit()

    def close(self) -> None:
        self.connection.close()

    def seed(self, entries: list[tuple[str, str]]) -> None:
        with self.connection:
            for ean, sku in entries:
                ean = str(ean).strip()
                sku = str(sku).strip()
                existing_ean = self.connection.execute(
                    "SELECT sku FROM ean_pool WHERE ean = ?", (ean,)
                ).fetchone()
                if existing_ean is not None:
                    existing_sku = existing_ean[0] or ""
                    if existing_sku != sku:
                        raise WorkflowBlockedError(
                            f"EAN {ean} is assigned to both {existing_sku} and {sku}"
                        )
                    continue
                if sku:
                    existing_sku = self.connection.execute(
                        "SELECT ean FROM ean_pool WHERE sku = ?", (sku,)
                    ).fetchone()
                    if existing_sku is not None and str(existing_sku[0]) != ean:
                        raise WorkflowBlockedError(
                            f"SKU {sku} is assigned to multiple EANs: {existing_sku[0]}, {ean}"
                        )
                self.connection.execute(
                    "INSERT INTO ean_pool(ean, sku) VALUES (?, NULLIF(?, ''))",
                    (ean, sku),
                )

    def allocate(self, sku: str, task_id: str) -> str:
        self.connection.execute("BEGIN IMMEDIATE")
        try:
            existing = self.connection.execute(
                "SELECT ean FROM ean_pool WHERE sku = ?", (sku,)
            ).fetchone()
            if existing:
                self.connection.commit()
                return str(existing[0])
            available = self.connection.execute(
                "SELECT ean FROM ean_pool WHERE sku IS NULL OR sku = '' ORDER BY rowid LIMIT 1"
            ).fetchone()
            if not available:
                raise WorkflowBlockedError("EAN pool is exhausted")
            ean = str(available[0])
            self.connection.execute(
                "UPDATE ean_pool SET sku=?, assigned_at=CURRENT_TIMESTAMP, task_id=? WHERE ean=?",
                (sku, task_id, ean),
            )
            self.connection.commit()
            return ean
        except Exception:
            self.connection.rollback()
            raise

