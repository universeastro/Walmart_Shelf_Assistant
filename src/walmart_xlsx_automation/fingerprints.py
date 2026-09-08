from __future__ import annotations

import hashlib
import json
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sheet_parts(path: str | Path) -> dict[str, dict[str, str]]:
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relations = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in relations.findall(f"{{{NS_PKG_REL}}}Relationship")
        }
        result: dict[str, dict[str, str]] = {}
        sheets = workbook.find(f"{{{NS_MAIN}}}sheets")
        if sheets is None:
            return result
        for sheet in sheets:
            rel_id = sheet.attrib[f"{{{NS_REL}}}id"]
            target = targets[rel_id].replace("\\", "/")
            if target.startswith("/"):
                part = target.lstrip("/")
            elif target.startswith("xl/"):
                part = target
            else:
                part = f"xl/{target}"
            result[sheet.attrib["name"]] = {
                "part": part,
                "state": sheet.attrib.get("state", "visible"),
                "sheet_id": sheet.attrib["sheetId"],
            }
        return result


def protected_part_hash(path: str | Path, writable_sheets: set[str] | None = None) -> str:
    writable_sheets = writable_sheets or set()
    excluded = {info["part"] for name, info in sheet_parts(path).items() if name in writable_sheets}
    entries: list[tuple[str, str]] = []
    with zipfile.ZipFile(path) as archive:
        for name in sorted(archive.namelist()):
            if name in excluded:
                continue
            entries.append((name, _sha256_bytes(archive.read(name))))
    encoded = json.dumps(entries, separators=(",", ":"), ensure_ascii=True).encode("ascii")
    return _sha256_bytes(encoded)


def workbook_fingerprint(path: str | Path, writable_sheets: set[str] | None = None) -> dict:
    return {
        "file_sha256": sha256_file(path),
        "sheets": sheet_parts(path),
        "protected_part_hash": protected_part_hash(path, writable_sheets),
    }
