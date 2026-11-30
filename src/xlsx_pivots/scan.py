"""List pivot tables in an xlsx, with name, location and source range."""
from __future__ import annotations

import os
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass(frozen=True)
class Finding:
    sheet: str
    name: str
    location: str
    source: str
    cache_id: str
    data_fields: tuple[str, ...]

    def line(self) -> str:
        fields = ", ".join(self.data_fields) if self.data_fields else "(no data fields)"
        src = self.source or "(no source)"
        return f"{self.sheet} {self.name} {self.location}: source {src}: {fields}"


def _rels(zf: zipfile.ZipFile, rels_path: str, base: str) -> dict[str, tuple[str, str]]:
    try:
        data = zf.read(rels_path)
    except KeyError:
        return {}
    out: dict[str, tuple[str, str]] = {}
    root = ET.fromstring(data)
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id") or rel.attrib.get("id") or ""
        target = rel.attrib.get("Target") or ""
        typ = rel.attrib.get("Type") or ""
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = os.path.normpath(str(Path(base) / target))
        out[rid] = (path, typ)
    return out


def _sheet_targets(zf: zipfile.ZipFile) -> dict[str, str]:
    rels = _rels(zf, "xl/_rels/workbook.xml.rels", "xl")
    out: dict[str, str] = {}
    for rid, (path, typ) in rels.items():
        if "worksheet" in typ or path.startswith("xl/worksheets/"):
            out[rid] = path
    return out


def _cache_map(zf: zipfile.ZipFile) -> dict[str, str]:
    """cacheId -> pivotCacheDefinition path."""
    rels = _rels(zf, "xl/_rels/workbook.xml.rels", "xl")
    rid_to_path = {}
    for rid, (path, typ) in rels.items():
        if "pivotCacheDefinition" in typ or "pivotCache" in path:
            rid_to_path[rid] = path
    out: dict[str, str] = {}
    try:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
    except KeyError:
        return out
    r_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    for el in wb.iter():
        if _local(el.tag) != "pivotCache":
            continue
        cid = el.attrib.get("cacheId") or ""
        rid = el.attrib.get(r_id) or el.attrib.get("id") or ""
        if cid and rid in rid_to_path:
            out[cid] = rid_to_path[rid]
    return out


def _source(zf: zipfile.ZipFile, cache_path: str | None, names: set[str]) -> str:
    if not cache_path or cache_path not in names:
        return ""
    root = ET.fromstring(zf.read(cache_path))
    for el in root.iter():
        if _local(el.tag) != "worksheetSource":
            continue
        sheet = el.attrib.get("sheet") or ""
        ref = el.attrib.get("ref") or el.attrib.get("name") or ""
        if sheet and ref:
            return f"{sheet}!{ref}"
        return ref or sheet
    for el in root.iter():
        if _local(el.tag) == "cacheSource":
            typ = el.attrib.get("type") or ""
            if typ and typ != "worksheet":
                return typ
    return ""


def _pivot_paths(zf: zipfile.ZipFile, sheet_path: str) -> list[str]:
    rels_path = str(Path(sheet_path).parent / "_rels" / (Path(sheet_path).name + ".rels"))
    rels = _rels(zf, rels_path, str(Path(sheet_path).parent))
    out: list[str] = []
    for path, typ in rels.values():
        if "pivotTable" in typ or "pivotTables/pivotTable" in path.replace("\\", "/"):
            out.append(path)
    return out


def _parse_pivot(data: bytes) -> tuple[str, str, str, tuple[str, ...]]:
    root = ET.fromstring(data)
    name = root.attrib.get("name") or ""
    cache_id = root.attrib.get("cacheId") or ""
    location = ""
    fields: list[str] = []
    for el in root.iter():
        loc = _local(el.tag)
        if loc == "location" and not location:
            location = el.attrib.get("ref") or ""
        elif loc == "dataField":
            fields.append(el.attrib.get("name") or el.attrib.get("fld") or "")
    return name, location, cache_id, tuple(fields)


def scan(path: Path) -> list[Finding]:
    path = Path(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"{path}: not a zip/xlsx file")
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "EncryptedPackage" in names:
            raise ValueError(f"{path}: encrypted workbooks are refused")
        if "xl/workbook.xml" not in names:
            raise ValueError(f"{path}: no xl/workbook.xml")
        rels = _sheet_targets(zf)
        caches = _cache_map(zf)
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: list[tuple[str, str]] = []
        for el in wb.iter():
            if _local(el.tag) == "sheet":
                name = el.attrib.get("name") or ""
                rid = (
                    el.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    or el.attrib.get("id")
                    or ""
                )
                sheets.append((name, rels.get(rid, "")))
        findings: list[Finding] = []
        for sheet, target in sheets:
            if not target:
                continue
            for pivot_path in _pivot_paths(zf, target):
                if pivot_path not in names:
                    continue
                name, location, cache_id, fields = _parse_pivot(zf.read(pivot_path))
                source = _source(zf, caches.get(cache_id), names)
                findings.append(Finding(sheet, name, location, source, cache_id, fields))
        return findings
