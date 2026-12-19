from __future__ import annotations

import os
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

ET.register_namespace("", _MAIN_NS)
ET.register_namespace("r", _REL_NS)


def _normalize_target(target: str) -> str:
    cleaned = target.lstrip("/")
    if not cleaned.startswith("xl/"):
        cleaned = f"xl/{cleaned}"
    return cleaned


def _resolve_sheet_xml_paths(zf: zipfile.ZipFile) -> dict[str, str]:
    """Map Excel worksheet names to their XML member paths inside the .xlsx archive."""
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    rid_to_target: dict[str, str] = {}
    for rel in rels_root.findall(f"{{{_PKG_REL_NS}}}Relationship"):
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            rid_to_target[rid] = _normalize_target(target)

    sheet_map: dict[str, str] = {}
    for sheet in wb_root.findall(f".//{{{_MAIN_NS}}}sheet"):
        name = sheet.attrib.get("name")
        rid = sheet.attrib.get(f"{{{_REL_NS}}}id")
        if name and rid and rid in rid_to_target:
            sheet_map[name] = rid_to_target[rid]
    return sheet_map


def inject_formula_cached_values(
    xlsx_path: Path,
    cached_by_sheet: dict[str, dict[str, int | float | str]],
) -> None:
    """Populate cached <v> elements for formula cells so Excel Protected View and data_only readers show values immediately."""
    active_sheets = {name: vals for name, vals in cached_by_sheet.items() if vals}
    if not active_sheets:
        return

    tmp_path: Path | None = None
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zin:
            sheet_paths = _resolve_sheet_xml_paths(zin)
            path_to_values: dict[str, dict[str, int | float | str]] = {}
            for sheet_name, values in active_sheets.items():
                member_path = sheet_paths.get(sheet_name)
                if member_path and member_path in zin.namelist():
                    path_to_values[member_path] = values

            if not path_to_values:
                return

            fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(xlsx_path.parent))
            os.close(fd)
            tmp_path = Path(tmp_name)

            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    data = zin.read(info.filename)
                    if info.filename in path_to_values:
                        data = _patch_sheet_xml(data, path_to_values[info.filename])
                    zout.writestr(info, data)

        os.replace(tmp_path, xlsx_path)
    except Exception:
        if tmp_path is not None:
            tmp_path.unlink(missing_ok=True)
        raise


def _patch_sheet_xml(xml_bytes: bytes, cached_values: dict[str, int | float | str]) -> bytes:
    root = ET.fromstring(xml_bytes)
    f_tag = f"{{{_MAIN_NS}}}f"
    v_tag = f"{{{_MAIN_NS}}}v"

    for cell in root.findall(f".//{{{_MAIN_NS}}}c"):
        ref = cell.attrib.get("r")
        if ref not in cached_values:
            continue
        if cell.find(f_tag) is None:
            continue

        val = cached_values[ref]
        v_el = cell.find(v_tag)
        if v_el is None:
            v_el = ET.SubElement(cell, v_tag)

        if isinstance(val, bool):
            cell.attrib["t"] = "b"
            v_el.text = "1" if val else "0"
        elif isinstance(val, str):
            cell.attrib["t"] = "str"
            v_el.text = val
        else:
            cell.attrib.pop("t", None)
            v_el.text = str(val)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)
