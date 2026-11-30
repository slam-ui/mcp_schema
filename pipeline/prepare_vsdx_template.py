#!/usr/bin/env python3
"""Make a clean editable page copy while preserving the VSDX package and masters."""
from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


VISIO_NS = "{http://schemas.microsoft.com/office/visio/2012/main}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
ET.register_namespace("", VISIO_NS[1:-1])
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")


def _part_name(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("visio/pages", target))


def prepare_clean_vsdx(source_path: Path, output_path: Path,
                       page_names: list[str] | set[str] | tuple[str, ...] | None = None) -> dict[str, Any]:
    """Clear shapes/connects only on selected pages; keep page sheets, masters and stencils."""
    source = source_path.expanduser().resolve(strict=True)
    output = output_path.expanduser().resolve()
    if source.suffix.lower() != ".vsdx" or output.suffix.lower() != ".vsdx":
        raise ValueError("Source and output must be .vsdx files")
    if source == output:
        raise ValueError("The source VSDX must remain unchanged")
    if output.exists():
        raise FileExistsError(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    requested = set(page_names) if page_names is not None else None
    temp = output.with_name(output.stem + ".tmp.vsdx")
    if temp.exists():
        raise FileExistsError(temp)
    ET.register_namespace("", VISIO_NS[1:-1])
    replacements: dict[str, bytes] = {}
    result: dict[str, Any] = {"input_vsdx": str(source), "output_vsdx": str(output),
                              "pages": [], "shapes_removed": 0, "connections_removed": 0}
    with zipfile.ZipFile(source, "r") as package:
        bad = package.testzip()
        if bad:
            raise ValueError(f"Source VSDX is corrupt at {bad}")
        page_root = ET.fromstring(package.read("visio/pages/pages.xml"))
        rel_root = ET.fromstring(package.read("visio/pages/_rels/pages.xml.rels"))
        rels = {node.get("Id", ""): node.get("Target", "") for node in rel_root}
        pages = []
        for node in page_root.iter(VISIO_NS + "Page"):
            name = node.get("NameU") or node.get("Name") or ""
            rel = node.find(VISIO_NS + "Rel")
            rid = rel.get(R_ID, "") if rel is not None else ""
            if not name or rid not in rels or not rels[rid]:
                raise ValueError(f"Missing page name or relationship for VSDX page {name!r}")
            pages.append((name, _part_name(rels[rid])))
        if requested is None:
            selected = pages
        else:
            known = {name for name, _ in pages}
            missing = sorted(requested - known)
            if missing:
                raise ValueError("Requested page(s) do not exist in template: " + ", ".join(missing))
            selected = [item for item in pages if item[0] in requested]
        for name, part in selected:
            page_root_xml = ET.fromstring(package.read(part))
            shapes = page_root_xml.find(VISIO_NS + "Shapes")
            connects = page_root_xml.find(VISIO_NS + "Connects")
            shape_count = sum(1 for node in shapes.iter() if node.tag == VISIO_NS + "Shape") if shapes is not None else 0
            connect_count = sum(1 for node in connects.iter() if node.tag == VISIO_NS + "Connect") if connects is not None else 0
            if shapes is not None:
                shapes.clear()
            if connects is not None:
                connects.clear()
            replacements[part] = ET.tostring(page_root_xml, encoding="utf-8", xml_declaration=True)
            result["pages"].append({"name": name, "part": part,
                                    "shapes_removed": shape_count,
                                    "connections_removed": connect_count})
            result["shapes_removed"] += shape_count
            result["connections_removed"] += connect_count
        with zipfile.ZipFile(temp, "w") as cleaned:
            cleaned.comment = package.comment
            for info in package.infolist():
                payload = replacements[info.filename] if info.filename in replacements else package.read(info.filename)
                cleaned.writestr(info, payload)
    try:
        with zipfile.ZipFile(temp, "r") as check:
            bad = check.testzip()
            if bad:
                raise ValueError(f"Cleaned VSDX is corrupt at {bad}")
            # Verify that masters, document stencil, pages and their relationships survived.
            names = set(check.namelist())
            required = {"visio/pages/pages.xml", "visio/pages/_rels/pages.xml.rels", "visio/masters/masters.xml"}
            missing = sorted(required - names)
            if missing:
                raise ValueError("Cleaned VSDX lost required package parts: " + ", ".join(missing))
        temp.replace(output)
    except Exception:
        temp.unlink(missing_ok=True)
        raise
    return result
