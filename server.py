"""Local MCP for applying LaFree's reusable Visio scheme style.

The server controls only a DispatchEx Visio instance that it creates. It opens
documents read-only when inspecting and writes transformations to a new VSDX.
All file inputs and outputs are restricted to the configured local workspace.
"""
from __future__ import annotations

import json
import hashlib
import heapq
import bisect
import math
import os
import posixpath
import re
import shutil
import threading
import textwrap
import uuid
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client
from mcp.server.fastmcp import FastMCP


ROOT = Path(os.environ.get(
    "VISIO_SCHEME_ALLOWED_ROOT",
    str(Path.home() / "Desktop" / "работа"),
)).expanduser().resolve()
DEFAULT_TEMPLATE = Path(__file__).resolve().parent / "assets" / "scheme_style.vssx"
DEFAULT_CISCO_STENCIL = Path(__file__).resolve().parent / "assets" / "CiscoNetworkShapes_M.vssx"
RED_MASTER = "Master.101"
GREEN_MASTER = "Master.107"
INTERFACE_MASTER = "Master.104"
EMBEDDED_WIRE_MASTER_NAMES = {RED_MASTER: "UserWire_Red101", GREEN_MASTER: "UserWire_Green107"}
VIS_OPEN_RO = 2
VIS_OPEN_HIDDEN = 64
VIS_SECTION_CONNECTION_PTS = 7
VIS_SECTION_USER = 242
VSDX_NS = "http://schemas.microsoft.com/office/visio/2012/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_COM_LOCK = threading.RLock()

mcp = FastMCP("visio-scheme-style")


def _path(value: str | Path, *, extensions: tuple[str, ...] | None = None,
          must_exist: bool = True) -> Path:
    p = Path(value).expanduser().resolve()
    if p != ROOT and ROOT not in p.parents:
        raise ValueError(f"Path is outside the allowed workspace root: {p}")
    if extensions and p.suffix.lower() not in extensions:
        raise ValueError(f"Expected one of {extensions}, got {p.suffix}")
    if must_exist and not p.is_file():
        raise FileNotFoundError(p)
    return p


def _start_visio() -> Any:
    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("Visio.Application")
    app.Visible = False
    app.AlertResponse = 7
    return app


def _open(app: Any, path: Path, *, read_only: bool) -> Any:
    flags = VIS_OPEN_HIDDEN | (VIS_OPEN_RO if read_only else 0)
    return app.Documents.OpenEx(str(path), flags)


def _close(doc: Any) -> None:
    try:
        if doc is not None:
            doc.Close()
    except Exception:
        pass


def _quit(app: Any) -> None:
    try:
        if app is not None:
            app.Quit()
    except Exception:
        pass
    try:
        pythoncom.CoUninitialize()
    except Exception:
        pass


def _collection_shapes(collection: Any):
    for i in range(1, int(collection.Count) + 1):
        shape = collection.Item(i)
        yield shape
        try:
            if int(shape.Shapes.Count):
                yield from _collection_shapes(shape.Shapes)
        except Exception:
            continue


def _find_shape(page: Any, shape_id: int) -> Any:
    for shape in _collection_shapes(page.Shapes):
        try:
            if int(shape.ID) == int(shape_id):
                return shape
        except Exception:
            continue
    raise KeyError(f"Visio shape ID {shape_id} was not found on page {page.NameU}")


def _native_scene_tag(shape: Any, scene_id: str) -> None:
    try:
        shape.CellsU("User.NativeSceneID").FormulaU = '"' + scene_id.replace('"', '""') + '"'
    except Exception:
        shape.AddNamedRow(VIS_SECTION_USER, "NativeSceneID", 0)
        shape.CellsU("User.NativeSceneID").FormulaU = '"' + scene_id.replace('"', '""') + '"'


def _set_rgb(shape: Any, cell: str, rgb: list[int] | tuple[int, int, int]) -> None:
    r, g, b = (max(0, min(255, int(x))) for x in rgb)
    shape.CellsU(cell).FormulaU = f"RGB({r},{g},{b})"


def _connections(shape: Any) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    for name in ("X1", "X2", "X3", "X4", "X5", "X6"):
        try:
            suffix = name[1:]
            x = float(shape.CellsU(f"Connections.{name}").ResultIU)
            y = float(shape.CellsU(f"Connections.Y{suffix}").ResultIU)
            result.append({"anchor": f"Connections.{name}", "x_local_in": x, "y_local_in": y})
        except Exception:
            continue
    return result


def _master_info(master: Any) -> dict[str, Any]:
    info: dict[str, Any] = {"name": str(master.NameU), "id": int(master.ID)}
    try:
        shape = master.Shapes.Item(1)
        info.update({
            "shape_count": int(master.Shapes.Count),
            "one_d": bool(shape.OneD),
            "width_in": float(shape.CellsU("Width").ResultIU),
            "height_in": float(shape.CellsU("Height").ResultIU),
            "sample_text": str(shape.Text),
            "line_color_formula": str(shape.CellsU("LineColor").FormulaU),
            "line_pattern_formula": str(shape.CellsU("LinePattern").FormulaU),
            "line_weight_in": float(shape.CellsU("LineWeight").ResultIU),
            "connection_points": _connections(shape),
        })
    except Exception as exc:
        info["inspection_note"] = str(exc)
    return info


def _master_signature(master: Any) -> dict[str, Any]:
    shape = master.Shapes.Item(1)
    return {
        "shape_count": int(master.Shapes.Count),
        "one_d": bool(shape.OneD),
        "width_in": round(float(shape.CellsU("Width").ResultIU), 7),
        "height_in": round(float(shape.CellsU("Height").ResultIU), 7),
        "text": str(shape.Text),
        "line_color_formula": str(shape.CellsU("LineColor").FormulaU),
        "line_pattern_formula": str(shape.CellsU("LinePattern").FormulaU),
        "line_weight_in": round(float(shape.CellsU("LineWeight").ResultIU), 7),
        "connection_points": [{"x": round(p["x_local_in"], 7), "y": round(p["y_local_in"], 7)}
                              for p in _connections(shape)],
    }


def _same_signature(a: dict[str, Any], b: dict[str, Any]) -> bool:
    return a == b


def _unwrap_manifest(data: Any) -> dict[str, Any]:
    value = data
    for _ in range(5):
        if isinstance(value, dict) and "objects" in value:
            return value
        if isinstance(value, dict) and "structuredContent" in value:
            value = value["structuredContent"]
            continue
        if isinstance(value, dict) and "result" in value:
            value = value["result"]
        else:
            break
    raise ValueError("Manifest JSON must contain an objects array (for example, get_shape_manifest output).")


def _xml_signature(element: ET.Element) -> tuple[Any, ...]:
    attributes: list[tuple[str, str]] = []
    for key, value in element.attrib.items():
        if key == "U":
            continue
        if key == "V":
            try:
                value = str(round(float(value), 8))
            except ValueError:
                pass
        attributes.append((key, value))
    return (element.tag.rsplit("}", 1)[-1], tuple(sorted(attributes)),
            (element.text or "").strip(), tuple(_xml_signature(child) for child in list(element)))


def _page_geometry_signatures(vsdx_path: Path, page_name: str,
                              shape_ids: set[int]) -> dict[int, tuple[Any, ...] | None]:
    """Read editable Visio geometry rows for selected shapes on a named page."""
    wanted = {str(value) for value in shape_ids}
    result: dict[int, tuple[Any, ...] | None] = {}
    with zipfile.ZipFile(vsdx_path) as package:
        pages_root = ET.fromstring(package.read("visio/pages/pages.xml"))
        rels_root = ET.fromstring(package.read("visio/pages/_rels/pages.xml.rels"))
        rel_targets = {rel.attrib.get("Id"): rel.attrib.get("Target")
                       for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")}
        page_member = None
        pages = pages_root.findall(f".//{{{VSDX_NS}}}Page")
        relations = rels_root.findall(f"{{{REL_NS}}}Relationship")
        for index, page in enumerate(pages):
            if page.attrib.get("NameU") == page_name or page.attrib.get("Name") == page_name:
                target = rel_targets.get(page.attrib.get(f"{{{OFFICE_REL_NS}}}id"))
                if not target:
                    target = rel_targets.get(f"rId{index + 1}")
                if not target and index < len(relations):
                    target = relations[index].attrib.get("Target")
                if target:
                    page_member = posixpath.normpath(posixpath.join("visio/pages", target)).lstrip("/")
                    break
        if not page_member or page_member not in package.namelist():
            raise ValueError(f"Could not locate page XML for {page_name!r} in {vsdx_path}.")
        root = ET.fromstring(package.read(page_member))
        for shape in root.iter(f"{{{VSDX_NS}}}Shape"):
            shape_id = shape.attrib.get("ID")
            if shape_id not in wanted:
                continue
            geometry = [section for section in list(shape)
                        if section.tag == f"{{{VSDX_NS}}}Section" and section.attrib.get("N") == "Geometry"]
            result[int(shape_id)] = tuple(_xml_signature(section) for section in geometry) if geometry else None
    return result


def _page_xml_member(package: zipfile.ZipFile, page_name: str) -> str:
    pages_root = ET.fromstring(package.read("visio/pages/pages.xml"))
    rels_root = ET.fromstring(package.read("visio/pages/_rels/pages.xml.rels"))
    rel_targets = {rel.attrib.get("Id"): rel.attrib.get("Target")
                   for rel in rels_root.findall(f"{{{REL_NS}}}Relationship")}
    pages = pages_root.findall(f".//{{{VSDX_NS}}}Page")
    relations = rels_root.findall(f"{{{REL_NS}}}Relationship")
    for index, page in enumerate(pages):
        if page.attrib.get("NameU") != page_name and page.attrib.get("Name") != page_name:
            continue
        target = rel_targets.get(page.attrib.get(f"{{{OFFICE_REL_NS}}}id"))
        if not target:
            target = rel_targets.get(f"rId{index + 1}")
        if not target and index < len(relations):
            target = relations[index].attrib.get("Target")
        if target:
            member = posixpath.normpath(posixpath.join("visio/pages", target)).lstrip("/")
            if member in package.namelist():
                return member
    raise ValueError(f"Could not locate page XML for {page_name!r}.")


def _shape_cell_values(shape: ET.Element) -> dict[str, float]:
    result: dict[str, float] = {}
    for cell in shape.findall(f"{{{VSDX_NS}}}Cell"):
        name, value = cell.attrib.get("N"), cell.attrib.get("V")
        if not name or value is None:
            continue
        try:
            result[name] = float(value)
        except ValueError:
            continue
    return result


def _shape_scene_id(shape: ET.Element) -> str | None:
    for section in shape.findall(f"{{{VSDX_NS}}}Section"):
        if section.attrib.get("N") != "User":
            continue
        for row in section.findall(f"{{{VSDX_NS}}}Row"):
            if row.attrib.get("N") not in ("SceneID", "NativeSceneID"):
                continue
            for cell in row.findall(f"{{{VSDX_NS}}}Cell"):
                if cell.attrib.get("N") in ("Value", "NativeSceneID"):
                    return cell.attrib.get("V") or cell.attrib.get("F", "").strip('"')
    return None


def _page_shapes_by_scene_id(page_root: ET.Element) -> dict[str, ET.Element]:
    result: dict[str, ET.Element] = {}
    for shape in page_root.iter(f"{{{VSDX_NS}}}Shape"):
        scene_id = _shape_scene_id(shape)
        if scene_id:
            result[scene_id] = shape
        name = shape.attrib.get("NameU")
        if name:
            result.setdefault(name, shape)
    return result


def _write_native_wire_route_page_points(shape: ET.Element,
                                         page_points: list[list[float]] | list[tuple[float, float]]) -> int:
    cells = _shape_cell_values(shape)
    required = ("PinX", "PinY", "LocPinX", "LocPinY", "BeginX", "BeginY", "EndX", "EndY")
    if any(name not in cells for name in required):
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} lacks route transform cells.")
    points = [(float(point[0]), float(point[1])) for point in page_points]
    if len(points) < 2:
        raise ValueError("An explicit native connector route requires at least two points.")
    points[0] = (cells["BeginX"], cells["BeginY"])
    points[-1] = (cells["EndX"], cells["EndY"])
    compact: list[tuple[float, float]] = []
    for point in points:
        if not compact or math.dist(point, compact[-1]) > 1e-7:
            compact.append(point)
    if len(compact) < 2:
        raise ValueError("The explicit native connector route collapsed to one point.")
    angle = cells.get("Angle", 0.0)
    cosine, sine = math.cos(angle), math.sin(angle)
    local_points: list[tuple[float, float]] = []
    for x, y in compact:
        dx, dy = x - cells["PinX"], y - cells["PinY"]
        local_points.append((cosine * dx + sine * dy + cells["LocPinX"],
                             -sine * dx + cosine * dy + cells["LocPinY"]))
    sections = [child for child in list(shape)
                if child.tag == f"{{{VSDX_NS}}}Section" and child.attrib.get("N") == "Geometry"]
    if len(sections) != 1:
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} has no unique Geometry section.")
    section = sections[0]
    for row in list(section):
        if row.tag == f"{{{VSDX_NS}}}Row":
            section.remove(row)
    for index, (x, y) in enumerate(local_points, 1):
        row = ET.SubElement(section, f"{{{VSDX_NS}}}Row",
                            {"T": "MoveTo" if index == 1 else "LineTo", "IX": str(index)})
        ET.SubElement(row, f"{{{VSDX_NS}}}Cell", {"N": "X", "V": format(x, ".12g"), "U": "IN"})
        ET.SubElement(row, f"{{{VSDX_NS}}}Cell", {"N": "Y", "V": format(y, ".12g"), "U": "IN"})
    return len(local_points)


def _set_xml_user_cell(shape: ET.Element, name: str, value: str) -> None:
    """Persist a User-defined ShapeSheet value directly into a VSDX shape."""
    section = next((child for child in list(shape)
                    if child.tag == f"{{{VSDX_NS}}}Section" and child.attrib.get("N") == "User"), None)
    if section is None:
        section = ET.SubElement(shape, f"{{{VSDX_NS}}}Section", {"N": "User"})
    row = next((child for child in list(section)
                if child.tag == f"{{{VSDX_NS}}}Row" and child.attrib.get("N") == name), None)
    if row is None:
        row = ET.SubElement(section, f"{{{VSDX_NS}}}Row", {"N": name})
    cell = next((child for child in list(row)
                 if child.tag == f"{{{VSDX_NS}}}Cell" and child.attrib.get("N") == "Value"), None)
    if cell is None:
        cell = ET.SubElement(row, f"{{{VSDX_NS}}}Cell", {"N": "Value"})
    cell.attrib.pop("F", None)
    cell.set("V", str(value))


def _route_endpoint_stub(point: tuple[float, float], port: dict[str, Any],
                         distance: float = 0.08,
                         clearance: float = 0.0) -> tuple[float, float]:
    """Move a connector anchor outward from its interface label before routing."""
    side = str(port.get("side", ""))
    x, y = float(point[0]), float(point[1])
    left, bottom, right, top = _rotated_bbox_page(
        float(port["center_x_page_in"]), float(port["center_y_page_in"]),
        float(port["width_in"]), float(port["height_in"]),
        float(port["rotation_deg"]))
    if side == "right":
        return x + max(distance, right - x + clearance + 0.01), y
    if side == "left":
        return x - max(distance, x - left + clearance + 0.01), y
    if side == "top":
        return x, y + max(distance, top - y + clearance + 0.01)
    if side == "bottom":
        return x, y - max(distance, y - bottom + clearance + 0.01)
    raise ValueError(f"Cannot route from interface with unknown side {side!r}.")


def _find_clear_endpoint_stub_path(point: tuple[float, float], port: dict[str, Any],
                                   interface_id: str,
                                   blockers: list[tuple[str, tuple[float, float, float, float]]],
                                   clearance: float,
                                   bounds: tuple[float, float, float, float] | None = None
                                   ) -> list[list[float]]:
    """Find an outward interface exit that clears neighboring tags and frames."""
    side = str(port.get("side", ""))
    left, bottom, right, top = _rotated_bbox_page(
        float(port["center_x_page_in"]), float(port["center_y_page_in"]),
        float(port["width_in"]), float(port["height_in"]), float(port["rotation_deg"]))
    cx, cy = float(port["center_x_page_in"]), float(port["center_y_page_in"])
    if side in ("left", "right"):
        edge, tangent_center = (left if side == "left" else right), cy
        tangent_limit = max(0.0, float(port["height_in"]) / 2 - 0.006)
    elif side in ("top", "bottom"):
        edge, tangent_center = (top if side == "top" else bottom), cx
        tangent_limit = max(0.0, float(port["height_in"]) / 2 - 0.006)
    else:
        raise ValueError(f"Interface {interface_id} has invalid side {side!r}.")
    if tangent_limit < 0.01:
        offsets = [0.0]
    else:
        offsets = [0.0]
        for step in (0.02, 0.04, 0.06, 0.08, 0.10, 0.12, 0.15):
            if step < tangent_limit + 1e-9:
                offsets.extend((step, -step))
        offsets.extend((tangent_limit, -tangent_limit))
    # If a neighboring frame blocks the direct stub, let the cable travel
    # along the interface edge before exiting. The segment checks below keep
    # this detour outside every unrelated block and interface tag.
    for step in (0.20, 0.25, 0.30, 0.40, 0.50, 0.65, 0.80, 1.0, 1.25, 1.5, 2.0):
        if step > tangent_limit + 1e-9:
            offsets.extend((step, -step))
    travel_extras = (0.0, 0.06, 0.14, 0.28, 0.5)
    ordered: list[tuple[float, float]] = []
    for extra in travel_extras:
        ordered.extend((extra, offset) for offset in offsets)
    own_clearance = max(0.0, float(clearance))
    blocked_candidates = 0
    blocker_hits: dict[str, int] = {}
    for extra, offset in ordered:
        tangent = tangent_center + offset
        if side == "left":
            edge_point, outer = [left, tangent], [left - own_clearance - 0.012 - extra, tangent]
        elif side == "right":
            edge_point, outer = [right, tangent], [right + own_clearance + 0.012 + extra, tangent]
        elif side == "top":
            edge_point, outer = [tangent, top], [tangent, top + own_clearance + 0.012 + extra]
        else:
            edge_point, outer = [tangent, bottom], [tangent, bottom - own_clearance - 0.012 - extra]
        path: list[list[float]] = [[float(point[0]), float(point[1])]]
        if math.dist(path[0], edge_point) > 1e-8:
            path.append(edge_point)
        if math.dist(path[-1], outer) > 1e-8:
            path.append(outer)
        if bounds is not None and any(
                candidate[0] < bounds[0] - 1e-8 or candidate[0] > bounds[2] + 1e-8 or
                candidate[1] < bounds[1] - 1e-8 or candidate[1] > bounds[3] + 1e-8
                for candidate in path):
            continue
        clear = True
        candidate_blockers: set[str] = set()
        for a, b in zip(path, path[1:]):
            for blocker_id, bbox in blockers:
                if blocker_id == interface_id:
                    continue
                l, bot, r, t = bbox
                padded = (l-own_clearance, bot-own_clearance,
                          r+own_clearance, t+own_clearance)
                if _segment_enters_bbox(a, b, padded):
                    clear = False
                    candidate_blockers.add(str(blocker_id))
            if not clear:
                continue
        if clear:
            return path
        blocked_candidates += 1
        for blocker_id in candidate_blockers:
            blocker_hits[blocker_id] = blocker_hits.get(blocker_id, 0) + 1
    hottest = sorted(blocker_hits.items(), key=lambda item: (-item[1], item[0]))[:12]
    raise ValueError(f"No clear outward exit found for interface {interface_id} on side {side}; "
                     f"tested={len(ordered)}, blocked_candidates={blocked_candidates}, "
                     f"blockers={hottest}.")


def _patch_native_wire_routes_and_remove_legacy(output_path: Path,
                                                plan: dict[str, Any]) -> dict[str, Any]:
    stale_ids = {str(int(entry["old_shape_id"])) for entry in [*plan.get("ports", []), *plan.get("wires", [])]
                 if entry.get("old_shape_id") is not None}
    page_name = str(plan.get("page_name", "Replica"))
    with zipfile.ZipFile(output_path) as output_zip:
        output_member = _page_xml_member(output_zip, page_name)
        output_root = ET.fromstring(output_zip.read(output_member))
        shapes_by_scene = _page_shapes_by_scene_id(output_root)
        page_bounds = tuple(float(value) for value in plan.get("page_bounds_in", []))
        if len(page_bounds) != 4:
            page_bounds = None
        route_vertices: dict[str, int] = {}
        route_search_summaries: list[dict[str, Any]] = []
        completed_routes: list[tuple[list[list[float]], dict[str, Any]]] = []
        for wire in plan.get("wires", []):
            scene_id = str(wire["scene_id"])
            shape = shapes_by_scene.get(scene_id)
            if shape is None:
                safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
                shape = shapes_by_scene.get("wire_" + safe_id)
            if shape is None:
                raise ValueError(f"Could not locate saved native connector for {scene_id}.")
            explicit_points = wire.get("route_points_page_in")
            if explicit_points:
                route_vertices[scene_id] = _write_native_wire_route_page_points(shape, explicit_points)
            else:
                geometry = [section for section in list(shape)
                            if section.tag == f"{{{VSDX_NS}}}Section" and section.attrib.get("N") == "Geometry"]
                route_vertices[scene_id] = (sum(1 for row in geometry[0].findall(f"{{{VSDX_NS}}}Row")
                                                if row.attrib.get("T") in ("MoveTo", "RelMoveTo", "LineTo",
                                                                             "RelLineTo", "PolylineTo"))
                                            if geometry else 0)
            existing_points = _native_wire_route_page_points(shape)
            prior_route_boxes: list[tuple[float, float, float, float]] = []
            merged_with_prior = False
            for prior_route, prior_wire in completed_routes:
                prior_points = [(float(point[0]), float(point[1])) for point in prior_route]
                if not _routes_share_visible_segment(existing_points, prior_points):
                    continue
                merged_with_prior = True
                skip_start, skip_end = _wire_shared_endpoint_clearance(
                    wire, prior_wire, existing_points, prior_points)
                prior_route_boxes.extend(_route_clearance_boxes(
                    prior_route, clearance=0.005,
                    skip_start_in=skip_start, skip_end_in=skip_end))
            if _native_wire_route_needs_reroute(shape, wire, plan) or merged_with_prior:
                try:
                    port_by_id = {str(port["scene_id"]): port for port in plan.get("ports", [])}
                    source_port = port_by_id.get(str(wire.get("source_interface_id", "")))
                    target_port = port_by_id.get(str(wire.get("target_interface_id", "")))
                    if source_port is not None:
                        source_port = {**source_port, "side": wire.get("source_side") or source_port.get("side")}
                    if target_port is not None:
                        target_port = {**target_port, "side": wire.get("target_side") or target_port.get("side")}
                    if source_port is not None and target_port is not None and \
                            source_port.get("side") and target_port.get("side"):
                        start, end = existing_points[0], existing_points[-1]
                        route_clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
                        # The endpoint exits and the middle path must use the
                        # same clearance candidate. Otherwise a reduced middle
                        # clearance can still inherit oversized endpoint stubs.
                        route_obstacle_info = _native_wire_route_obstacle_info(
                            wire, plan, include_endpoint_ports=True)
                        route_obstacle_info.extend(("prior_wire", box) for box in prior_route_boxes)
                        source_id = str(wire.get("source_interface_id", ""))
                        target_id = str(wire.get("target_interface_id", ""))
                        route, used_clearance, attempts = _orthogonal_route_with_endpoint_clearance_search(
                            start, end, source_port, source_id, target_port, target_id,
                            route_obstacle_info, requested_clearance=route_clearance,
                            bounds=page_bounds)
                        route_search_summaries.append({"scene_id": scene_id,
                                                       "requested_clearance_in": route_clearance,
                                                       "used_clearance_in": used_clearance,
                                                       "attempts": attempts})
                        wire["requested_route_clearance_in"] = route_clearance
                        wire["route_clearance_in"] = used_clearance
                    else:
                        route, used_clearance, attempts = _orthogonal_route_with_clearance_search(
                            existing_points[0], existing_points[-1],
                            [*_native_wire_route_obstacles(wire, plan), *prior_route_boxes],
                            requested_clearance=max(0.0, float(wire.get("route_clearance_in", 0.06))),
                            bounds=page_bounds)
                        route_search_summaries.append({"scene_id": scene_id,
                                                       "requested_clearance_in": max(
                                                           0.0, float(wire.get("route_clearance_in", 0.06))),
                                                       "used_clearance_in": used_clearance,
                                                       "attempts": attempts})
                        wire["requested_route_clearance_in"] = max(
                            0.0, float(wire.get("route_clearance_in", 0.06)))
                        wire["route_clearance_in"] = used_clearance
                except ValueError as exc:
                    allowed = {str(value) for value in wire.get("allowed_obstacle_ids", [])}
                    route_points = _native_wire_route_page_points(shape)
                    blocked = [str(obstacle.get("scene_id", ""))
                               for obstacle in plan.get("obstacles", [])
                               if str(obstacle.get("scene_id", "")) not in allowed and
                               any(_segment_enters_bbox(a, b, tuple(float(value) for value in obstacle["bbox_page_in"]))
                                   for a, b in zip(route_points, route_points[1:]))]
                    endpoint_ports = {str(wire.get("source_interface_id", "")),
                                      str(wire.get("target_interface_id", ""))}
                    blocked_ports = [str(port.get("scene_id", "")) for port in plan.get("ports", [])
                                     if str(port.get("scene_id", "")) not in endpoint_ports and
                                     any(_segment_enters_bbox(
                                         a, b,
                                         _rotated_bbox_page(float(port["center_x_page_in"]),
                                                            float(port["center_y_page_in"]),
                                                            float(port["width_in"]),
                                                            float(port["height_in"]),
                                                            float(port["rotation_deg"])))
                                         for a, b in zip(route_points, route_points[1:]))]
                    stub_anchors = {"source": locals().get("start_stub"),
                                    "target": locals().get("end_stub")}
                    stub_blockers = []
                    route_clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
                    for anchor_name, anchor in stub_anchors.items():
                        if anchor is None:
                            continue
                        point = (float(anchor[0]), float(anchor[1]))
                        for obstacle in plan.get("obstacles", []):
                            if (str(obstacle.get("scene_id", "")) in allowed or
                                    obstacle.get("kind") == "interface"):
                                continue
                            left, bottom, right, top = (float(v) for v in obstacle["bbox_page_in"])
                            if (left-route_clearance < point[0] < right+route_clearance and
                                    bottom-route_clearance < point[1] < top+route_clearance):
                                stub_blockers.append({"anchor": anchor_name,
                                                      "scene_id": str(obstacle.get("scene_id", "")),
                                                      "bbox_page_in": [left, bottom, right, top]})
                        for port in plan.get("ports", []):
                            if str(port.get("scene_id", "")) in endpoint_ports:
                                continue
                            bbox = _rotated_bbox_page(
                                float(port["center_x_page_in"]), float(port["center_y_page_in"]),
                                float(port["width_in"]), float(port["height_in"]),
                                float(port["rotation_deg"]))
                            left, bottom, right, top = bbox
                            if (left-route_clearance < point[0] < right+route_clearance and
                                    bottom-route_clearance < point[1] < top+route_clearance):
                                stub_blockers.append({"anchor": anchor_name,
                                                      "scene_id": str(port.get("scene_id", "")),
                                                      "bbox_page_in": [left, bottom, right, top]})
                    raise ValueError(
                        f"No collision-free route for {scene_id} from "
                        f"{existing_points[0]} to {existing_points[-1]}; "
                        f"route={route_points}; blockers={blocked}; blocked_ports={blocked_ports}; "
                        f"stubs={stub_anchors}; stub_blockers={stub_blockers}: {exc}") from exc
                route_vertices[scene_id] = _write_native_wire_route_page_points(shape, route)
                existing_points = [(float(point[0]), float(point[1])) for point in route]
            completed_routes.append(([[float(point[0]), float(point[1])] for point in existing_points], wire))
        # Apply the same automatic repair pass to interface/frame clearance and
        # overlapping cables before turning residual conflicts into a hard error.
        wire_conflict_repairs = _deconflict_native_wire_routes(output_root, plan)
        route_collisions = _native_wire_interface_collisions(output_root, plan)
        if route_collisions:
            raise ValueError("Native connector routes enter interface rectangles: " +
                             json.dumps(route_collisions, ensure_ascii=False))
        obstacle_collisions = _native_wire_obstacle_collisions(output_root, plan)
        if obstacle_collisions:
            raise ValueError("Native connector routes enter unrelated object or element frames: " +
                             json.dumps(obstacle_collisions, ensure_ascii=False))
        shared_segment_collisions = _native_wire_shared_segment_collisions(output_root, plan)
        if shared_segment_collisions:
            raise ValueError("Native connector routes share a segment and would appear as one wire: " +
                             json.dumps(shared_segment_collisions, ensure_ascii=False))

        # Persist the clearance actually accepted by the router, which may
        # be smaller than the requested value on a crowded page.
        final_shapes_by_scene = _page_shapes_by_scene_id(output_root)
        for wire in plan.get("wires", []):
            scene_id = str(wire.get("scene_id", ""))
            safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
            shape = final_shapes_by_scene.get(scene_id) or final_shapes_by_scene.get("wire_" + safe_id)
            if shape is not None:
                used_clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
                _set_xml_user_cell(shape, "RouteClearanceIn", f"{used_clearance:g}")

        removed_shapes = 0
        for parent in output_root.iter():
            for child in list(parent):
                if child.tag == f"{{{VSDX_NS}}}Shape" and child.attrib.get("ID") in stale_ids:
                    parent.remove(child)
                    removed_shapes += 1
                elif child.tag == f"{{{VSDX_NS}}}Connect" and (
                        child.attrib.get("FromSheet") in stale_ids or child.attrib.get("ToSheet") in stale_ids):
                    parent.remove(child)
        if removed_shapes != len(stale_ids):
            raise ValueError(f"Removed {removed_shapes} temporary shapes; expected {len(stale_ids)}.")
        xml_bytes = ET.tostring(output_root, encoding="utf-8", xml_declaration=True)
        patched = output_path.with_name(output_path.stem + ".routed.pending.vsdx")
        with zipfile.ZipFile(patched, "w", compression=zipfile.ZIP_DEFLATED) as patched_zip:
            for item in output_zip.infolist():
                data = xml_bytes if item.filename == output_member else output_zip.read(item.filename)
                patched_zip.writestr(item, data)
    with zipfile.ZipFile(patched) as package:
        bad_member = package.testzip()
        if bad_member:
            patched.unlink(missing_ok=True)
            raise ValueError(f"Patched VSDX package is corrupt at {bad_member}.")

    # Verify and, when necessary, repair the exact XML bytes that will be
    # delivered. The in-memory tree can pass before ZIP serialization while a
    # saved page still contains the earlier dynamic-connector geometry. Reopen
    # the package and run the same collision checks against the persisted page.
    persisted_repairs: list[dict[str, Any]] = []
    persisted_collisions: dict[str, list[dict[str, Any]]] = {}
    for attempt in range(4):
        with zipfile.ZipFile(patched) as package:
            member = _page_xml_member(package, page_name)
            persisted_root = ET.fromstring(package.read(member))
        persisted_collisions = {
            "interfaces": _native_wire_interface_collisions(persisted_root, plan),
            "frames": _native_wire_obstacle_collisions(persisted_root, plan),
            "shared_segments": _native_wire_shared_segment_collisions(persisted_root, plan),
        }
        if not any(persisted_collisions.values()):
            break
        repairs = _deconflict_native_wire_routes(persisted_root, plan)
        persisted_repairs.extend({**item, "phase": "saved_vsdx_readback", "attempt": attempt + 1}
                                 for item in repairs)
        remaining = {
            "interfaces": _native_wire_interface_collisions(persisted_root, plan),
            "frames": _native_wire_obstacle_collisions(persisted_root, plan),
            "shared_segments": _native_wire_shared_segment_collisions(persisted_root, plan),
        }
        if any(remaining.values()):
            raise ValueError("Saved VSDX could not be auto-repaired: " +
                             json.dumps(remaining, ensure_ascii=False))
        persisted_shapes_by_scene = _page_shapes_by_scene_id(persisted_root)
        for wire in plan.get("wires", []):
            scene_id = str(wire.get("scene_id", ""))
            safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
            shape = persisted_shapes_by_scene.get(scene_id) or persisted_shapes_by_scene.get("wire_" + safe_id)
            if shape is not None:
                used_clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
                _set_xml_user_cell(shape, "RouteClearanceIn", f"{used_clearance:g}")
        revised = patched.with_name(patched.stem + f".readback{attempt + 1}.pending.vsdx")
        xml_bytes = ET.tostring(persisted_root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(patched) as source_zip, \
                zipfile.ZipFile(revised, "w", compression=zipfile.ZIP_DEFLATED) as revised_zip:
            for item in source_zip.infolist():
                data = xml_bytes if item.filename == member else source_zip.read(item.filename)
                revised_zip.writestr(item, data)
        with zipfile.ZipFile(revised) as package:
            bad_member = package.testzip()
            if bad_member:
                revised.unlink(missing_ok=True)
                raise ValueError(f"Readback-repaired VSDX package is corrupt at {bad_member}.")
        revised.replace(patched)
    with zipfile.ZipFile(patched) as package:
        final_member = _page_xml_member(package, page_name)
        final_root = ET.fromstring(package.read(final_member))
    persisted_collisions = {
        "interfaces": _native_wire_interface_collisions(final_root, plan),
        "frames": _native_wire_obstacle_collisions(final_root, plan),
        "shared_segments": _native_wire_shared_segment_collisions(final_root, plan),
    }
    if any(persisted_collisions.values()):
        raise ValueError("Saved VSDX route verification did not converge: " +
                         json.dumps(persisted_collisions, ensure_ascii=False))
    patched.replace(output_path)
    return {"route_vertex_counts": route_vertices, "auto_route_searches": route_search_summaries,
            "wire_conflict_repairs": [*wire_conflict_repairs, *persisted_repairs],
            "wire_interface_collisions": route_collisions,
            "wire_obstacle_collisions": obstacle_collisions,
            "wire_shared_segment_collisions": shared_segment_collisions,
            "persisted_wire_interface_collisions": persisted_collisions.get("interfaces", []),
            "persisted_wire_obstacle_collisions": persisted_collisions.get("frames", []),
            "persisted_wire_shared_segment_collisions": persisted_collisions.get("shared_segments", []),
            "persisted_readback_repair_count": len(persisted_repairs),
            "removed_temporary_shape_count": removed_shapes}


def _native_wire_route_vertices(package: zipfile.ZipFile, page_name: str,
                                scene_ids: list[str]) -> dict[str, int]:
    member = _page_xml_member(package, page_name)
    root = ET.fromstring(package.read(member))
    shapes = _page_shapes_by_scene_id(root)
    result: dict[str, int] = {}
    for scene_id in scene_ids:
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
        shape = shapes.get(scene_id) or shapes.get("wire_" + safe_id)
        if shape is None:
            continue
        sections = [child for child in list(shape)
                    if child.tag == f"{{{VSDX_NS}}}Section" and child.attrib.get("N") == "Geometry"]
        if len(sections) != 1:
            result[scene_id] = 0
            continue
        result[scene_id] = sum(1 for row in sections[0].findall(f"{{{VSDX_NS}}}Row")
                               if row.attrib.get("T") in ("MoveTo", "RelMoveTo", "LineTo", "RelLineTo",
                                                            "PolylineTo"))
    return result


def _native_wire_route_page_points(shape: ET.Element) -> list[tuple[float, float]]:
    cells = _shape_cell_values(shape)
    required = ("PinX", "PinY", "LocPinX", "LocPinY", "BeginX", "BeginY", "EndX", "EndY")
    if any(name not in cells for name in required):
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} lacks route transform cells.")
    width, height = cells.get("Width", 0.0), cells.get("Height", 0.0)
    angle = cells.get("Angle", 0.0)
    cosine, sine = math.cos(angle), math.sin(angle)
    sections = [child for child in list(shape)
                if child.tag == f"{{{VSDX_NS}}}Section" and child.attrib.get("N") == "Geometry"]
    if len(sections) != 1:
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} has no unique Geometry section.")
    rows = sections[0].findall(f"{{{VSDX_NS}}}Row")
    if not rows:
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} has an empty route.")
    local_points: list[tuple[float, float]] = []
    current = (0.0, 0.0)
    if rows[0].attrib.get("T") not in ("MoveTo", "RelMoveTo"):
        local_points.append(current)
    for row in rows:
        kind = row.attrib.get("T", "")
        row_cells = {cell.attrib.get("N"): cell for cell in row.findall(f"{{{VSDX_NS}}}Cell")}

        def cell_value(name: str, default: float = 0.0) -> float:
            cell = row_cells.get(name)
            raw = cell.attrib.get("V") if cell is not None else None
            return float(raw) if raw is not None else default

        x, y = cell_value("X"), cell_value("Y")
        if kind == "MoveTo":
            current = (x, y)
            local_points.append(current)
        elif kind == "RelMoveTo":
            current = (x * width, y * height)
            local_points.append(current)
        elif kind in ("LineTo", "ArcTo"):
            current = (x, y)
            local_points.append(current)
        elif kind == "RelLineTo":
            current = (current[0] + x * width, current[1] + y * height)
            local_points.append(current)
        elif kind == "PolylineTo":
            cell = row_cells.get("A")
            formula = (cell.attrib.get("F") or cell.attrib.get("V") or "") if cell is not None else ""
            match = re.fullmatch(r"\s*POLYLINE\((.*)\)\s*", formula, re.I)
            if not match:
                raise ValueError(f"Unsupported native connector polyline formula: {formula!r}")
            numbers = [float(v) for v in re.findall(
                r"[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:[eE][-+]?\d+)?", match.group(1))]
            if len(numbers) < 4 or len(numbers) % 2:
                raise ValueError(f"Native connector polyline has invalid coordinate pairs: {formula!r}")
            for index in range(0, len(numbers), 2):
                current = (numbers[index] * width, numbers[index + 1] * height)
                local_points.append(current)
            endpoint = (x, y)
            if math.hypot(local_points[-1][0] - endpoint[0], local_points[-1][1] - endpoint[1]) > 1e-8:
                current = endpoint
                local_points.append(current)
        else:
            raise ValueError(f"Unsupported native connector route row type: {kind!r}")
    page_points = []
    for x, y in local_points:
        dx, dy = x - cells["LocPinX"], y - cells["LocPinY"]
        page_points.append((cells["PinX"] + cosine * dx - sine * dy,
                            cells["PinY"] + sine * dx + cosine * dy))
    begin, end = (cells["BeginX"], cells["BeginY"]), (cells["EndX"], cells["EndY"])
    if (math.hypot(page_points[0][0] - begin[0], page_points[0][1] - begin[1]) > 0.02 or
            math.hypot(page_points[-1][0] - end[0], page_points[-1][1] - end[1]) > 0.02):
        raise ValueError(f"Native connector {shape.attrib.get('NameU')} route does not end at its glued points.")
    page_points[0], page_points[-1] = begin, end
    return page_points


def _segment_enters_bbox(a: tuple[float, float], b: tuple[float, float],
                         bbox: tuple[float, float, float, float], clearance: float = 0.01) -> bool:
    left, bottom, right, top = bbox
    left += clearance
    bottom += clearance
    right -= clearance
    top -= clearance
    if left >= right or bottom >= top:
        return False
    x0, y0 = a
    dx, dy = b[0] - a[0], b[1] - a[1]
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, x0 - left), (dx, right - x0),
                 (-dy, y0 - bottom), (dy, top - y0)):
        if abs(p) < 1e-12:
            if q < 0:
                return False
            continue
        r = q / p
        if p < 0:
            if r > t1:
                return False
            t0 = max(t0, r)
        else:
            if r < t0:
                return False
            t1 = min(t1, r)
    return t1 - t0 > 1e-6


def _orthogonal_route_around_boxes(start: tuple[float, float], end: tuple[float, float],
                                   boxes: list[tuple[float, float, float, float]],
                                   clearance: float = 0.06,
                                   bounds: tuple[float, float, float, float] | None = None
                                   ) -> list[list[float]]:
    """Find a short orthogonal path between two connector anchors without crossing boxes."""
    if bounds is not None:
        if len(bounds) != 4 or bounds[0] >= bounds[2] or bounds[1] >= bounds[3]:
            raise ValueError(f"Invalid connector route bounds: {bounds}.")
        if any(point[0] < bounds[0] - 1e-8 or point[0] > bounds[2] + 1e-8 or
               point[1] < bounds[1] - 1e-8 or point[1] > bounds[3] + 1e-8
               for point in (start, end)):
            raise ValueError("A connector anchor lies outside the page route bounds.")
    if math.dist(start, end) < 1e-9:
        return [[float(start[0]), float(start[1])], [float(end[0]), float(end[1])]]
    expanded = [(left - clearance, bottom - clearance,
                 right + clearance, top + clearance)
                for left, bottom, right, top in boxes if right > left and top > bottom]

    def inside(point: tuple[float, float], box: tuple[float, float, float, float]) -> bool:
        x, y = point
        left, bottom, right, top = box
        return left + 1e-9 < x < right - 1e-9 and bottom + 1e-9 < y < top - 1e-9

    if any(inside(start, box) for box in expanded) or any(inside(end, box) for box in expanded):
        raise ValueError("A connector anchor lies inside a blocked frame; move the interface outside the frame.")

    # Most PDF links and leader legs are already orthogonal. Check their two
    # possible one-bend routes before building the full visibility graph.
    # This keeps dense pages fast while retaining the same clearance checks.
    direct_routes: list[list[list[float]]] = []
    for bend in ((float(start[0]), float(end[1])),
                 (float(end[0]), float(start[1]))):
        candidate = [[float(start[0]), float(start[1])]]
        if math.dist(candidate[0], bend) > 1e-8:
            candidate.append([bend[0], bend[1]])
        if math.dist(candidate[-1], end) > 1e-8:
            candidate.append([float(end[0]), float(end[1])])
        if all(not _segment_enters_bbox(first, last, box, clearance=0.005)
               for first, last in zip(candidate, candidate[1:]) for box in expanded):
            direct_routes.append(candidate)
    if direct_routes:
        return min(direct_routes, key=lambda route: sum(
            math.dist(first, last) for first, last in zip(route, route[1:])))

    # Limit the first search to the connection corridor. If that has no route,
    # retry with every obstacle so a valid path can go around a larger group.
    def search(obstacles: list[tuple[float, float, float, float]],
               corridor_pad: float | None) -> list[list[float]] | None:
        # Keep the first graph small for nearby links; if this corridor is
        # blocked, widen it gradually before considering the whole sheet.
        corridor = ((min(start[0], end[0]) - corridor_pad,
                     min(start[1], end[1]) - corridor_pad,
                     max(start[0], end[0]) + corridor_pad,
                     max(start[1], end[1]) + corridor_pad)
                    if corridor_pad is not None else None)
        relevant = ([box for box in obstacles
                     if box[2] >= corridor[0] and box[0] <= corridor[2]
                     and box[3] >= corridor[1] and box[1] <= corridor[3]]
                    if corridor is not None else obstacles)
        if not relevant:
            relevant = obstacles

        if bounds is not None:
            bound_left, bound_bottom, bound_right, bound_top = bounds
            # Keep each blocker at its true size when it crosses the page edge.
            # Clipping it to the page and then applying the small edge tolerance
            # in _segment_enters_bbox creates a false passable strip along the
            # edge. A route can then hug that edge through the original blocker.
            relevant = [box for box in relevant
                        if box[2] > bound_left and box[0] < bound_right and
                        box[3] > bound_bottom and box[1] < bound_top]

        xs = {float(start[0]), float(end[0])}
        ys = {float(start[1]), float(end[1])}
        if bounds is not None:
            xs.update((bounds[0], bounds[2]))
            ys.update((bounds[1], bounds[3]))
        for left, bottom, right, top in relevant:
            xs.update((left, right))
            ys.update((bottom, top))
        if bounds is None:
            min_x, max_x = min(xs), max(xs)
            min_y, max_y = min(ys), max(ys)
            xs.update((min_x - 0.5, max_x + 0.5))
            ys.update((min_y - 0.5, max_y + 0.5))
        else:
            xs = {value for value in xs if bounds[0] - 1e-8 <= value <= bounds[2] + 1e-8}
            ys = {value for value in ys if bounds[1] - 1e-8 <= value <= bounds[3] + 1e-8}
        x_values = sorted(xs)
        y_values = sorted(ys)
        x_index = {value: index for index, value in enumerate(x_values)}
        y_index = {value: index for index, value in enumerate(y_values)}
        start_key = (x_index[float(start[0])], y_index[float(start[1])])
        end_key = (x_index[float(end[0])], y_index[float(end[1])])

        def point(ix: int, iy: int) -> tuple[float, float]:
            return x_values[ix], y_values[iy]

        # Try a compact orthogonal visibility graph first. Its nodes sit at
        # obstacle corners and endpoint projections, avoiding the large
        # Cartesian grid of every x/y pair on dense network sheets.
        corners: set[tuple[float, float]] = set()
        for left, bottom, right, top in relevant:
            corners.update(((float(left), float(bottom)), (float(left), float(top)),
                            (float(right), float(bottom)), (float(right), float(top))))
        if bounds is not None:
            corners.update(((bounds[0], bounds[1]), (bounds[0], bounds[3]),
                            (bounds[2], bounds[1]), (bounds[2], bounds[3])))
        candidates = {(float(start[0]), float(start[1])), (float(end[0]), float(end[1])),
                      (float(start[0]), float(end[1])), (float(end[0]), float(start[1]))}
        candidates.update(corners)
        for x, y in corners:
            candidates.add((float(start[0]), y))
            candidates.add((float(end[0]), y))
            candidates.add((x, float(start[1])))
            candidates.add((x, float(end[1])))
        candidates = {(round(x, 9), round(y, 9)) for x, y in candidates
                      if (bounds is None or bounds[0] - 1e-8 <= x <= bounds[2] + 1e-8 and
                          bounds[1] - 1e-8 <= y <= bounds[3] + 1e-8) and
                      not any(inside((x, y), box) for box in relevant)}
        candidates.add((round(float(start[0]), 9), round(float(start[1]), 9)))
        candidates.add((round(float(end[0]), 9), round(float(end[1]), 9)))
        by_y: dict[float, list[tuple[float, float]]] = {}
        by_x: dict[float, list[tuple[float, float]]] = {}
        for candidate in candidates:
            by_y.setdefault(candidate[1], []).append(candidate)
            by_x.setdefault(candidate[0], []).append(candidate)
        visibility_edges: dict[tuple[float, float], list[tuple[tuple[float, float], int, float]]] = {
            candidate: [] for candidate in candidates}

        def add_visibility_edges(lines: dict[float, list[tuple[float, float]]], axis: int) -> None:
            for values in lines.values():
                values.sort(key=lambda value: value[axis])
                for first, last in zip(values, values[1:]):
                    if any(_segment_enters_bbox(first, last, box, clearance=0.005)
                           for box in relevant):
                        continue
                    length = abs(last[axis] - first[axis])
                    if length <= 1e-9:
                        continue
                    visibility_edges[first].append((last, axis, length))
                    visibility_edges[last].append((first, axis, length))

        add_visibility_edges(by_y, 0)
        add_visibility_edges(by_x, 1)
        start_point = (round(float(start[0]), 9), round(float(start[1]), 9))
        end_point = (round(float(end[0]), 9), round(float(end[1]), 9))
        start_state = (start_point, 2)
        distances = {start_state: 0.0}
        previous: dict[tuple[tuple[float, float], int], tuple[tuple[float, float], int]] = {}
        queue = [(abs(start[0] - end[0]) + abs(start[1] - end[1]),
                  0.0, start_point, 2)]
        goal_state = None
        while queue:
            _, cost, current, axis = heapq.heappop(queue)
            state = (current, axis)
            if cost > distances.get(state, math.inf) + 1e-9:
                continue
            if current == end_point:
                goal_state = state
                break
            for neighbor, next_axis, edge_length in visibility_edges.get(current, []):
                next_cost = cost + edge_length + (0.35 if axis not in (2, next_axis) else 0.0)
                next_state = (neighbor, next_axis)
                if next_cost + 1e-9 >= distances.get(next_state, math.inf):
                    continue
                distances[next_state] = next_cost
                previous[next_state] = state
                heuristic = abs(neighbor[0] - end_point[0]) + abs(neighbor[1] - end_point[1])
                heapq.heappush(queue, (next_cost + heuristic, next_cost, neighbor, next_axis))
        if goal_state is not None:
            visibility_path = []
            cursor = goal_state
            while True:
                visibility_path.append(cursor[0])
                if cursor == start_state:
                    break
                cursor = previous[cursor]
            visibility_path.reverse()
            compact = [visibility_path[0]]
            for index in range(1, len(visibility_path) - 1):
                ax, ay = compact[-1]
                bx, by = visibility_path[index]
                cx, cy = visibility_path[index + 1]
                if (abs(ax - bx) < 1e-8 and abs(bx - cx) < 1e-8) or \
                        (abs(ay - by) < 1e-8 and abs(by - cy) < 1e-8):
                    continue
                compact.append(visibility_path[index])
            compact.append(visibility_path[-1])
            if corridor is None or not any(
                    _segment_enters_bbox(a, b, box)
                    for a, b in zip(compact, compact[1:])
                    for box in expanded):
                return [[float(x), float(y)] for x, y in compact]

        # Do not build the dense grid for a small corridor. Widening can expose
        # additional obstacle corners without paying for every page coordinate.
        if corridor is not None:
            return None

        # Build blocked grid edges from each rectangle. The previous point x
        # obstacle nested scan was O(grid_nodes * obstacle_count) for every
        # retry and made dense sheets take many minutes to route.
        blocked_edges: set[tuple[int, int, int]] = set()
        for left, bottom, right, top in relevant:
            x0 = max(0, bisect.bisect_left(x_values, left))
            x1 = min(len(x_values) - 1, bisect.bisect_left(x_values, right))
            y0 = bisect.bisect_right(y_values, bottom)
            y1 = bisect.bisect_left(y_values, top)
            for iy in range(y0, y1):
                for ix in range(x0, x1):
                    blocked_edges.add((ix, iy, 0))
            ix0 = bisect.bisect_right(x_values, left)
            ix1 = bisect.bisect_left(x_values, right)
            yb0 = max(0, bisect.bisect_left(y_values, bottom))
            yb1 = min(len(y_values) - 1, bisect.bisect_left(y_values, top))
            for ix in range(ix0, ix1):
                for iy in range(yb0, yb1):
                    blocked_edges.add((ix, iy, 1))

        # State includes the previous axis so the cost can discourage excess bends.
        start_state = (start_key[0], start_key[1], 2)
        distances = {start_state: 0.0}
        previous: dict[tuple[int, int, int], tuple[int, int, int]] = {}
        queue = [(abs(start[0] - end[0]) + abs(start[1] - end[1]), 0.0,
                  start_key[0], start_key[1], 2)]
        goal_state = None
        bend_cost = 0.35
        while queue:
            _, cost, ix, iy, axis = heapq.heappop(queue)
            state = (ix, iy, axis)
            if cost > distances.get(state, math.inf) + 1e-9:
                continue
            if (ix, iy) == end_key:
                goal_state = state
                break
            neighbors = []
            if ix > 0:
                neighbors.append((ix - 1, iy, 0))
            if ix + 1 < len(x_values):
                neighbors.append((ix + 1, iy, 0))
            if iy > 0:
                neighbors.append((ix, iy - 1, 1))
            if iy + 1 < len(y_values):
                neighbors.append((ix, iy + 1, 1))
            for nx, ny, next_axis in neighbors:
                next_key = (nx, ny)
                if next_axis == 0:
                    edge = (min(ix, nx), iy, 0)
                else:
                    edge = (ix, min(iy, ny), 1)
                if edge in blocked_edges:
                    continue
                edge_cost = abs(x_values[nx] - x_values[ix]) + abs(y_values[ny] - y_values[iy])
                if axis != 2 and axis != next_axis:
                    edge_cost += bend_cost
                next_cost = cost + edge_cost
                next_state = (nx, ny, next_axis)
                if next_cost + 1e-9 >= distances.get(next_state, math.inf):
                    continue
                distances[next_state] = next_cost
                previous[next_state] = state
                heuristic = abs(x_values[nx] - end[0]) + abs(y_values[ny] - end[1])
                heapq.heappush(queue, (next_cost + heuristic, next_cost, nx, ny, next_axis))
        if goal_state is None:
            return None

        path = []
        cursor = goal_state
        while True:
            path.append(point(cursor[0], cursor[1]))
            if cursor == start_state:
                break
            cursor = previous[cursor]
        path.reverse()
        compact = [path[0]]
        for index in range(1, len(path) - 1):
            ax, ay = compact[-1]
            bx, by = path[index]
            cx, cy = path[index + 1]
            if (abs(ax - bx) < 1e-8 and abs(bx - cx) < 1e-8) or \
                    (abs(ay - by) < 1e-8 and abs(by - cy) < 1e-8):
                continue
            compact.append(path[index])
        compact.append(path[-1])
        if corridor is not None and any(
                _segment_enters_bbox(a, b, box)
                for a, b in zip(compact, compact[1:])
                for box in expanded):
            # A large frame can push a route outside the direct endpoint
            # corridor. Obstacles outside that corridor still matter there;
            # reject this shortcut and let the full-page graph search include
            # them instead of accepting a route through an omitted interface
            # or label.
            return None
        return [[float(x), float(y)] for x, y in compact]

    route = None
    for pad in (1.5, 3.0, 6.0, 12.0, 24.0):
        route = search(expanded, pad)
        if route is not None:
            break
    if route is None:
        route = search(expanded, None)
    if route is None:
        raise ValueError("No collision-free orthogonal connector route exists; move the obstructing frames.")
    return route


def _orthogonal_route_with_clearance_search(
        start: tuple[float, float], end: tuple[float, float],
        boxes: list[tuple[float, float, float, float]],
        requested_clearance: float,
        bounds: tuple[float, float, float, float] | None = None
        ) -> tuple[list[list[float]], float, list[dict[str, Any]]]:
    """Find a route without collapsing a visible gap between separate wires."""
    minimum_clearance = 0.04
    requested = max(minimum_clearance, float(requested_clearance))
    candidates = [requested]
    for value in (0.06, 0.05, 0.04):
        if value < requested - 1e-9 and all(abs(value - prior) > 1e-9 for prior in candidates):
            candidates.append(value)
    attempts: list[dict[str, Any]] = []
    for clearance in candidates:
        try:
            route = _orthogonal_route_around_boxes(start, end, boxes, clearance=clearance,
                                                   bounds=bounds)
            attempts.append({"clearance_in": clearance, "result": "routed"})
            return route, clearance, attempts
        except ValueError as exc:
            attempts.append({"clearance_in": clearance, "result": "blocked",
                             "reason": str(exc)})
    raise ValueError("Automated clearance search found no non-overlapping route; "
                     f"attempts={json.dumps(attempts, ensure_ascii=False)}")


def _orthogonal_route_with_endpoint_clearance_search(
        start: tuple[float, float], end: tuple[float, float],
        source_port: dict[str, Any], source_id: str,
        target_port: dict[str, Any], target_id: str,
        obstacles: list[tuple[str, tuple[float, float, float, float]]],
        requested_clearance: float,
        bounds: tuple[float, float, float, float] | None = None
        ) -> tuple[list[list[float]], float, list[dict[str, Any]]]:
    """Search the endpoint exits and the middle route at the same clearance."""
    minimum_clearance = 0.04
    requested = max(minimum_clearance, float(requested_clearance))
    candidates = [requested]
    for value in (0.06, 0.05, minimum_clearance):
        if value < requested - 1e-9 and all(abs(value - prior) > 1e-9 for prior in candidates):
            candidates.append(value)
    attempts: list[dict[str, Any]] = []
    for clearance in candidates:
        try:
            start_path = _find_clear_endpoint_stub_path(
                start, source_port, source_id, obstacles, clearance, bounds=bounds)
            end_path = _find_clear_endpoint_stub_path(
                end, target_port, target_id, obstacles, clearance, bounds=bounds)
            middle = _orthogonal_route_around_boxes(
                tuple(start_path[-1]), tuple(end_path[-1]),
                [bbox for _, bbox in obstacles], clearance=clearance, bounds=bounds)
            route = [*start_path, *middle[1:-1], *reversed(end_path)]
            attempts.append({"clearance_in": clearance, "result": "routed"})
            return route, clearance, attempts
        except ValueError as exc:
            attempts.append({"clearance_in": clearance, "result": "blocked",
                             "reason": str(exc)})
    raise ValueError("Automated endpoint and route clearance search found no non-overlapping route; "
                     f"attempts={json.dumps(attempts, ensure_ascii=False)}")


def _native_wire_interface_collisions(page_root: ET.Element,
                                      plan: dict[str, Any]) -> list[dict[str, str]]:
    shapes = _page_shapes_by_scene_id(page_root)
    ports = {str(port["scene_id"]): port for port in plan["ports"]}
    port_boxes = {}
    for scene_id, port in ports.items():
        port_boxes[scene_id] = _rotated_bbox_page(
            float(port["center_x_page_in"]), float(port["center_y_page_in"]),
            float(port["width_in"]), float(port["height_in"]), float(port["rotation_deg"]))
    collisions = []
    for wire in plan["wires"]:
        scene_id = str(wire["scene_id"])
        clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
        shape = shapes.get(scene_id) or shapes.get("wire_" + safe_id)
        if shape is None:
            continue
        points = _native_wire_route_page_points(shape)
        source_id = str(wire.get("source_interface_id", ""))
        target_id = str(wire.get("target_interface_id", ""))
        for port_scene_id, bbox in port_boxes.items():
            port_clearance = 0.0 if port_scene_id in {
                str(wire.get("source_interface_id", "")),
                str(wire.get("target_interface_id", ""))} else clearance
            left, bottom, right, top = bbox
            bbox = (left - port_clearance, bottom - port_clearance,
                    right + port_clearance, top + port_clearance)
            for index, (a, b) in enumerate(zip(points, points[1:])):
                terminal_ok = False
                port = ports[port_scene_id]
                side = str(port.get("side", ""))
                left, bottom, right, top = bbox
                if port_scene_id == source_id and index == 0 and len(points) > 1:
                    terminal_ok = ((side == "right" and a[0] >= right - 0.03 and b[0] > a[0] + 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "left" and a[0] <= left + 0.03 and b[0] < a[0] - 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "top" and a[1] >= top - 0.03 and b[1] > a[1] + 0.005 and abs(b[0]-a[0]) < 0.03) or
                                   (side == "bottom" and a[1] <= bottom + 0.03 and b[1] < a[1] - 0.005 and abs(b[0]-a[0]) < 0.03))
                if port_scene_id == target_id and index == len(points) - 2:
                    terminal_ok = ((side == "right" and b[0] >= right - 0.03 and a[0] > b[0] + 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "left" and b[0] <= left + 0.03 and a[0] < b[0] - 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "top" and b[1] >= top - 0.03 and a[1] > b[1] + 0.005 and abs(b[0]-a[0]) < 0.03) or
                                   (side == "bottom" and b[1] <= bottom + 0.03 and a[1] < b[1] - 0.005 and abs(b[0]-a[0]) < 0.03))
                if terminal_ok:
                    continue
                if _segment_enters_bbox(a, b, bbox):
                    collisions.append({"wire_scene_id": scene_id, "interface_scene_id": port_scene_id,
                                       "side": side, "segment_index": index, "segment_a": list(a),
                                       "segment_b": list(b), "bbox": list(bbox),
                                       "source_interface_id": source_id, "target_interface_id": target_id})
                    break
        endpoint_ids = {source_id, target_id}
        for exit_scene_id, exit_bbox in _native_interface_exit_obstacles(plan):
            port_scene_id = exit_scene_id.removeprefix("interface_exit:")
            if port_scene_id in endpoint_ids:
                continue
            bbox = (exit_bbox[0] - clearance, exit_bbox[1] - clearance,
                    exit_bbox[2] + clearance, exit_bbox[3] + clearance)
            port = ports.get(port_scene_id, {})
            for index, (a, b) in enumerate(zip(points, points[1:])):
                if _segment_enters_bbox(a, b, bbox):
                    collisions.append({"wire_scene_id": scene_id,
                                       "interface_scene_id": port_scene_id,
                                       "side": str(port.get("side", "")),
                                       "interface_exit": "true",
                                       "segment_index": index, "segment_a": list(a),
                                       "segment_b": list(b), "bbox": list(bbox),
                                       "source_interface_id": source_id,
                                       "target_interface_id": target_id})
                    break
    return collisions


def _native_wire_shared_segment_collisions(page_root: ET.Element,
                                           plan: dict[str, Any],
                                           tolerance: float = 0.025,
                                           min_shared_in: float = 0.12) -> list[dict[str, Any]]:
    """Find collinear route overlaps between distinct native connectors.

    A point crossing and a very short shared endpoint stub are allowed. Longer
    overlaps make two cables render as one line and hide their individual topology.
    """
    shapes = _page_shapes_by_scene_id(page_root)
    routes: list[tuple[str, list[tuple[float, float]]]] = []
    for wire in plan.get("wires", []):
        scene_id = str(wire["scene_id"])
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
        shape = shapes.get(scene_id) or shapes.get("wire_" + safe_id)
        if shape is None:
            continue
        points = _native_wire_route_page_points(shape)
        if len(points) >= 2:
            routes.append((scene_id, points))

    collisions: list[dict[str, Any]] = []
    for route_index, (first_id, first) in enumerate(routes):
        for second_id, second in routes[route_index + 1:]:
            for first_index, (a, b) in enumerate(zip(first, first[1:])):
                if math.dist(a, b) <= tolerance:
                    continue
                first_horizontal = abs(a[1] - b[1]) <= tolerance
                for second_index, (c, d) in enumerate(zip(second, second[1:])):
                    if math.dist(c, d) <= tolerance:
                        continue
                    second_horizontal = abs(c[1] - d[1]) <= tolerance
                    orientation = None
                    shared_start = shared_end = None
                    if first_horizontal and second_horizontal and abs(a[1] - c[1]) <= tolerance:
                        lo = max(min(a[0], b[0]), min(c[0], d[0]))
                        hi = min(max(a[0], b[0]), max(c[0], d[0]))
                        if hi - lo > max(tolerance, min_shared_in):
                            orientation, shared_start, shared_end = "horizontal", lo, hi
                    elif not first_horizontal and not second_horizontal and abs(a[0] - c[0]) <= tolerance:
                        lo = max(min(a[1], b[1]), min(c[1], d[1]))
                        hi = min(max(a[1], b[1]), max(c[1], d[1]))
                        if hi - lo > max(tolerance, min_shared_in):
                            orientation, shared_start, shared_end = "vertical", lo, hi
                    if orientation is not None:
                        collisions.append({
                            "wire_scene_id": first_id,
                            "other_wire_scene_id": second_id,
                            "segment_index": first_index,
                            "other_segment_index": second_index,
                            "orientation": orientation,
                            "shared_start_in": float(shared_start),
                            "shared_end_in": float(shared_end),
                            "shared_length_in": float(shared_end - shared_start),
                            "fixed_coordinate_in": float(a[1] if orientation == "horizontal" else a[0]),
                        })
    return collisions


def _native_wire_route_obstacles(wire: dict[str, Any], plan: dict[str, Any],
                                include_endpoint_ports: bool = False) \
        -> list[tuple[float, float, float, float]]:
    return [bbox for _, bbox in _native_wire_route_obstacle_info(
        wire, plan, include_endpoint_ports=include_endpoint_ports)]


def _native_interface_exit_obstacles(plan: dict[str, Any]) \
        -> list[tuple[str, tuple[float, float, float, float]]]:
    """Reserve a short outward corridor for each connected interface tag."""
    clearance_by_interface: dict[str, float] = {}
    for wire in plan.get("wires", []):
        clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
        for interface_id in (wire.get("source_interface_id"), wire.get("target_interface_id")):
            if interface_id:
                key = str(interface_id)
                clearance_by_interface[key] = max(clearance_by_interface.get(key, 0.0), clearance)
    result: list[tuple[str, tuple[float, float, float, float]]] = []
    half_width = 0.006
    for port in plan.get("ports", []):
        scene_id = str(port.get("scene_id", ""))
        if scene_id not in clearance_by_interface:
            continue
        side = str(port.get("side", ""))
        left, bottom, right, top = _rotated_bbox_page(
            float(port["center_x_page_in"]), float(port["center_y_page_in"]),
            float(port["width_in"]), float(port["height_in"]),
            float(port["rotation_deg"]))
        cx, cy = float(port["center_x_page_in"]), float(port["center_y_page_in"])
        length = max(0.08, clearance_by_interface[scene_id] + 0.012)
        if side == "right":
            bbox = (right, cy - half_width, right + length, cy + half_width)
        elif side == "left":
            bbox = (left - length, cy - half_width, left, cy + half_width)
        elif side == "top":
            bbox = (cx - half_width, top, cx + half_width, top + length)
        elif side == "bottom":
            bbox = (cx - half_width, bottom - length, cx + half_width, bottom)
        else:
            continue
        result.append(("interface_exit:" + scene_id, bbox))
    return result


def _native_wire_route_obstacle_info(wire: dict[str, Any], plan: dict[str, Any],
                                     include_endpoint_ports: bool = False) \
        -> list[tuple[str, tuple[float, float, float, float]]]:
    allowed = {str(value) for value in wire.get("allowed_obstacle_ids", [])}
    boxes: list[tuple[str, tuple[float, float, float, float]]] = []
    for obstacle in plan.get("obstacles", []):
        if str(obstacle.get("scene_id", "")) in allowed or obstacle.get("kind") == "interface":
            continue
        bbox = obstacle.get("bbox_page_in", [])
        if len(bbox) == 4:
            boxes.append((str(obstacle.get("scene_id", "")),
                          tuple(float(value) for value in bbox)))
    endpoint_ports = {str(wire.get("source_interface_id", "")),
                      str(wire.get("target_interface_id", ""))}
    for port in plan.get("ports", []):
        if not include_endpoint_ports and str(port.get("scene_id", "")) in endpoint_ports:
            continue
        boxes.append((str(port.get("scene_id", "")), tuple(_rotated_bbox_page(
            float(port["center_x_page_in"]), float(port["center_y_page_in"]),
            float(port["width_in"]), float(port["height_in"]),
            float(port["rotation_deg"])))))
    for scene_id, bbox in _native_interface_exit_obstacles(plan):
        interface_id = scene_id.removeprefix("interface_exit:")
        if interface_id not in endpoint_ports:
            boxes.append((scene_id, bbox))
    return boxes


def _route_clearance_boxes(points: list[list[float]], clearance: float = 0.005,
                           skip_start_in: float = 0.0, skip_end_in: float = 0.0) \
        -> list[tuple[float, float, float, float]]:
    """Return thin boxes around a route, optionally excluding shared endpoint stubs."""
    boxes = []
    lengths = [math.dist(a, b) for a, b in zip(points, points[1:])]
    total = sum(lengths)
    walked = 0.0
    for a, b, length in zip(points, points[1:], lengths):
        if length <= 1e-9:
            walked += length
            continue
        lo = max(0.0, min(1.0, (skip_start_in - walked) / length))
        from_end = total - walked - length
        hi = min(1.0, max(0.0, 1.0 - (skip_end_in - from_end) / length))
        walked += length
        if hi - lo <= 1e-8:
            continue
        x0, y0 = a[0] + (b[0] - a[0]) * lo, a[1] + (b[1] - a[1]) * lo
        x1, y1 = a[0] + (b[0] - a[0]) * hi, a[1] + (b[1] - a[1]) * hi
        boxes.append((min(x0, x1) - clearance, min(y0, y1) - clearance,
                      max(x0, x1) + clearance, max(y0, y1) + clearance))
    return boxes


def _routes_share_visible_segment(first: list[tuple[float, float]],
                                  second: list[tuple[float, float]],
                                  minimum: float = 0.12,
                                  tolerance: float = 1e-5) -> bool:
    """Detect collinear overlap that would visually merge distinct cables."""
    for a, b in zip(first, first[1:]):
        if math.dist(a, b) <= tolerance:
            continue
        first_horizontal = abs(a[1] - b[1]) <= tolerance
        for c, d in zip(second, second[1:]):
            if math.dist(c, d) <= tolerance:
                continue
            second_horizontal = abs(c[1] - d[1]) <= tolerance
            if first_horizontal and second_horizontal and abs(a[1] - c[1]) <= tolerance:
                if min(max(a[0], b[0]), max(c[0], d[0])) - max(min(a[0], b[0]), min(c[0], d[0])) > minimum:
                    return True
            elif not first_horizontal and not second_horizontal and abs(a[0] - c[0]) <= tolerance:
                if min(max(a[1], b[1]), max(c[1], d[1])) - max(min(a[1], b[1]), min(c[1], d[1])) > minimum:
                    return True
    return False


def _wire_shared_endpoint_clearance(current: dict[str, Any],
                                    prior: dict[str, Any],
                                    current_points: list[tuple[float, float]],
                                    prior_points: list[tuple[float, float]],
                                    clearance_in: float = 0.04) -> tuple[float, float]:
    current_ports = {str(current.get("source_interface_id", "")): current_points[0],
                     str(current.get("target_interface_id", "")): current_points[-1]}
    prior_ports = {str(prior.get("source_interface_id", "")): prior_points[0],
                   str(prior.get("target_interface_id", "")): prior_points[-1]}
    skip_start = skip_end = 0.0
    for port_id, point in current_ports.items():
        prior_point = prior_ports.get(port_id)
        if not port_id or prior_point is None or math.dist(point, prior_point) > 0.03:
            continue
        if math.dist(point, current_points[0]) <= 0.03:
            skip_start = max(skip_start, clearance_in)
        if math.dist(point, current_points[-1]) <= 0.03:
            skip_end = max(skip_end, clearance_in)
    return skip_start, skip_end


def _deconflict_native_wire_routes(page_root: ET.Element,
                                   plan: dict[str, Any],
                                   max_repairs: int = 120) -> list[dict[str, Any]]:
    """Iteratively move the later wire in each overlap around all other saved routes."""
    repairs: list[dict[str, Any]] = []
    wires = list(plan.get("wires", []))
    wire_by_id = {str(w.get("scene_id", "")): w for w in wires}
    order = {str(w.get("scene_id", "")): i for i, w in enumerate(wires)}
    ports = {str(p.get("scene_id", "")): p for p in plan.get("ports", [])}
    raw_bounds = plan.get("page_bounds_in")
    page_bounds = (tuple(float(value) for value in raw_bounds)
                   if isinstance(raw_bounds, (list, tuple)) and len(raw_bounds) == 4 else None)
    shapes = _page_shapes_by_scene_id(page_root)
    precomputed_route_target: str | None = None
    precomputed_route: tuple[list[list[float]], float, list[dict[str, Any]]] | None = None

    def route_signature(points: list[tuple[float, float]] | list[list[float]]) -> tuple[tuple[float, float], ...]:
        compact: list[tuple[float, float]] = []
        for raw_x, raw_y in points:
            point = (round(float(raw_x), 6), round(float(raw_y), 6))
            if compact and math.dist(compact[-1], point) <= 1e-6:
                continue
            if len(compact) >= 2:
                first, middle = compact[-2], compact[-1]
                if ((abs(first[0] - middle[0]) <= 1e-6 and
                     abs(middle[0] - point[0]) <= 1e-6) or
                    (abs(first[1] - middle[1]) <= 1e-6 and
                     abs(middle[1] - point[1]) <= 1e-6)):
                    compact[-1] = point
                    continue
            compact.append(point)
        return tuple(compact)

    for _ in range(max_repairs):
        precomputed_route_target = None
        precomputed_route = None
        shared = _native_wire_shared_segment_collisions(page_root, plan)
        interfaces = _native_wire_interface_collisions(page_root, plan)
        frames = _native_wire_obstacle_collisions(page_root, plan)
        if not shared and not interfaces and not frames:
            return repairs
        if shared:
            collision = shared[0]
            conflict_kind = "shared_wire"
            target_candidates = sorted({str(collision["wire_scene_id"]),
                                        str(collision["other_wire_scene_id"])},
                                       key=lambda value: order.get(value, -1), reverse=True)
            target_id = target_candidates[0]
        elif interfaces:
            collision = interfaces[0]
            conflict_kind = "interface"
            target_id = str(collision["wire_scene_id"])
        else:
            collision = frames[0]
            conflict_kind = "frame"
            target_id = str(collision["wire_scene_id"])
            target_candidates = [target_id]

        # A shared cable corridor can block one endpoint completely. Check both
        # choices cheaply at the interface exits, then route only the feasible
        # side. The full path search remains in the common repair code below.
        shared_candidate_errors: list[str] = []
        if conflict_kind == "shared_wire":
            for candidate_id in target_candidates:
                candidate_wire = wire_by_id.get(candidate_id)
                partner_id = (str(collision["other_wire_scene_id"])
                              if candidate_id == str(collision["wire_scene_id"])
                              else str(collision["wire_scene_id"]))
                partner_wire = wire_by_id.get(partner_id)
                candidate_safe = re.sub(r"[^A-Za-z0-9_]", "_", candidate_id)
                partner_safe = re.sub(r"[^A-Za-z0-9_]", "_", partner_id)
                candidate_shape = shapes.get(candidate_id) or shapes.get("wire_" + candidate_safe)
                partner_shape = shapes.get(partner_id) or shapes.get("wire_" + partner_safe)
                if not all((candidate_wire, partner_wire, candidate_shape is not None,
                            partner_shape is not None)):
                    shared_candidate_errors.append(f"{candidate_id}: missing wire/shape")
                    continue
                candidate_points = _native_wire_route_page_points(candidate_shape)
                partner_points = _native_wire_route_page_points(partner_shape)
                candidate_source = ports.get(str(candidate_wire.get("source_interface_id", "")))
                candidate_target = ports.get(str(candidate_wire.get("target_interface_id", "")))
                if not candidate_source or not candidate_target:
                    shared_candidate_errors.append(f"{candidate_id}: missing endpoint interface")
                    continue
                candidate_source = {**candidate_source,
                                    "side": candidate_wire.get("source_side") or candidate_source.get("side")}
                candidate_target = {**candidate_target,
                                    "side": candidate_wire.get("target_side") or candidate_target.get("side")}
                if candidate_source.get("side") not in ("left", "right", "top", "bottom") or \
                        candidate_target.get("side") not in ("left", "right", "top", "bottom"):
                    shared_candidate_errors.append(f"{candidate_id}: missing endpoint side")
                    continue
                candidate_clearance = max(0.04, float(candidate_wire.get(
                    "requested_route_clearance_in", candidate_wire.get("route_clearance_in", 0.06))))
                candidate_blockers = _native_wire_route_obstacle_info(
                    candidate_wire, plan, include_endpoint_ports=True)
                skip_start, skip_end = _wire_shared_endpoint_clearance(
                    candidate_wire, partner_wire, candidate_points, partner_points)
                candidate_blockers.extend((f"wire:{partner_id}", bbox) for bbox in _route_clearance_boxes(
                    [[float(point[0]), float(point[1])] for point in partner_points],
                    # The route search adds its candidate clearance to each
                    # obstacle. Keep only the rendered wire half-width here,
                    # or the requested separation is counted twice.
                    clearance=0.005,
                    skip_start_in=skip_start, skip_end_in=skip_end))
                try:
                    candidate_route = _orthogonal_route_with_endpoint_clearance_search(
                        candidate_points[0], candidate_points[-1], candidate_source,
                        str(candidate_wire.get("source_interface_id", "")),
                        candidate_target,
                        str(candidate_wire.get("target_interface_id", "")),
                        candidate_blockers, candidate_clearance, bounds=page_bounds)
                    target_id = candidate_id
                    precomputed_route_target = candidate_id
                    precomputed_route = candidate_route
                    break
                except ValueError as exc:
                    shared_candidate_errors.append(f"{candidate_id}: {exc}")
            else:
                # Keep the preferred candidate for a detailed failure below;
                # the error will include which interface exits have no lane.
                target_id = target_candidates[0]
        wire = wire_by_id.get(target_id)
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", target_id)
        shape = shapes.get(target_id) or shapes.get("wire_" + safe_id)
        if wire is None or shape is None:
            raise ValueError(f"Cannot auto-separate overlapping wire {target_id}.")
        points = _native_wire_route_page_points(shape)
        if len(points) < 2:
            raise ValueError(f"Cannot auto-separate wire {target_id}: no saved route points.")
        source = ports.get(str(wire.get("source_interface_id", "")))
        target = ports.get(str(wire.get("target_interface_id", "")))
        if source is None or target is None:
            raise ValueError(f"Cannot auto-separate wire {target_id}: endpoint interface is missing.")
        source = {**source, "side": wire.get("source_side") or source.get("side")}
        target = {**target, "side": wire.get("target_side") or target.get("side")}
        if source.get("side") not in ("left", "right", "top", "bottom") or \
                target.get("side") not in ("left", "right", "top", "bottom"):
            raise ValueError(f"Cannot auto-separate wire {target_id}: endpoint side is missing.")
        clearance = max(0.04, float(wire.get("requested_route_clearance_in",
                                             wire.get("route_clearance_in", 0.06))))
        start, end = points[0], points[-1]
        route_obstacle_info = _native_wire_route_obstacle_info(
            wire, plan, include_endpoint_ports=True)
        static_route_obstacle_info = list(route_obstacle_info)
        protected_wire_ids: set[str] = set()
        if conflict_kind == "shared_wire":
            shared_wire_id = str(collision["other_wire_scene_id"])
            if shared_wire_id == target_id:
                shared_wire_id = str(collision["wire_scene_id"])
            protected_wire_ids.add(shared_wire_id)
        wire_route_obstacle_info: list[tuple[str, tuple[float, float, float, float]]] = []
        for other in wires:
            other_id = str(other.get("scene_id", ""))
            if other_id == target_id:
                continue
            if conflict_kind == "shared_wire" and other_id not in protected_wire_ids:
                continue
            other_shape = shapes.get(other_id) or shapes.get("wire_" + re.sub(r"[^A-Za-z0-9_]", "_", other_id))
            if other_shape is None:
                continue
            other_points = _native_wire_route_page_points(other_shape)
            skip_start, skip_end = _wire_shared_endpoint_clearance(wire, other, points, other_points)
            wire_route_obstacle_info.extend((f"wire:{other_id}", bbox) for bbox in _route_clearance_boxes(
                [[float(p[0]), float(p[1])] for p in other_points],
                # The route solver expands these physical wire bounds by the
                # active clearance candidate. Do not inflate them by the
                # requested clearance a second time.
                clearance=0.005,
                skip_start_in=skip_start, skip_end_in=skip_end))
        route_obstacle_info.extend(wire_route_obstacle_info)

        def find_repair_route(blockers: list[tuple[str, tuple[float, float, float, float]]]
                              ) -> tuple[list[list[float]], float, list[dict[str, Any]]]:
            return _orthogonal_route_with_endpoint_clearance_search(
                start, end, source, str(wire.get("source_interface_id", "")),
                target, str(wire.get("target_interface_id", "")), blockers,
                requested_clearance=clearance, bounds=page_bounds)

        used_wire_fallback = False
        try:
            if precomputed_route_target == target_id and precomputed_route is not None:
                route, used, attempts = precomputed_route
            else:
                route, used, attempts = find_repair_route(route_obstacle_info)
        except ValueError as primary_exc:
            if conflict_kind == "shared_wire":
                # Dropping the partner-wire reservation would recreate the
                # same merged cable and cause repair cycles. Treat separation
                # as mandatory and fail with the exact edge pair if no lane is
                # available in the current layout.
                partner_id = (str(collision.get("wire_scene_id"))
                              if target_id == str(collision.get("other_wire_scene_id"))
                              else str(collision.get("other_wire_scene_id")))
                raise ValueError(f"Cannot separate visually merged wires {target_id} and "
                                 f"{partner_id}; endpoint checks={shared_candidate_errors}; "
                                 f"route={primary_exc}") from primary_exc
            # Previously routed cables are helpful clearance obstacles, but a
            # dense bundle can form a closed wall around the next endpoint.
            # Keep object, element, text and interface obstacles hard; retry
            # without cable reservations. The next repair pass still detects
            # and separates collinear shared wire segments.
            try:
                route, used, attempts = find_repair_route(
                    static_route_obstacle_info)
                used_wire_fallback = True
            except ValueError as fallback_exc:
                def blockers(point: tuple[float, float]) -> list[str]:
                    return [scene_id for scene_id, (left, bottom, right, top) in route_obstacle_info
                            if left-clearance < point[0] < right+clearance and
                            bottom-clearance < point[1] < top+clearance]
                raise ValueError(f"Automatic route repair for {target_id} failed; "
                                 f"source={start}, target={end}, "
                                 f"source_blockers={blockers(tuple(start))}, "
                                 f"target_blockers={blockers(tuple(end))}; "
                                 f"with_wire_obstacles={primary_exc}; "
                                 f"without_wire_obstacles={fallback_exc}") from fallback_exc
        if (route_signature(points) == route_signature(route) and
                used >= float(wire.get("route_clearance_in", used)) - 1e-9):
            raise ValueError(
                f"Automatic wire conflict repair made no progress for {target_id}; "
                f"conflict_kind={conflict_kind}; conflict="
                f"{json.dumps(collision, ensure_ascii=False)}; route remains unchanged.")
        _write_native_wire_route_page_points(shape, route)
        wire["requested_route_clearance_in"] = clearance
        wire["route_clearance_in"] = used
        repairs.append({"scene_id": target_id, "conflict_kind": conflict_kind,
                        "conflict": collision,
                        "requested_clearance_in": clearance, "used_clearance_in": used,
                        "wire_obstacle_fallback": used_wire_fallback,
                        "attempts": attempts})
    remaining = {"shared_segments": _native_wire_shared_segment_collisions(page_root, plan),
                 "interfaces": _native_wire_interface_collisions(page_root, plan),
                 "frames": _native_wire_obstacle_collisions(page_root, plan)}
    if any(remaining.values()):
        raise ValueError("Automatic wire conflict repair did not converge: " +
                         json.dumps(remaining, ensure_ascii=False))
    return repairs


def _parallel_route_endpoints(first: list[tuple[float, float]],
                              second: list[list[float]], tolerance: float = 0.6) -> bool:
    if len(first) < 2 or len(second) < 2:
        return False
    direct = (math.dist(first[0], second[0]) <= tolerance and
              math.dist(first[-1], second[-1]) <= tolerance)
    reverse = (math.dist(first[0], second[-1]) <= tolerance and
               math.dist(first[-1], second[0]) <= tolerance)
    return direct or reverse


def _native_wire_route_needs_reroute(shape: ET.Element, wire: dict[str, Any],
                                     plan: dict[str, Any]) -> bool:
    points = _native_wire_route_page_points(shape)
    raw_bounds = plan.get("page_bounds_in")
    if isinstance(raw_bounds, (list, tuple)) and len(raw_bounds) == 4:
        left, bottom, right, top = (float(value) for value in raw_bounds)
        if any(x < left - 1e-8 or y < bottom - 1e-8 or
               x > right + 1e-8 or y > top + 1e-8 for x, y in points):
            return True
    allowed = {str(value) for value in wire.get("allowed_obstacle_ids", [])}
    clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
    for obstacle in plan.get("obstacles", []):
        if str(obstacle.get("scene_id", "")) in allowed or obstacle.get("kind") == "interface":
            continue
        left, bottom, right, top = (float(value) for value in obstacle["bbox_page_in"])
        bbox = (left - clearance, bottom - clearance,
                right + clearance, top + clearance)
        if any(_segment_enters_bbox(a, b, bbox) for a, b in zip(points, points[1:])):
            return True
    endpoint_ports = {str(wire.get("source_interface_id", "")),
                      str(wire.get("target_interface_id", ""))}
    for port in plan.get("ports", []):
        bbox = _rotated_bbox_page(
            float(port["center_x_page_in"]), float(port["center_y_page_in"]),
            float(port["width_in"]), float(port["height_in"]),
            float(port["rotation_deg"]))
        port_id = str(port.get("scene_id", ""))
        is_source = port_id == str(wire.get("source_interface_id", ""))
        is_target = port_id == str(wire.get("target_interface_id", ""))
        if not (is_source or is_target):
            bbox = [bbox[0] - clearance, bbox[1] - clearance,
                    bbox[2] + clearance, bbox[3] + clearance]
        else:
            side = str(port.get("side", ""))
            left, bottom, right, top = bbox
            for index, (a, b) in enumerate(zip(points, points[1:])):
                terminal_ok = False
                if is_source and index == 0 and len(points) > 1:
                    terminal_ok = ((side == "right" and a[0] >= right - 0.03 and b[0] > a[0] + 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "left" and a[0] <= left + 0.03 and b[0] < a[0] - 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "top" and a[1] >= top - 0.03 and b[1] > a[1] + 0.005 and abs(b[0]-a[0]) < 0.03) or
                                   (side == "bottom" and a[1] <= bottom + 0.03 and b[1] < a[1] - 0.005 and abs(b[0]-a[0]) < 0.03))
                if is_target and index == len(points) - 2:
                    terminal_ok = ((side == "right" and b[0] >= right - 0.03 and a[0] > b[0] + 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "left" and b[0] <= left + 0.03 and a[0] < b[0] - 0.005 and abs(b[1]-a[1]) < 0.03) or
                                   (side == "top" and b[1] >= top - 0.03 and a[1] > b[1] + 0.005 and abs(b[0]-a[0]) < 0.03) or
                                   (side == "bottom" and b[1] <= bottom + 0.03 and a[1] < b[1] - 0.005 and abs(b[0]-a[0]) < 0.03))
                if terminal_ok:
                    continue
                if _segment_enters_bbox(a, b, bbox):
                    return True
            continue
        if any(_segment_enters_bbox(a, b, bbox) for a, b in zip(points, points[1:])):
            return True
    for exit_scene_id, exit_bbox in _native_interface_exit_obstacles(plan):
        port_scene_id = exit_scene_id.removeprefix("interface_exit:")
        if port_scene_id in endpoint_ports:
            continue
        bbox = (exit_bbox[0] - clearance, exit_bbox[1] - clearance,
                exit_bbox[2] + clearance, exit_bbox[3] + clearance)
        if any(_segment_enters_bbox(a, b, bbox) for a, b in zip(points, points[1:])):
            return True
    return False


def _native_wire_obstacle_collisions(page_root: ET.Element,
                                     plan: dict[str, Any]) -> list[dict[str, str]]:
    shapes = _page_shapes_by_scene_id(page_root)
    obstacles = plan.get("obstacles", [])
    collisions: list[dict[str, str]] = []
    for wire in plan.get("wires", []):
        scene_id = str(wire["scene_id"])
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
        shape = shapes.get(scene_id) or shapes.get("wire_" + safe_id)
        if shape is None:
            continue
        points = _native_wire_route_page_points(shape)
        allowed = {str(value) for value in wire.get("allowed_obstacle_ids", [])}
        clearance = max(0.0, float(wire.get("route_clearance_in", 0.06)))
        for obstacle in obstacles:
            obstacle_id = str(obstacle.get("scene_id", ""))
            if obstacle_id in allowed or obstacle.get("kind") == "interface":
                continue
            left, bottom, right, top = (float(value) for value in obstacle["bbox_page_in"])
            box = (left - clearance, bottom - clearance,
                   right + clearance, top + clearance)
            if any(_segment_enters_bbox(a, b, box) for a, b in zip(points, points[1:])):
                collisions.append({"wire_scene_id": scene_id, "obstacle_scene_id": obstacle_id})
    return collisions
    return {"removed_temporary_shape_count": removed_shapes,
            "transferred_wire_route_count": len(route_vertices), "route_vertex_counts": route_vertices}


def _bbox(obj: dict[str, Any]) -> tuple[float, float, float, float]:
    x, y = float(obj["pin_x"]), float(obj["pin_y"])
    w, h = float(obj["width"]), float(obj["height"])
    return x - w / 2, y - h / 2, x + w / 2, y + h / 2


def _group_local_box_to_page(group: dict[str, Any], box: tuple[float, float, float, float]) -> list[float]:
    left, bottom, right, top = box
    pin_x, pin_y = float(group["pin_x"]), float(group["pin_y"])
    width, height = float(group["width"]), float(group["height"])
    angle = math.radians(float(group.get("angle", 0)))
    points = []
    for x, y in ((left, bottom), (left, top), (right, bottom), (right, top)):
        dx, dy = x - width / 2, y - height / 2
        points.append((pin_x + dx * math.cos(angle) - dy * math.sin(angle),
                       pin_y + dx * math.sin(angle) + dy * math.cos(angle)))
    return [min(p[0] for p in points), min(p[1] for p in points),
            max(p[0] for p in points), max(p[1] for p in points)]


def _rotated_bbox_page(center_x: float, center_y: float, width: float,
                       height: float, angle_deg: float) -> list[float]:
    angle = math.radians(angle_deg)
    half_x = abs(math.cos(angle)) * width / 2 + abs(math.sin(angle)) * height / 2
    half_y = abs(math.sin(angle)) * width / 2 + abs(math.cos(angle)) * height / 2
    return [center_x - half_x, center_y - half_y, center_x + half_x, center_y + half_y]


def _rgb_from_formula(value: str | None) -> list[int]:
    match = re.search(r"RGB\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", value or "", re.I)
    return [int(match.group(i)) for i in range(1, 4)] if match else [51, 51, 51]


def _pattern(value: str | None) -> int:
    match = re.search(r"-?\d+", value or "")
    return int(match.group(0)) if match else 1


@mcp.tool()
def inspect_style_template(template_path: str = str(DEFAULT_TEMPLATE)) -> dict[str, Any]:
    """Inspect native interface and wire masters in a local VSSX/VSDX style source."""
    path = _path(template_path, extensions=(".vssx", ".vsdx"))
    app = stencil = doc = None
    with _COM_LOCK:
        try:
            app = _start_visio()
            doc = _open(app, path, read_only=True)
            wanted = (INTERFACE_MASTER, RED_MASTER, GREEN_MASTER)
            masters = []
            for name in wanted:
                try:
                    masters.append(_master_info(doc.Masters.ItemU(name)))
                except Exception as exc:
                    masters.append({"name": name, "available": False, "note": str(exc)})
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
            return {"template_path": str(path), "template_sha256": digest, "masters": masters,
                    "local_only": True, "read_only": True}
        finally:
            _close(doc)
            _quit(app)


@mcp.tool()
def create_style_plan(manifest_path: str, output_plan_path: str, source_vsdx: str,
                       interface_span_in: float | None = None,
                       interface_thickness_in: float | None = None,
                       cloud_frame_margin_in: float = 0.09,
                       template_path: str = str(DEFAULT_TEMPLATE),
                       route_manifest_path: str | None = None) -> dict[str, Any]:
    """Build a route-preserving plan from a manifest and its source VSDX."""
    manifest_file = _path(manifest_path, extensions=(".json",))
    output_file = _path(output_plan_path, extensions=(".json",), must_exist=False)
    template_file = _path(template_path, extensions=(".vssx", ".vsdx"))
    source_file = _path(source_vsdx, extensions=(".vsdx",))
    if output_file.exists():
        raise FileExistsError(output_file)
    if not (0.02 <= cloud_frame_margin_in <= 0.5):
        raise ValueError("Cloud frame margin must be between 0.02 and 0.5 inches.")

    source = _unwrap_manifest(json.loads(manifest_file.read_text(encoding="utf-8-sig")))
    route_points_by_scene: dict[str, list[list[float]]] = {}
    if route_manifest_path:
        route_file = _path(route_manifest_path, extensions=(".json",))
        route_data = json.loads(route_file.read_text(encoding="utf-8-sig"))
        route_edges: list[dict[str, Any]] = []
        if isinstance(route_data.get("pages"), list):
            for route_page in route_data["pages"]:
                route_edges.extend(route_page.get("edges", []))
        route_edges.extend(route_data.get("edges", []))
        for route in route_edges:
            route_id = str(route.get("scene_id") or route.get("id") or "")
            points = route.get("route_points_page_in") or route.get("route_points")
            if not route_id or not isinstance(points, list) or len(points) < 2:
                continue
            scene_id = route_id if route_id.startswith("wire_") else "wire_" + route_id
            route_points_by_scene[scene_id] = [[float(point[0]), float(point[1])] for point in points]
    objects = source["objects"]
    placeholder_sizes = [(float(o.get("width", 0)), float(o.get("height", 0)))
                         for o in objects if str(o.get("scene_id", "")).startswith("port_")]
    if not placeholder_sizes:
        raise ValueError("The source manifest has no interface placeholders to size the native masters.")
    spans = sorted(max(w, h) for w, h in placeholder_sizes)
    thicknesses = sorted(min(w, h) for w, h in placeholder_sizes)
    midpoint = len(placeholder_sizes) // 2
    derived_span = (spans[midpoint] if len(spans) % 2 else (spans[midpoint - 1] + spans[midpoint]) / 2)
    derived_thickness = (thicknesses[midpoint] if len(thicknesses) % 2 else
                         (thicknesses[midpoint - 1] + thicknesses[midpoint]) / 2)
    interface_span_in = derived_span if interface_span_in is None else float(interface_span_in)
    interface_thickness_in = (derived_thickness if interface_thickness_in is None
                              else float(interface_thickness_in))
    if not (0.03 <= interface_span_in <= 1.25 and 0.01 <= interface_thickness_in <= 0.25):
        raise ValueError("Interface dimensions are outside safe drawing ranges.")
    by_scene = {str(o.get("scene_id")): o for o in objects if o.get("scene_id")}
    by_parent: dict[str, list[dict[str, Any]]] = {}
    for obj in objects:
        parent = obj.get("parent_group_id")
        if parent:
            by_parent.setdefault(str(parent), []).append(obj)
    clouds: dict[str, dict[str, Any]] = {}
    ports: list[dict[str, Any]] = []
    port_endpoint: dict[str, tuple[str, dict[str, Any]]] = {}
    wires: list[dict[str, Any]] = []
    connector_objects = [o for o in objects if o.get("type") == "connector"]
    port_anchor_page: dict[str, tuple[float, float]] = {}
    anchor_app = anchor_doc = None
    with _COM_LOCK:
        try:
            anchor_app = _start_visio()
            anchor_doc = _open(anchor_app, source_file, read_only=True)
            anchor_page = anchor_doc.Pages.ItemU(str(source.get("page_name", "Replica")))
            for connector in connector_objects:
                con = connector.get("connection_summary") or {}
                start_id, end_id = con.get("from_scene_id"), con.get("to_scene_id")
                shape = _find_shape(anchor_page, int(connector["visio_shape_id"]))
                start = (float(shape.CellsU("BeginX").ResultIU),
                         float(shape.CellsU("BeginY").ResultIU))
                end = (float(shape.CellsU("EndX").ResultIU),
                       float(shape.CellsU("EndY").ResultIU))
                if start_id:
                    port_anchor_page[str(start_id)] = start
                if end_id:
                    port_anchor_page[str(end_id)] = end
        finally:
            _close(anchor_doc)
            _quit(anchor_app)

    for group_scene, members in by_parent.items():
        group = by_scene.get(group_scene)
        if not group or group.get("type") != "group":
            continue
        group_shape_id = int(group["visio_shape_id"])
        cloud_member = next((x for x in members if x.get("type") == "ellipse" and
                             str(x.get("scene_id", "")).startswith("cloud_")), None)
        frame_member = next((x for x in members if str(x.get("scene_id", "")).startswith("frame_")), None)
        is_cloud = cloud_member is not None and group_scene.startswith("grp_cloud_")
        if is_cloud:
            left, bottom, right, top = _bbox(cloud_member)
            source_edge_box = (left, bottom, right, top)
            box = (left - cloud_frame_margin_in, bottom - cloud_frame_margin_in,
                   right + cloud_frame_margin_in, top + cloud_frame_margin_in)
            page_box = _group_local_box_to_page(group, box)
            frame_page_box = page_box
            frame_id = "style_frame_" + str(cloud_member["scene_id"])
            clouds[group_scene] = {"scene_id": frame_id, "parent_group_scene_id": group_scene,
                                   "parent_shape_id": group_shape_id, "bbox_local_in": list(box),
                                   "bbox_page_in": page_box,
                                   "line_rgb": [33, 163, 102], "line_width_in": 0.0208333333333,
                                   "line_pattern": 2}
        elif frame_member:
            box = _bbox(frame_member)
            source_edge_box = box
            frame_page_box = _group_local_box_to_page(group, box)
        else:
            continue

        for port in members:
            scene = str(port.get("scene_id", ""))
            if not scene.startswith("port_"):
                continue
            pl, pb, pr, pt = _bbox(port)
            distances = {
                "left": abs(pr - source_edge_box[0]), "right": abs(pl - source_edge_box[2]),
                "bottom": abs(pt - source_edge_box[1]), "top": abs(pb - source_edge_box[3]),
            }
            side = min(distances, key=distances.get)
            if distances[side] > 0.035:
                raise ValueError(f"Port {scene} does not touch its frame/ellipse edge; closest edge delta={distances[side]:.3f} in.")
            # Place each new port wholly outside the owner's green dashed
            # rectangle. Its inner edge touches that rectangle exactly; the
            # cable connection point sits on the opposite, outward edge.
            x, y = float(port["pin_x"]), float(port["pin_y"])
            span, thick = float(interface_span_in), float(interface_thickness_in)
            if side == "left":
                x = box[0] - span / 2
                connection_point = "X4"
                base_angle = 0
            elif side == "right":
                x = box[2] + span / 2
                connection_point = "X2"
                base_angle = 0
            elif side == "bottom":
                y = box[1] - span / 2
                connection_point = "X4"
                base_angle = 90
            else:
                y = box[3] + span / 2
                connection_point = "X2"
                base_angle = 90
            group_angle_deg = float(group.get("angle", 0))
            angle = base_angle + group_angle_deg
            group_angle = math.radians(float(group.get("angle", 0)))
            if scene not in port_anchor_page:
                raise ValueError(f"No existing connector endpoint was found for interface {scene} in source VSDX.")
            source_anchor_x, source_anchor_y = port_anchor_page[scene]
            dx, dy = x - float(group["width"]) / 2, y - float(group["height"]) / 2
            page_x = float(group["pin_x"]) + dx * math.cos(group_angle) - dy * math.sin(group_angle)
            page_y = float(group["pin_y"]) + dx * math.sin(group_angle) + dy * math.cos(group_angle)
            if side in ("left", "right"):
                outward_x = (-1 if side == "left" else 1) * math.cos(group_angle)
                outward_y = (-1 if side == "left" else 1) * math.sin(group_angle)
            else:
                outward_x = (-1 if side == "bottom" else 1) * -math.sin(group_angle)
                outward_y = (-1 if side == "bottom" else 1) * math.cos(group_angle)
            anchor_x = page_x + outward_x * span / 2
            anchor_y = page_y + outward_y * span / 2
            contact_error = (abs((x + span / 2) - box[0]) if side == "left" else
                             abs((x - span / 2) - box[2]) if side == "right" else
                             abs((y + span / 2) - box[1]) if side == "bottom" else
                             abs((y - span / 2) - box[3]))
            tangent_margin = (min(y - thick / 2 - box[1], box[3] - (y + thick / 2))
                              if side in ("left", "right") else
                              min(x - thick / 2 - box[0], box[2] - (x + thick / 2)))
            ports.append({"scene_id": scene, "old_shape_id": int(port["visio_shape_id"]),
                          "parent_shape_id": group_shape_id, "parent_group_scene_id": group_scene,
                          "center_x_local_in": x, "center_y_local_in": y,
                          "center_x_page_in": page_x, "center_y_page_in": page_y,
                          "width_in": span, "height_in": thick, "rotation_deg": angle,
                          "side": side, "connection_point": connection_point,
                          "frame_box_local_in": list(box), "frame_contact_error_in": contact_error,
                          "frame_tangent_margin_in": tangent_margin,
                          "frame_bbox_page_in": frame_page_box,
                          "anchor_x_page_in": anchor_x, "anchor_y_page_in": anchor_y,
                          "source_anchor_x_page_in": source_anchor_x,
                          "source_anchor_y_page_in": source_anchor_y,
                          "endpoint_alignment": "outer_edge_of_frame_touching_interface", "line_rgb": [51, 51, 51]})
            port_endpoint[scene] = (group_scene, port)

    for connector in connector_objects:
        scene = str(connector["scene_id"])
        con = connector.get("connection_summary") or {}
        start_id, end_id = con.get("from_scene_id"), con.get("to_scene_id")
        if start_id not in port_endpoint or end_id not in port_endpoint:
            raise ValueError(f"Connector {scene} does not terminate on two recognized interface placeholders.")
        rgb = _rgb_from_formula((connector.get("line_style") or {}).get("color_formula"))
        a, b = port_endpoint[start_id], port_endpoint[end_id]
        for port in ports:
            if port["scene_id"] in (start_id, end_id):
                port["line_rgb"] = list(rgb)
        master = RED_MASTER if sum((rgb[i] - 217 if i == 0 else rgb[i] - 75) ** 2 for i in range(3)) <= sum((rgb[i] - 33 if i == 0 else rgb[i] - 163 if i == 1 else rgb[i] - 102) ** 2 for i in range(3)) else GREEN_MASTER
        line_style = connector.get("line_style") or {}
        wires.append({"scene_id": scene, "old_shape_id": int(connector["visio_shape_id"]),
                      "start_port_scene_id": start_id, "end_port_scene_id": end_id,
                      "master_name": master, "line_rgb": rgb,
                      "line_weight_pt": max(0.25, float(line_style.get("weight_in", 0.0173611111111)) * 72),
                      "line_pattern": _pattern(line_style.get("pattern_formula")),
                      "drop_x_page_in": float(connector["pin_x"]),
                      "drop_y_page_in": float(connector["pin_y"]),
                      **({"route_points_page_in": route_points_by_scene[scene]}
                         if scene in route_points_by_scene else {})})

    for port in ports:
        if port["line_rgb"] == [51, 51, 51]:
            port["line_rgb"] = [33, 33, 33]

    page = source.get("page_name", "Replica")
    plan = {"page_name": page, "source_vsdx": str(source_file),
            "template_masters": {"interface": INTERFACE_MASTER,
            "red_wire": RED_MASTER, "green_wire": GREEN_MASTER},
            "ports": ports, "wires": wires,
            "cloud_frames": list(clouds.values()),
            "summary": {"ports": len(ports), "wires": len(wires), "cloud_frames": len(clouds)}}
    plan["summary"]["explicit_routes"] = sum(1 for wire in wires if wire.get("route_points_page_in"))
    output_file.parent.mkdir(parents=True, exist_ok=True)
    temp = output_file.with_name(output_file.stem + ".pending.json")
    temp.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(output_file)
    return {"plan_path": str(output_file), "template_path": str(template_file),
            "summary": plan["summary"], "interface_span_in": interface_span_in,
            "interface_thickness_in": interface_thickness_in,
            "cloud_frame_margin_in": cloud_frame_margin_in}


def _external_anchor(shape: Any, side: str) -> Any:
    candidates: list[tuple[float, Any]] = []
    pinx = float(shape.CellsU("PinX").ResultIU)
    piny = float(shape.CellsU("PinY").ResultIU)
    width = float(shape.CellsU("Width").ResultIU)
    height = float(shape.CellsU("Height").ResultIU)
    # ShapeSheet ResultIU for Angle is already in radians. Converting it again
    # leaves rotated interface tags almost unrotated and makes top/bottom
    # connectors glue to their side midpoint instead of the outward endpoint.
    angle = float(shape.CellsU("Angle").ResultIU)
    for name in ("X2", "X4"):
        cell = shape.CellsU(f"Connections.{name}")
        suffix = name[1:]
        x = float(shape.CellsU(f"Connections.{name}").ResultIU)
        y = float(shape.CellsU(f"Connections.Y{suffix}").ResultIU)
        dx, dy = x - width / 2, y - height / 2
        px = pinx + dx * math.cos(angle) - dy * math.sin(angle)
        py = piny + dx * math.sin(angle) + dy * math.cos(angle)
        key = px if side == "right" else -px if side == "left" else py if side == "top" else -py
        candidates.append((key, cell))
    if not candidates:
        raise ValueError("The imported interface master must expose Connections.X2 and Connections.X4.")
    return max(candidates, key=lambda x: x[0])[1]


def _bbox4(value: Any, field: str) -> tuple[float, float, float, float]:
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        raise ValueError(f"{field} must be [left, bottom, right, top] in page inches.")
    left, bottom, right, top = (float(v) for v in value)
    if not all(math.isfinite(v) for v in (left, bottom, right, top)) or right <= left or top <= bottom:
        raise ValueError(f"{field} must have finite, positive page bounds.")
    return left, bottom, right, top


def _resize_page_to_scene(page: Any, elements: list[dict[str, Any]],
                          objects: list[dict[str, Any]],
                          links: list[dict[str, Any]],
                          annotations: list[dict[str, Any]],
                          margin_in: float = 0.5) -> dict[str, float]:
    """Fit the active page to the complete editable scene and keep every shape on-page."""
    boxes: list[tuple[float, float, float, float]] = []

    def add_box(value: Any, field: str) -> None:
        if value is not None:
            boxes.append(_bbox4(value, field))

    for obj in objects:
        add_box(obj.get("bbox_page_in"), f"object {obj.get('scene_id')} bbox_page_in")
        add_box(obj.get("title_bbox_page_in"), f"object {obj.get('scene_id')} title_bbox_page_in")
    for element in elements:
        scene_id = element.get("scene_id")
        frame = _bbox4(element.get("element_frame_bbox_page_in"),
                       f"element {scene_id} element_frame_bbox_page_in")
        boxes.append(frame)
        add_box(element.get("icon_bbox_page_in"), f"element {scene_id} icon_bbox_page_in")
        add_box(element.get("label_bbox_page_in"), f"element {scene_id} label_bbox_page_in")
        left, bottom, right, top = frame
        for interface in element.get("interfaces", []):
            side = str(interface.get("side", "right"))
            span = float(interface.get("width_in", 0.0))
            thickness = float(interface.get("height_in", 0.0))
            offset = float(interface.get("offset_in", 0.0))
            if side in ("left", "right"):
                cx = left - span / 2 if side == "left" else right + span / 2
                cy = (bottom + top) / 2 + offset
                boxes.append((cx - span / 2, cy - thickness / 2,
                              cx + span / 2, cy + thickness / 2))
            else:
                cx = (left + right) / 2 + offset
                cy = bottom - span / 2 if side == "bottom" else top + span / 2
                boxes.append((cx - thickness / 2, cy - span / 2,
                              cx + thickness / 2, cy + span / 2))
    for link in links:
        for point in link.get("route_points_page_in", []):
            if isinstance(point, (list, tuple)) and len(point) == 2:
                x, y = float(point[0]), float(point[1])
                boxes.append((x, y, x, y))
    for annotation in annotations:
        add_box(annotation.get("bbox_page_in"),
                f"annotation {annotation.get('scene_id')} bbox_page_in")
    if not boxes:
        width = float(page.PageSheet.CellsU("PageWidth").ResultIU)
        height = float(page.PageSheet.CellsU("PageHeight").ResultIU)
        return {"page_width_in": width, "page_height_in": height,
                "page_offset_x_in": 0.0, "page_offset_y_in": 0.0}

    min_x = min(box[0] for box in boxes)
    min_y = min(box[1] for box in boxes)
    max_x = max(box[2] for box in boxes)
    max_y = max(box[3] for box in boxes)
    offset_x = max(0.0, margin_in - min_x)
    offset_y = max(0.0, margin_in - min_y)

    def shift_box(item: dict[str, Any], key: str) -> None:
        value = item.get(key)
        if value is not None:
            item[key] = [float(value[0]) + offset_x,
                         float(value[1]) + offset_y,
                         float(value[2]) + offset_x,
                         float(value[3]) + offset_y]

    for obj in objects:
        shift_box(obj, "bbox_page_in")
        shift_box(obj, "title_bbox_page_in")
    for element in elements:
        shift_box(element, "element_frame_bbox_page_in")
        shift_box(element, "icon_bbox_page_in")
        shift_box(element, "label_bbox_page_in")
    for link in links:
        link["route_points_page_in"] = [
            [float(point[0]) + offset_x, float(point[1]) + offset_y]
            for point in link.get("route_points_page_in", [])
        ]
    for annotation in annotations:
        shift_box(annotation, "bbox_page_in")

    page_width = max(2 * margin_in, max_x + offset_x + margin_in)
    page_height = max(2 * margin_in, max_y + offset_y + margin_in)
    page.PageSheet.CellsU("PageWidth").FormulaU = f"{page_width:.4f} in"
    page.PageSheet.CellsU("PageHeight").FormulaU = f"{page_height:.4f} in"
    return {"page_width_in": round(page_width, 4),
            "page_height_in": round(page_height, 4),
            "page_offset_x_in": round(offset_x, 4),
            "page_offset_y_in": round(offset_y, 4)}


def _text_line_count(text: str, width_in: float, font_size_pt: float) -> int:
    """Conservative line estimate for editable Visio text blocks."""
    char_width_pt = max(1.0, font_size_pt * 0.55)
    chars_per_line = max(1, int(width_in * 72.0 / char_width_pt))
    count = 0
    for paragraph in str(text).splitlines() or [""]:
        wrapped = textwrap.wrap(paragraph, width=chars_per_line,
                                break_long_words=True, break_on_hyphens=False)
        count += max(1, len(wrapped))
    return count


def _estimated_text_height(text: str, width_in: float, font_size_pt: float) -> float:
    lines = _text_line_count(text, width_in, font_size_pt)
    return lines * font_size_pt * 1.2 / 72.0 + 0.035


def _fit_text_size(text: str, width_in: float, height_in: float,
                   preferred_pt: float, minimum_pt: float = 4.0) -> float | None:
    size = min(36.0, max(minimum_pt, float(preferred_pt)))
    while size >= minimum_pt - 1e-6:
        if _estimated_text_height(text, width_in, size) <= height_in + 1e-6:
            return round(size, 2)
        size = round(size - 0.25, 2)
    return None


def _prepare_interface_text_layout(elements: list[dict[str, Any]],
                                   links: list[dict[str, Any]],
                                   annotations: list[dict[str, Any]] | None = None) -> None:
    """Keep every interface label on one line and grow its editable tag as needed."""
    interface_by_id: dict[str, dict[str, Any]] = {}
    for element in elements:
        frame = _bbox4(element.get("element_frame_bbox_page_in"),
                       f"element {element.get('scene_id')} element_frame_bbox_page_in")
        left, bottom, right, top = frame
        for interface in element.get("interfaces", []):
            scene_id = str(interface.get("scene_id", ""))
            if not scene_id:
                raise ValueError(f"Element {element.get('scene_id')} has an interface without scene_id.")
            label = " ".join(str(interface.get("text", "")).replace("\r", " ")
                             .replace("\n", " ").split())
            interface["text"] = label
            old_span = float(interface.get("width_in") or 0.0)
            font_size = float(interface.get("font_size_pt") or 3.4)
            if old_span <= 0 or not 2.0 <= font_size <= 36.0:
                raise ValueError(f"Interface {scene_id} needs a positive width and font size from 2 to 36 pt.")
            # Leave enough width for Calibri capitals, digits and punctuation,
            # including its native text margins, so Visio cannot wrap a one-line tag.
            required_span = (len(label) * font_size * 0.70 + 7.2) / 72.0
            new_span = max(old_span, required_span)
            side = str(interface.get("side", "right"))
            offset = float(interface.get("offset_in", 0.0))
            if side == "left":
                outward = (-1.0, 0.0)
                old_anchor = (left - old_span, (bottom + top) / 2 + offset)
            elif side == "right":
                outward = (1.0, 0.0)
                old_anchor = (right + old_span, (bottom + top) / 2 + offset)
            elif side == "bottom":
                outward = (0.0, -1.0)
                old_anchor = ((left + right) / 2 + offset, bottom - old_span)
            elif side == "top":
                outward = (0.0, 1.0)
                old_anchor = ((left + right) / 2 + offset, top + old_span)
            else:
                raise ValueError(f"Interface {scene_id} side must be left/right/top/bottom.")
            interface["width_in"] = round(new_span, 6)
            interface_by_id[scene_id] = {
                "delta": new_span - old_span,
                "outward": outward,
                "old_anchor": old_anchor,
            }

    # Explicit routes are page-space polylines whose endpoints follow the external
    # interface anchors. Move the endpoint when a one-line label grows, preserving
    # all intermediate bends for the route collision checker to refine if needed.
    for link in links:
        points = link.get("route_points_page_in")
        if not isinstance(points, list) or len(points) < 2:
            continue
        for endpoint_index, key, adjacent_index in ((0, "source_interface_id", 1),
                                                     (-1, "target_interface_id", -2)):
            port = interface_by_id.get(str(link.get(key, "")))
            if not port or port["delta"] <= 1e-9:
                continue
            dx = port["outward"][0] * port["delta"]
            dy = port["outward"][1] * port["delta"]
            for index in {endpoint_index, adjacent_index}:
                if abs(index) >= len(points):
                    continue
                points[index][0] = float(points[index][0]) + dx
                points[index][1] = float(points[index][1]) + dy

    # Continuation leaders also start/end at native interface anchors. Keep
    # their short terminal stubs outside the tag after its one-line width grows.
    for annotation in annotations or []:
        points = annotation.get("points_page_in")
        if str(annotation.get("kind", "text")) != "line" or not isinstance(points, list) or len(points) < 2:
            continue
        for endpoint_index, key, adjacent_index in ((0, "source_interface_id", 1),
                                                     (-1, "target_interface_id", -2)):
            port = interface_by_id.get(str(annotation.get(key, "")))
            if not port or port["delta"] <= 1e-9:
                continue
            dx = port["outward"][0] * port["delta"]
            dy = port["outward"][1] * port["delta"]
            for index in {endpoint_index, adjacent_index}:
                if abs(index) >= len(points):
                    continue
                points[index][0] = float(points[index][0]) + dx
                points[index][1] = float(points[index][1]) + dy


def _set_text_block_bbox(shape: Any,
                         owner_bbox: tuple[float, float, float, float],
                         text_bbox: tuple[float, float, float, float]) -> None:
    """Place a shape's own text block at a page-space box inside that shape."""
    left, bottom, right, top = owner_bbox
    text_left, text_bottom, text_right, text_top = text_bbox
    width, height = text_right - text_left, text_top - text_bottom
    shape.CellsU("TxtWidth").FormulaU = f"{width:g} in"
    shape.CellsU("TxtHeight").FormulaU = f"{height:g} in"
    shape.CellsU("TxtPinX").FormulaU = f"{((text_left + text_right) / 2 - left):g} in"
    shape.CellsU("TxtPinY").FormulaU = f"{((text_bottom + text_top) / 2 - bottom):g} in"
    shape.CellsU("TxtLocPinX").FormulaU = f"{width / 2:g} in"
    shape.CellsU("TxtLocPinY").FormulaU = f"{height / 2:g} in"


def _prepare_element_text_layout(elements: list[dict[str, Any]],
                                 objects: list[dict[str, Any]],
                                 subobjects: list[dict[str, Any]] | None = None) -> None:
    """Keep element labels inside dashed frames and expand down when needed.

    The frame top and icon position remain fixed. Horizontal interface anchors keep
    their page coordinates when a frame grows by adjusting its local vertical offset.
    """
    subobjects = subobjects or []
    by_object = {str(obj.get("scene_id", "")): obj for obj in [*objects, *subobjects]}
    parent_by_id = {str(obj.get("scene_id", "")): str(obj.get("parent_id", ""))
                    for obj in subobjects}
    for entry in elements:
        label = str(entry.get("label", ""))
        if not label.strip():
            continue
        frame = _bbox4(entry.get("element_frame_bbox_page_in"),
                       f"element {entry.get('scene_id')} element_frame_bbox_page_in")
        icon = _bbox4(entry.get("icon_bbox_page_in") or
                      [frame[0] + 0.24, frame[1] + 0.32, frame[2] - 0.24, frame[3] - 0.26],
                      f"element {entry.get('scene_id')} icon_bbox_page_in")
        left, bottom, right, top = frame
        text_width = max(0.1, right - left - 0.12)
        preferred = float(entry.get("label_font_size_pt", 7.0))
        supplied_box = entry.get("label_bbox_page_in")
        if supplied_box is None:
            supplied_box = [left + 0.06, bottom + 0.04, right - 0.06,
                            min(bottom + 0.42, icon[1] - 0.06)]
        label_box = _bbox4(supplied_box, f"element {entry.get('scene_id')} label_bbox_page_in")
        if label_box[0] < left or label_box[2] > right or label_box[1] < bottom or label_box[3] > top:
            raise ValueError(f"Device label for {entry.get('scene_id')} must start inside its dashed frame.")
        if label_box[3] > icon[1] - 0.025:
            raise ValueError(f"Device label for {entry.get('scene_id')} overlaps its icon; move the label area below the icon.")
        size = _fit_text_size(label, text_width, label_box[3] - label_box[1], preferred)
        if size is None:
            for interface in entry.get("interfaces", []):
                if str(interface.get("side", "right")) == "bottom":
                    raise ValueError(f"Cannot expand {entry.get('scene_id')} downward while it has a bottom interface; move that interface or enlarge the frame in the layout.")
            size = 4.0
            text_height = _estimated_text_height(label, text_width, size)
            text_top = min(label_box[3], icon[1] - 0.07)
            text_bottom = text_top - text_height
            old_center_y = (bottom + top) / 2
            new_bottom = min(bottom, text_bottom - 0.04)
            new_center_y = (new_bottom + top) / 2
            frame = (left, new_bottom, right, top)
            entry["element_frame_bbox_page_in"] = list(frame)
            entry["label_bbox_page_in"] = [left + 0.06, text_bottom, right - 0.06, text_top]
            entry["label_font_size_pt"] = size
            for interface in entry.get("interfaces", []):
                if str(interface.get("side", "right")) in ("left", "right"):
                    interface["offset_in"] = float(interface.get("offset_in", 0.0)) + old_center_y - new_center_y
            parent_id = str(entry.get("subobject_id") or entry.get("object_id", ""))
            if parent_id not in by_object:
                raise ValueError(f"Long device label for {entry.get('scene_id')} needs more room, but its parent frame {parent_id!r} was not supplied.")
            child_box = [left - 0.12, new_bottom - 0.12, right + 0.12, top + 0.12]
            while parent_id:
                parent = by_object.get(parent_id)
                if parent is None:
                    raise ValueError(f"Frame parent {parent_id!r} for {entry.get('scene_id')} was not supplied.")
                parent_box = _bbox4(parent.get("bbox_page_in"),
                                    f"frame {parent_id} bbox_page_in")
                parent["bbox_page_in"] = [min(parent_box[0], child_box[0]),
                                          min(parent_box[1], child_box[1]),
                                          max(parent_box[2], child_box[2]),
                                          max(parent_box[3], child_box[3])]
                child_box = parent["bbox_page_in"]
                parent_id = parent_by_id.get(parent_id, "")
            label_box = _bbox4(entry["label_bbox_page_in"], f"element {entry.get('scene_id')} fitted label bbox")
        size = _fit_text_size(label, label_box[2] - label_box[0],
                              label_box[3] - label_box[1],
                              float(entry.get("label_font_size_pt", preferred)))
        if size is None:
            raise ValueError(f"Device label for {entry.get('scene_id')} still does not fit its dashed frame after expansion.")
        if label_box[3] > icon[1] - 0.025:
            raise ValueError(f"Device label for {entry.get('scene_id')} overlaps its icon after layout.")
        entry["label_font_size_pt"] = size


def _validate_text_inside(parent_bbox: tuple[float, float, float, float],
                          text_bbox: tuple[float, float, float, float],
                          field: str) -> None:
    epsilon = 1e-6
    if (text_bbox[0] < parent_bbox[0] - epsilon or
            text_bbox[1] < parent_bbox[1] - epsilon or
            text_bbox[2] > parent_bbox[2] + epsilon or
            text_bbox[3] > parent_bbox[3] + epsilon):
        raise ValueError(f"{field} must remain fully inside its editable frame.")


def _boxes_overlap(a: tuple[float, float, float, float],
                   b: tuple[float, float, float, float], epsilon: float = 1e-6) -> bool:
    return (min(a[2], b[2]) - max(a[0], b[0]) > epsilon and
            min(a[3], b[3]) - max(a[1], b[1]) > epsilon)


def _rect_contains(a: tuple[float, float, float, float],
                   b: tuple[float, float, float, float], tol: float = 0.0) -> bool:
    return (b[0] >= a[0] - tol and b[1] >= a[1] - tol and
            b[2] <= a[2] + tol and b[3] <= a[3] + tol)


def _rect_clearance(a: tuple[float, float, float, float],
                    b: tuple[float, float, float, float]) -> float:
    """Return the shortest edge-to-edge distance between two rectangles."""
    gap_x = max(b[0] - a[2], a[0] - b[2], 0.0)
    gap_y = max(b[1] - a[3], a[1] - b[3], 0.0)
    return math.hypot(gap_x, gap_y)


def _element_group_geometry(entry: dict[str, Any]) -> list[dict[str, Any]]:
    """Return page-space bounds for one device frame and its touching interface tags."""
    frame = _bbox4(entry.get("element_frame_bbox_page_in"),
                   f"element {entry.get('scene_id')} element_frame_bbox_page_in")
    left, bottom, right, top = frame
    result: list[dict[str, Any]] = [{"bbox": frame, "kind": "device_frame"}]
    for interface in entry.get("interfaces", []):
        side = str(interface.get("side", "right"))
        span = float(interface.get("width_in", 0.0))
        thickness = float(interface.get("height_in", 0.14))
        offset = float(interface.get("offset_in", 0.0))
        if span <= 0 or thickness <= 0:
            continue
        if side in ("left", "right"):
            center_x = left - span / 2 if side == "left" else right + span / 2
            center_y = (bottom + top) / 2 + offset
            angle = 0.0
        elif side in ("top", "bottom"):
            center_x = (left + right) / 2 + offset
            center_y = bottom - span / 2 if side == "bottom" else top + span / 2
            angle = 90.0
        else:
            raise ValueError(f"Interface on {entry.get('scene_id')} has invalid side {side!r}.")
        result.append({"bbox": tuple(_rotated_bbox_page(center_x, center_y, span,
                                                          thickness, angle)),
                       "kind": "interface"})
    return result


def _find_element_translation_for_interface_exit(
        record: dict[str, Any], records: list[dict[str, Any]],
        static_obstacles: list[dict[str, Any]], block_bounds: dict[str, tuple[float, float, float, float]],
        owner_chain: dict[str, set[str]], connected_blocks: dict[str, set[str]],
        route_clearance_by_interface: dict[str, float], clearance_in: float,
        max_shift_in: float = 6.0) -> tuple[float, float] | None:
    """Move a whole device group minimally when every safe port exit is blocked."""
    entry = record["element"]
    element_id = str(record["element_id"])
    owners = owner_chain.get(element_id, set())
    allowed_blocks = owners | connected_blocks.get(str(record["scene_id"]), set())
    interface_id = str(record["scene_id"])
    route_clearance = max(0.0, route_clearance_by_interface.get(interface_id, 0.06))
    stub_margin = route_clearance + 0.01
    side = str(record["side"])
    left, bottom, right, top = (float(value) for value in record["bbox"])
    if side == "top":
        start, end = ((left + right) / 2, top), ((left + right) / 2, top + route_clearance + 0.012)
        normal, tangent = (0.0, 1.0), (1.0, 0.0)
    elif side == "bottom":
        start, end = ((left + right) / 2, bottom), ((left + right) / 2, bottom - route_clearance - 0.012)
        normal, tangent = (0.0, -1.0), (1.0, 0.0)
    elif side == "right":
        start, end = (right, (bottom + top) / 2), (right + route_clearance + 0.012, (bottom + top) / 2)
        normal, tangent = (1.0, 0.0), (0.0, 1.0)
    elif side == "left":
        start, end = (left, (bottom + top) / 2), (left - route_clearance - 0.012, (bottom + top) / 2)
        normal, tangent = (-1.0, 0.0), (0.0, 1.0)
    else:
        return None

    blocked_ids = {str(value).removeprefix("stub->")
                   for value in record.get("_current_blockers", [])
                   if str(value).startswith("stub->")}
    relevant = [item for item in static_obstacles
                if not blocked_ids or str(item.get("scene_id", "")) in blocked_ids]
    candidates: set[tuple[float, float]] = set()
    for obstacle in relevant:
        ol, ob, or_, ot = obstacle["bbox"]
        if side == "top":
            candidates.add((0.0, ob - stub_margin - end[1] - 0.005))
            candidates.add((0.0, ot + stub_margin - start[1] + 0.005))
            candidates.add((ol - stub_margin - start[0] - 0.005, 0.0))
            candidates.add((or_ + stub_margin - start[0] + 0.005, 0.0))
        elif side == "bottom":
            candidates.add((0.0, ot + stub_margin - end[1] + 0.005))
            candidates.add((0.0, ob - stub_margin - start[1] - 0.005))
            candidates.add((ol - stub_margin - start[0] - 0.005, 0.0))
            candidates.add((or_ + stub_margin - start[0] + 0.005, 0.0))
        elif side == "right":
            candidates.add((ol - stub_margin - end[0] - 0.005, 0.0))
            candidates.add((or_ + stub_margin - start[0] + 0.005, 0.0))
            candidates.add((0.0, ob - stub_margin - start[1] - 0.005))
            candidates.add((0.0, ot + stub_margin - start[1] + 0.005))
        else:
            candidates.add((or_ + stub_margin - end[0] + 0.005, 0.0))
            candidates.add((ol - stub_margin - start[0] - 0.005, 0.0))
            candidates.add((0.0, ob - stub_margin - start[1] - 0.005))
            candidates.add((0.0, ot + stub_margin - start[1] + 0.005))

    # Include bounded local searches in case a blocker is an irregular group of
    # overlapping shapes whose individual edges do not yield a free translation.
    for step in (0.05, 0.10, 0.15, 0.20, 0.30, 0.40, 0.60, 0.80, 1.0, 1.5, 2.0, 3.0):
        candidates.add((-normal[0] * step, -normal[1] * step))
        candidates.add((tangent[0] * step, tangent[1] * step))
        candidates.add((-tangent[0] * step, -tangent[1] * step))

    group = _element_group_geometry(entry)
    for field, kind in (("icon_bbox_page_in", "icon"), ("label_bbox_page_in", "text")):
        value = entry.get(field)
        if isinstance(value, (list, tuple)) and len(value) == 4:
            group.append({"bbox": _bbox4(value, f"element {element_id} {field}"), "kind": kind})

    def shift_box(box: tuple[float, float, float, float], dx: float, dy: float
                  ) -> tuple[float, float, float, float]:
        return box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy

    def stub_is_clear(port_record: dict[str, Any], dx: float, dy: float) -> bool:
        box = shift_box(tuple(port_record["bbox"]), dx, dy)
        pl, pb, pr, pt = box
        port_side = str(port_record["side"])
        distance = max(0.01, route_clearance_by_interface.get(str(port_record["scene_id"]), 0.06) + 0.012)
        if port_side == "top":
            first, last = ((pl + pr) / 2, pt), ((pl + pr) / 2, pt + distance)
        elif port_side == "bottom":
            first, last = ((pl + pr) / 2, pb), ((pl + pr) / 2, pb - distance)
        elif port_side == "right":
            first, last = (pr, (pb + pt) / 2), (pr + distance, (pb + pt) / 2)
        else:
            first, last = (pl, (pb + pt) / 2), (pl - distance, (pb + pt) / 2)
        for obstacle in static_obstacles:
            kind = obstacle.get("kind")
            scene = str(obstacle.get("scene_id", ""))
            owner = str(obstacle.get("owner_id", ""))
            if kind == "block" and scene in allowed_blocks:
                continue
            if owner == element_id and kind in ("device", "icon", "text"):
                continue
            ol, ob, or_, ot = obstacle["bbox"]
            padded = (ol - stub_margin, ob - stub_margin, or_ + stub_margin, ot + stub_margin)
            if _segment_enters_bbox(first, last, padded, clearance=0.0):
                return False
        for other in records:
            if other is port_record:
                continue
            other_dx, other_dy = (dx, dy) if other["element_id"] == element_id else (0.0, 0.0)
            other_box = shift_box(tuple(other["bbox"]), other_dx, other_dy)
            ol, ob, or_, ot = other_box
            padded = (ol - stub_margin, ob - stub_margin, or_ + stub_margin, ot + stub_margin)
            if _segment_enters_bbox(first, last, padded, clearance=0.0):
                return False
        return True

    ordered = sorted(((float(dx), float(dy)) for dx, dy in candidates
                      if math.isfinite(dx) and math.isfinite(dy)
                      and 1e-5 < math.hypot(dx, dy) <= max_shift_in),
                     key=lambda pair: (math.hypot(*pair), abs(pair[0]) + abs(pair[1]), pair[1], pair[0]))
    group_rejected = 0
    exit_rejected = 0
    rejection_reasons: dict[str, int] = {}
    for dx, dy in ordered:
        contained = True
        reject_reason = ""
        for shape in group:
            moved = shift_box(tuple(shape["bbox"]), dx, dy)
            for owner_id in owners:
                owner_bbox = block_bounds.get(owner_id)
                if owner_bbox is None:
                    continue
                if (moved[0] < owner_bbox[0] + 0.02 - 1e-8 or
                        moved[1] < owner_bbox[1] + 0.02 - 1e-8 or
                        moved[2] > owner_bbox[2] - 0.02 + 1e-8 or
                        moved[3] > owner_bbox[3] - 0.02 + 1e-8):
                    contained = False
                    reject_reason = "outside_owner:" + owner_id
                    break
            if not contained:
                break
            for obstacle in static_obstacles:
                kind = obstacle.get("kind")
                scene = str(obstacle.get("scene_id", ""))
                owner = str(obstacle.get("owner_id", ""))
                if kind == "block" and scene in owners:
                    continue
                if owner == element_id and kind in ("device", "icon", "text"):
                    continue
                if _rect_clearance(moved, tuple(obstacle["bbox"])) < clearance_in - 1e-8:
                    contained = False
                    reject_reason = "collision:" + scene
                    break
            if not contained:
                break
            if shape["kind"] == "interface":
                for other in records:
                    if other["element_id"] == element_id:
                        continue
                    if _rect_clearance(moved, tuple(other["bbox"])) < clearance_in - 1e-8:
                        contained = False
                        reject_reason = "interface_collision:" + str(other["scene_id"])
                        break
            if not contained:
                break
        if not contained:
            group_rejected += 1
            rejection_reasons[reject_reason or "unknown"] = rejection_reasons.get(reject_reason or "unknown", 0) + 1
            continue
        shifted_record = next((item for item in records if item is record), record)
        if stub_is_clear(shifted_record, dx, dy):
            record["_translation_diagnostics"] = {"candidates": len(ordered),
                                                  "group_rejected": group_rejected,
                                                  "exit_rejected": exit_rejected,
                                                  "rejection_reasons": rejection_reasons}
            return dx, dy
        exit_rejected += 1
    record["_translation_diagnostics"] = {"candidates": len(ordered),
                                          "group_rejected": group_rejected,
                                          "exit_rejected": exit_rejected,
                                          "blocked_ids": sorted(blocked_ids),
                                          "rejection_reasons": rejection_reasons}
    return None


def _fit_elements_to_owner_bounds(elements: list[dict[str, Any]],
                                  objects: list[dict[str, Any]],
                                  subobjects: list[dict[str, Any]],
                                  links: list[dict[str, Any]],
                                  annotations: list[dict[str, Any]],
                                  padding_in: float = 0.02) -> list[dict[str, Any]]:
    """Move owned device groups minimally so their frames, icons, labels and ports fit."""
    blocks = {str(item.get("scene_id", "")): item for item in [*objects, *subobjects]}
    parent_of = {str(item.get("scene_id", "")): str(item.get("parent_id", ""))
                 for item in subobjects}
    changes: list[dict[str, Any]] = []
    for element in elements:
        current = str(element.get("subobject_id") or element.get("object_id") or "")
        if not current:
            continue
        group = [tuple(item["bbox"]) for item in _element_group_geometry(element)]
        for key in ("icon_bbox_page_in", "label_bbox_page_in"):
            value = element.get(key)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                group.append(_bbox4(value, f"element {element.get('scene_id')} {key}"))
        left = min(box[0] for box in group)
        bottom = min(box[1] for box in group)
        right = max(box[2] for box in group)
        top = max(box[3] for box in group)
        min_dx, max_dx = -math.inf, math.inf
        min_dy, max_dy = -math.inf, math.inf
        seen: set[str] = set()
        while current and current not in seen:
            seen.add(current)
            block = blocks.get(current)
            if block is None:
                raise ValueError(f"Element {element.get('scene_id')} names missing owner frame {current}.")
            owner_bbox = _bbox4(block.get("bbox_page_in"), f"owner block {current} bbox_page_in")
            min_dx = max(min_dx, owner_bbox[0] + padding_in - left)
            max_dx = min(max_dx, owner_bbox[2] - padding_in - right)
            min_dy = max(min_dy, owner_bbox[1] + padding_in - bottom)
            max_dy = min(max_dy, owner_bbox[3] - padding_in - top)
            current = parent_of.get(current, "")
        if min_dx > max_dx + 1e-8 or min_dy > max_dy + 1e-8:
            # A translation alone cannot fit this group; the bounded owner
            # expansion fallback below handles this after every movable child
            # has first been nudged into available space.
            continue
        dx = max(min_dx, min(max_dx, 0.0))
        dy = max(min_dy, min(max_dy, 0.0))
        if abs(dx) <= 1e-7 and abs(dy) <= 1e-7:
            continue
        moving = list(_element_group_geometry(element))
        for key, kind in (("icon_bbox_page_in", "icon"), ("label_bbox_page_in", "text")):
            value = element.get(key)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                moving.append({"bbox": _bbox4(value, f"element {element.get('scene_id')} {key}"),
                               "kind": kind})

        def collides_with_unowned_geometry() -> bool:
            for shape in moving:
                box = tuple(float(value) + (dx if index in (0, 2) else dy if index in (1, 3) else 0.0)
                            for index, value in enumerate(shape["bbox"]))
                for blocker in [*objects, *subobjects]:
                    blocker_id = str(blocker.get("scene_id", ""))
                    if blocker_id in seen:
                        continue
                    blocker_box = _bbox4(blocker.get("bbox_page_in"),
                                         f"block {blocker_id} bbox_page_in")
                    if _rect_clearance(box, blocker_box) < padding_in - 1e-8:
                        return True
                for other in elements:
                    if str(other.get("scene_id", "")) == str(element.get("scene_id", "")):
                        continue
                    other_geometry = list(_element_group_geometry(other))
                    for key, kind in (("icon_bbox_page_in", "icon"), ("label_bbox_page_in", "text")):
                        value = other.get(key)
                        if isinstance(value, (list, tuple)) and len(value) == 4:
                            other_geometry.append({"bbox": _bbox4(value,
                                f"element {other.get('scene_id')} {key}"), "kind": kind})
                    for other_shape in other_geometry:
                        margin = 0.05 if shape["kind"] == "interface" or \
                            other_shape["kind"] == "interface" else 0.025
                        if _rect_clearance(box, tuple(other_shape["bbox"])) < margin - 1e-8:
                            return True
            return False

        # A containment correction must not solve an owner overflow by placing
        # the device on top of a sibling. If the nearest move is unsafe, the
        # bounded owner-frame fallback below keeps the device at its source spot.
        if collides_with_unowned_geometry():
            continue
        scene_id = str(element.get("scene_id", ""))
        old_frame = list(element["element_frame_bbox_page_in"])
        for key in ("element_frame_bbox_page_in", "icon_bbox_page_in", "label_bbox_page_in"):
            value = element.get(key)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                element[key] = [float(value[0]) + dx, float(value[1]) + dy,
                                float(value[2]) + dx, float(value[3]) + dy]
        interface_ids = {str(item.get("scene_id", "")) for item in element.get("interfaces", [])}
        for link in links:
            route = link.get("route_points_page_in")
            if not isinstance(route, list) or len(route) < 2:
                continue
            if str(link.get("source_interface_id", "")) in interface_ids:
                for index in (0, 1):
                    route[index] = [float(route[index][0]) + dx, float(route[index][1]) + dy]
            if str(link.get("target_interface_id", "")) in interface_ids:
                for index in (-1, -2):
                    route[index] = [float(route[index][0]) + dx, float(route[index][1]) + dy]
        for annotation in annotations:
            if str(annotation.get("source_element_id", "")) != scene_id:
                continue
            points = annotation.get("points_page_in")
            if isinstance(points, list) and points:
                points[0] = [float(points[0][0]) + dx, float(points[0][1]) + dy]
        changes.append({"scene_id": scene_id, "delta_x_in": dx, "delta_y_in": dy,
                        "from_bbox_page_in": old_frame,
                        "to_bbox_page_in": list(element["element_frame_bbox_page_in"]),
                        "owner_ids": sorted(seen)})
    return changes


def _fit_blocks_to_interface_bounds(elements: list[dict[str, Any]],
                                    objects: list[dict[str, Any]],
                                    subobjects: list[dict[str, Any]],
                                    padding_in: float = 0.02,
                                    max_growth_per_side_in: float = 0.60) -> list[dict[str, Any]]:
    """Expand an owner only when its child group cannot fit by a local translation."""
    blocks = {str(item.get("scene_id", "")): item for item in [*objects, *subobjects]}
    parent_of = {str(item.get("scene_id", "")): str(item.get("parent_id", ""))
                 for item in subobjects}
    changes: dict[str, dict[str, Any]] = {}
    for element in elements:
        current = str(element.get("subobject_id") or element.get("object_id") or "")
        if not current:
            continue
        group = [tuple(item["bbox"]) for item in _element_group_geometry(element)]
        for key in ("icon_bbox_page_in", "label_bbox_page_in"):
            value = element.get(key)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                group.append(_bbox4(value, f"element {element.get('scene_id')} {key}"))
        child_bbox = (min(box[0] for box in group) - padding_in,
                      min(box[1] for box in group) - padding_in,
                      max(box[2] for box in group) + padding_in,
                      max(box[3] for box in group) + padding_in)
        seen: set[str] = set()
        while current and current not in seen:
            seen.add(current)
            block = blocks.get(current)
            if block is None:
                raise ValueError(f"Element {element.get('scene_id')} names missing owner frame {current}.")
            old = _bbox4(block.get("bbox_page_in"), f"owner block {current} bbox_page_in")
            new = (min(old[0], child_bbox[0]), min(old[1], child_bbox[1]),
                   max(old[2], child_bbox[2]), max(old[3], child_bbox[3]))
            growth = (old[0] - new[0], old[1] - new[1], new[2] - old[2], new[3] - old[3])
            if max(growth) > max_growth_per_side_in + 1e-8:
                raise ValueError(f"Owner frame {current} would need to grow by "
                                 f"{max(growth):.3f} in to contain {element.get('scene_id')}; "
                                 "correct the source geometry instead of creating an oversized block.")
            if any(abs(a - b) > 1e-7 for a, b in zip(old, new)):
                block["bbox_page_in"] = list(new)
                record = changes.setdefault(current, {"scene_id": current,
                                                       "from_bbox_page_in": list(old),
                                                       "to_bbox_page_in": list(new),
                                                       "included_elements": []})
                record["to_bbox_page_in"] = list(new)
                record["included_elements"].append(str(element.get("scene_id", "")))
            child_bbox = new
            current = parent_of.get(current, "")
    return list(changes.values())


def _auto_place_interface_labels(elements: list[dict[str, Any]],
                                 objects: list[dict[str, Any]],
                                 subobjects: list[dict[str, Any]],
                                 links: list[dict[str, Any]],
                                 annotations: list[dict[str, Any]],
                                 clearance_in: float = 0.025,
                                 _relocation_counts: dict[str, int] | None = None) -> list[dict[str, Any]]:
    """Slide interface tags along their attached device side to clear text and blocks."""
    if _relocation_counts is None:
        _relocation_counts = {}
    subobject_parent = {str(item.get("scene_id", "")): str(item.get("parent_id", ""))
                        for item in subobjects}
    interface_owner = {str(interface.get("scene_id", "")): str(element.get("scene_id", ""))
                       for element in elements for interface in element.get("interfaces", [])}
    block_bounds = {str(item.get("scene_id", "")): _bbox4(
                        item.get("bbox_page_in"), f"owner {item.get('scene_id')} bbox_page_in")
                    for item in [*objects, *subobjects]}
    owner_chain: dict[str, set[str]] = {}
    for element in elements:
        current = {str(element.get("object_id", "")), str(element.get("subobject_id", ""))} - {""}
        parent = str(element.get("subobject_id", ""))
        seen: set[str] = set()
        while parent and parent not in seen:
            seen.add(parent)
            parent = subobject_parent.get(parent, "")
            if parent:
                current.add(parent)
        owner_chain[str(element.get("scene_id", ""))] = current

    connected_blocks: dict[str, set[str]] = {scene_id: set() for scene_id in interface_owner}
    same_wire_pairs: set[frozenset[str]] = set()
    route_clearance_by_interface: dict[str, float] = {}
    peer_by_interface: dict[str, str] = {}
    for link in links:
        source_id = str(link.get("source_interface_id", ""))
        target_id = str(link.get("target_interface_id", ""))
        route_clearance = max(0.0, float(link.get("route_clearance_in", 0.06)))
        if source_id:
            route_clearance_by_interface[source_id] = max(
                route_clearance_by_interface.get(source_id, 0.0), route_clearance)
        if target_id:
            route_clearance_by_interface[target_id] = max(
                route_clearance_by_interface.get(target_id, 0.0), route_clearance)
        source_element = interface_owner.get(source_id, "")
        target_element = interface_owner.get(target_id, "")
        if source_id and target_id:
            same_wire_pairs.add(frozenset((source_id, target_id)))
            peer_by_interface[source_id] = target_id
            peer_by_interface[target_id] = source_id
        if source_id and target_element:
            connected_blocks.setdefault(source_id, set()).update(owner_chain.get(target_element, set()))
        if target_id and source_element:
            connected_blocks.setdefault(target_id, set()).update(owner_chain.get(source_element, set()))

    records: list[dict[str, Any]] = []
    for element in elements:
        frame = _bbox4(element.get("element_frame_bbox_page_in"),
                       f"element {element.get('scene_id')} element_frame_bbox_page_in")
        left, bottom, right, top = frame
        for interface in element.get("interfaces", []):
            side = str(interface.get("side", "right"))
            span_value = interface.get("width_in")
            thickness_value = interface.get("height_in", 0.14)
            if span_value is None:
                continue
            span, thickness = float(span_value), float(thickness_value)
            if span <= 0 or thickness <= 0:
                continue
            offset = float(interface.get("offset_in", 0.0))
            if side in ("left", "right"):
                cx = left - span / 2 if side == "left" else right + span / 2
                cy = (bottom + top) / 2 + offset
                angle = 0.0
                min_offset = bottom + thickness / 2 - (bottom + top) / 2
                max_offset = top - thickness / 2 - (bottom + top) / 2
            elif side in ("top", "bottom"):
                cx = (left + right) / 2 + offset
                cy = bottom - span / 2 if side == "bottom" else top + span / 2
                angle = 90.0
                min_offset = left + thickness / 2 - (left + right) / 2
                max_offset = right - thickness / 2 - (left + right) / 2
            else:
                raise ValueError(f"Interface {interface.get('scene_id')} has invalid side {side!r}.")
            record = {"element": element, "interface": interface,
                      "element_id": str(element.get("scene_id", "")),
                      "scene_id": str(interface.get("scene_id", "")),
                      "frame": frame, "side": side, "span": span,
                      "thickness": thickness, "angle": angle,
                      "base_cx": cx - (offset if side in ("top", "bottom") else 0.0),
                      "base_cy": cy - (offset if side in ("left", "right") else 0.0),
                      "offset": offset, "min_offset": min_offset,
                      "max_offset": max_offset,
                      "bbox": tuple(_rotated_bbox_page(cx, cy, span, thickness, angle))}
            for owner_id in owner_chain.get(record["element_id"], set()):
                owner_bbox = block_bounds.get(owner_id)
                if owner_bbox is None:
                    continue
                if side in ("left", "right"):
                    record["min_offset"] = max(record["min_offset"],
                                               owner_bbox[1] + 0.02 - record["base_cy"])
                    record["max_offset"] = min(record["max_offset"],
                                               owner_bbox[3] - 0.02 - record["base_cy"])
                else:
                    record["min_offset"] = max(record["min_offset"],
                                               owner_bbox[0] + 0.02 - record["base_cx"])
                    record["max_offset"] = min(record["max_offset"],
                                               owner_bbox[2] - 0.02 - record["base_cx"])
            if record["min_offset"] > record["max_offset"]:
                raise ValueError(f"Interface {record['scene_id']} cannot fit along its {side} side inside its owner frame; "
                                 f"device={record['element_id']}.")
            records.append(record)

    def moved_bbox(record: dict[str, Any], offset: float) -> tuple[float, float, float, float]:
        tangent_x = offset if record["side"] in ("top", "bottom") else 0.0
        tangent_y = offset if record["side"] in ("left", "right") else 0.0
        return tuple(_rotated_bbox_page(record["base_cx"] + tangent_x,
                                        record["base_cy"] + tangent_y,
                                        record["span"], record["thickness"],
                                        record["angle"]))

    def configure_record_side(record: dict[str, Any], side: str,
                              preferred_offset: float = 0.0) -> bool:
        left, bottom, right, top = record["frame"]
        span, thickness = record["span"], record["thickness"]
        if side in ("left", "right"):
            base_cx = left - span / 2 if side == "left" else right + span / 2
            base_cy = (bottom + top) / 2
            angle = 0.0
            low = bottom + thickness / 2 - base_cy
            high = top - thickness / 2 - base_cy
        elif side in ("top", "bottom"):
            base_cx = (left + right) / 2
            base_cy = bottom - span / 2 if side == "bottom" else top + span / 2
            angle = 90.0
            low = left + thickness / 2 - base_cx
            high = right - thickness / 2 - base_cx
        else:
            return False
        for owner_id in owner_chain.get(record["element_id"], set()):
            owner_bbox = block_bounds.get(owner_id)
            if owner_bbox is None:
                continue
            if side in ("left", "right"):
                low = max(low, owner_bbox[1] + 0.02 - base_cy)
                high = min(high, owner_bbox[3] - 0.02 - base_cy)
            else:
                low = max(low, owner_bbox[0] + 0.02 - base_cx)
                high = min(high, owner_bbox[2] - 0.02 - base_cx)
        if low > high:
            return False
        offset = max(low, min(high, preferred_offset))
        record.update({"side": side, "angle": angle, "base_cx": base_cx,
                       "base_cy": base_cy, "min_offset": low,
                       "max_offset": high, "offset": offset,
                       "bbox": moved_bbox(record, offset)})
        return True

    static_obstacles: list[dict[str, Any]] = []
    for block in [*objects, *subobjects]:
        static_obstacles.append({"scene_id": str(block.get("scene_id", "")),
                                 "bbox": _bbox4(block.get("bbox_page_in"),
                                                f"block {block.get('scene_id')} bbox_page_in"),
                                 "kind": "block", "owner_id": str(block.get("scene_id", ""))})
    for element in elements:
        eid = str(element.get("scene_id", ""))
        frame = _bbox4(element.get("element_frame_bbox_page_in"), f"element {eid} frame")
        static_obstacles.append({"scene_id": eid + "_frame", "bbox": frame,
                                 "kind": "device", "owner_id": eid})
        for field, suffix, kind in (("icon_bbox_page_in", "_icon", "icon"),
                                    ("label_bbox_page_in", "_label", "text")):
            value = element.get(field)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                static_obstacles.append({"scene_id": eid + suffix,
                                         "bbox": _bbox4(value, f"element {eid} {field}"),
                                         "kind": kind, "owner_id": eid})
    for block in [*objects, *subobjects]:
        title = str(block.get("title", ""))
        if not title:
            continue
        box = block.get("title_bbox_page_in")
        if box is None:
            l, b, r, t = _bbox4(block.get("bbox_page_in"),
                                f"block {block.get('scene_id')} bbox_page_in")
            box = ([l + 0.12, t - 0.42, r - 0.12, t - 0.08] if block in objects
                   else [l + 0.08, t - 0.30, r - 0.08, t - 0.06])
        static_obstacles.append({"scene_id": str(block.get("scene_id", "")) + "_title_text",
                                 "bbox": _bbox4(box, f"block {block.get('scene_id')} title"),
                                 "kind": "text", "owner_id": str(block.get("scene_id", ""))})
    for annotation in annotations:
        if str(annotation.get("kind", "text")) == "line" or not annotation.get("bbox_page_in"):
            continue
        static_obstacles.append({"scene_id": str(annotation.get("scene_id", "annotation")) + "_text",
                                 "bbox": _bbox4(annotation["bbox_page_in"],
                                                f"annotation {annotation.get('scene_id')} bbox_page_in"),
                                 "kind": "text", "owner_id": ""})

    corrections: list[dict[str, Any]] = []
    for record in records:
        eid = record["element_id"]
        owners = owner_chain.get(eid, set())
        allowed_connected = connected_blocks.get(record["scene_id"], set())

        def outward_stub(candidate: tuple[float, float, float, float]
                         ) -> tuple[tuple[float, float], tuple[float, float]]:
            left, bottom, right, top = candidate
            side = record["side"]
            distance = max(0.01, route_clearance_by_interface.get(record["scene_id"], 0.06) + 0.012)
            if side == "right":
                anchor = (right, (bottom + top) / 2)
                return anchor, (anchor[0] + distance, anchor[1])
            if side == "left":
                anchor = (left, (bottom + top) / 2)
                return anchor, (anchor[0] - distance, anchor[1])
            if side == "top":
                anchor = ((left + right) / 2, top)
                return anchor, (anchor[0], anchor[1] + distance)
            anchor = ((left + right) / 2, bottom)
            return anchor, (anchor[0], anchor[1] - distance)

        def stub_blockers(candidate: tuple[float, float, float, float]) -> list[str]:
            start, end = outward_stub(candidate)
            blocked: list[str] = []
            stub_margin = route_clearance_by_interface.get(record["scene_id"], 0.06) + 0.01
            for obstacle in static_obstacles:
                if obstacle["kind"] == "block" and obstacle["owner_id"] in owners | allowed_connected:
                    continue
                if obstacle["kind"] == "device" and obstacle["owner_id"] == eid:
                    continue
                if obstacle["kind"] in ("icon", "text") and obstacle["owner_id"] == eid:
                    continue
                left, bottom, right, top = obstacle["bbox"]
                expanded = (left - stub_margin, bottom - stub_margin,
                            right + stub_margin, top + stub_margin)
                if _segment_enters_bbox(start, end, expanded, clearance=0.0):
                    blocked.append("stub->" + str(obstacle["scene_id"]))
            for other in records:
                if other is record:
                    continue
                left, bottom, right, top = other["bbox"]
                expanded = (left - stub_margin, bottom - stub_margin,
                            right + stub_margin, top + stub_margin)
                if _segment_enters_bbox(start, end, expanded, clearance=0.0):
                    blocked.append("stub->" + str(other["scene_id"]))
            return blocked

        def conflicts(candidate: tuple[float, float, float, float]) -> list[str]:
            blocked = []
            for owner_id in owners:
                owner_bbox = block_bounds.get(owner_id)
                if owner_bbox is None:
                    continue
                if (candidate[0] < owner_bbox[0] + 0.02 - 1e-8 or
                        candidate[1] < owner_bbox[1] + 0.02 - 1e-8 or
                        candidate[2] > owner_bbox[2] - 0.02 + 1e-8 or
                        candidate[3] > owner_bbox[3] - 0.02 + 1e-8):
                    blocked.append(owner_id + "_containment")
            for obstacle in static_obstacles:
                if obstacle["kind"] == "device" and obstacle["owner_id"] == eid:
                    continue
                if obstacle["kind"] == "block" and obstacle["owner_id"] in owners | allowed_connected:
                    continue
                margin = (min(0.02, clearance_in)
                          if obstacle["owner_id"] == eid and obstacle["kind"] in ("icon", "text")
                          else clearance_in)
                if _rect_clearance(candidate, obstacle["bbox"]) < margin - 1e-8:
                    blocked.append(str(obstacle["scene_id"]))
            for other in records:
                if other is record:
                    continue
                linked_pair = frozenset((record["scene_id"], other["scene_id"])) in same_wire_pairs
                same_element_pair = other["element_id"] == record["element_id"]
                pair_clearance = min(0.02, clearance_in) if same_element_pair else clearance_in
                if ((linked_pair and _boxes_overlap(candidate, other["bbox"])) or
                        (not linked_pair and _rect_clearance(candidate, other["bbox"]) < pair_clearance - 1e-8)):
                    blocked.append(str(other["scene_id"]))
            blocked.extend(stub_blockers(candidate))
            return blocked

        current_blockers = conflicts(record["bbox"])
        if not current_blockers:
            continue

        def find_clear_offset(preferred: float) -> float | None:
            low, high = record["min_offset"], record["max_offset"]
            candidates = {max(low, min(high, preferred))}
            failed_blockers: set[str] = set()
            step = 0.025
            for index in range(1, int((high - low) / step) + 2):
                candidates.add(round(max(low, min(high, preferred + index * step)), 6))
                candidates.add(round(max(low, min(high, preferred - index * step)), 6))
            base = moved_bbox(record, 0.0)
            axis_vertical = record["side"] in ("left", "right")
            for obstacle in static_obstacles:
                if obstacle["kind"] == "device" and obstacle["owner_id"] == eid:
                    continue
                if obstacle["kind"] == "block" and obstacle["owner_id"] in owners | allowed_connected:
                    continue
                margin = (min(0.02, clearance_in)
                          if obstacle["owner_id"] == eid and obstacle["kind"] in ("icon", "text")
                          else clearance_in)
                other = obstacle["bbox"]
                bounds = ((other[1] + margin - base[3], other[3] - margin - base[1])
                          if axis_vertical else
                          (other[0] + margin - base[2], other[2] - margin - base[0]))
                candidates.update(round(max(low, min(high, value)), 6) for value in bounds)
                start_stub, end_stub = outward_stub(base)
                stub_margin = route_clearance_by_interface.get(record["scene_id"], 0.06) + 0.01
                if record["side"] in ("top", "bottom"):
                    stub_low, stub_high = sorted((start_stub[1], end_stub[1]))
                    if other[3] >= stub_low and other[1] <= stub_high:
                        center = (base[0] + base[2]) / 2
                        candidates.add(round(max(low, min(high, other[0] - stub_margin - center)), 6))
                        candidates.add(round(max(low, min(high, other[2] + stub_margin - center)), 6))
                else:
                    stub_low, stub_high = sorted((start_stub[0], end_stub[0]))
                    if other[2] >= stub_low and other[0] <= stub_high:
                        center = (base[1] + base[3]) / 2
                        candidates.add(round(max(low, min(high, other[1] - stub_margin - center)), 6))
                        candidates.add(round(max(low, min(high, other[3] + stub_margin - center)), 6))
            ordered = sorted(candidates, key=lambda value: (abs(value - preferred), value))
            for value in ordered:
                blockers_at_offset = conflicts(moved_bbox(record, value))
                if not blockers_at_offset:
                    record["_offset_blockers"] = []
                    return value
                failed_blockers.update(str(item) for item in blockers_at_offset)
            record["_offset_blockers"] = sorted(failed_blockers)
            return None

        original = {key: record[key] for key in
                    ("side", "angle", "base_cx", "base_cy", "offset", "min_offset", "max_offset", "bbox")}
        old_interface_side = str(record["interface"].get("side", original["side"]))
        old_bbox, old_offset, old_side = record["bbox"], record["offset"], record["side"]
        chosen = find_clear_offset(record["offset"])
        attempted_sides: list[str] = [old_side]
        attempted_blockers: dict[str, list[str]] = {old_side: list(record.pop("_offset_blockers", []))}
        if chosen is None:
            peer_id = peer_by_interface.get(record["scene_id"], "")
            peer_record = next((item for item in records if item["scene_id"] == peer_id), None)
            preferred_sides: list[str] = []
            if peer_record is not None:
                cx = (record["frame"][0] + record["frame"][2]) / 2
                cy = (record["frame"][1] + record["frame"][3]) / 2
                px = (peer_record["frame"][0] + peer_record["frame"][2]) / 2
                py = (peer_record["frame"][1] + peer_record["frame"][3]) / 2
                dx, dy = px - cx, py - cy
                preferred_sides.append(("right" if dx >= 0 else "left")
                                       if abs(dx) >= abs(dy) else
                                       ("top" if dy >= 0 else "bottom"))
            preferred_sides.extend(side for side in ("right", "left", "top", "bottom")
                                   if side not in preferred_sides)
            for side in preferred_sides:
                if side == old_side:
                    continue
                attempted_sides.append(side)
                if not configure_record_side(record, side, 0.0):
                    attempted_blockers[side] = [f"owner_bounds:{eid}"]
                    continue
                chosen = find_clear_offset(0.0)
                attempted_blockers[side] = list(record.pop("_offset_blockers", []))
                if chosen is not None:
                    break
            if chosen is None:
                record.update(original)
                record["interface"]["side"] = old_interface_side
                relocation_diagnostics: dict[str, Any] = {}
                relocation_count = _relocation_counts.get(eid, 0)
                if relocation_count < 2 and any(str(value).startswith("stub->")
                                                for value in current_blockers):
                    record["_current_blockers"] = current_blockers
                    translation = _find_element_translation_for_interface_exit(
                        record, records, static_obstacles, block_bounds, owner_chain,
                        connected_blocks, route_clearance_by_interface, clearance_in)
                    record.pop("_current_blockers", None)
                    relocation_diagnostics = record.pop("_translation_diagnostics", {})
                    if translation is not None:
                        dx, dy = translation
                        old_frame = list(record["element"].get("element_frame_bbox_page_in", []))
                        for field in ("element_frame_bbox_page_in", "icon_bbox_page_in", "label_bbox_page_in"):
                            value = record["element"].get(field)
                            if isinstance(value, (list, tuple)) and len(value) == 4:
                                record["element"][field] = [float(value[0]) + dx,
                                                            float(value[1]) + dy,
                                                            float(value[2]) + dx,
                                                            float(value[3]) + dy]
                        moved_interfaces = {str(item.get("scene_id", ""))
                                            for item in record["element"].get("interfaces", [])}
                        for link in links:
                            route = link.get("route_points_page_in")
                            if not isinstance(route, list) or len(route) < 2:
                                continue
                            changed_indices: set[int] = set()
                            if str(link.get("source_interface_id", "")) in moved_interfaces:
                                changed_indices.update((0, 1) if len(route) > 2 else (0,))
                            if str(link.get("target_interface_id", "")) in moved_interfaces:
                                changed_indices.update((-1, -2) if len(route) > 2 else (-1,))
                            for index in changed_indices:
                                route[index] = [float(route[index][0]) + dx,
                                                float(route[index][1]) + dy]
                        for annotation in annotations:
                            points = annotation.get("points_page_in")
                            if not isinstance(points, list) or not points:
                                continue
                            if (str(annotation.get("source_element_id", "")) == eid or
                                    str(annotation.get("source_interface_id", "")) in moved_interfaces):
                                points[0] = [float(points[0][0]) + dx,
                                             float(points[0][1]) + dy]
                            if str(annotation.get("target_interface_id", "")) in moved_interfaces:
                                points[-1] = [float(points[-1][0]) + dx,
                                              float(points[-1][1]) + dy]
                        _relocation_counts[eid] = relocation_count + 1
                        relocation = {"scene_id": eid,
                                      "reason": "interface exit blocked after all side/offset options",
                                      "delta_x_in": dx, "delta_y_in": dy,
                                      "from_bbox_page_in": old_frame,
                                      "to_bbox_page_in": list(record["element"].get(
                                          "element_frame_bbox_page_in", [])),
                                      "cleared_blockers": current_blockers,
                                      "automatic": True}
                        return [*corrections, relocation,
                                *_auto_place_interface_labels(elements, objects, subobjects,
                                                              links, annotations, clearance_in,
                                                              _relocation_counts)]
                raise ValueError(f"Interface {record['scene_id']} cannot fit any side of {eid} without "
                                 f"overlapping text, blocks, or another interface; "
                                 f"tried={attempted_sides}; blockers={current_blockers}; "
                                 f"side_blockers={attempted_blockers}; "
                                 f"automatic_relocation={relocation_diagnostics}.")

        record["offset"] = chosen
        record["bbox"] = moved_bbox(record, chosen)
        record["interface"]["side"] = record["side"]
        record["interface"]["offset_in"] = chosen
        corrections.append({"scene_id": record["scene_id"], "element_id": eid,
                            "from_side": old_side, "to_side": record["side"],
                            "from_offset_in": old_offset, "to_offset_in": chosen,
                            "from_bbox_page_in": list(old_bbox),
                            "to_bbox_page_in": list(record["bbox"]),
                            "cleared_blockers": current_blockers})
    return corrections


def _auto_place_standalone_elements(elements: list[dict[str, Any]],
                                    objects: list[dict[str, Any]],
                                    subobjects: list[dict[str, Any]],
                                    links: list[dict[str, Any]],
                                    annotations: list[dict[str, Any]],
                                    clearance_in: float = 0.05,
                                    max_shift_in: float = 1.5) -> list[dict[str, Any]]:
    """Make only local moves; movable text is laid out after equipment placement."""
    corrections: list[dict[str, Any]] = []

    def block_records(current_id: str) -> list[dict[str, Any]]:
        records: list[dict[str, Any]] = []
        for block in [*objects, *subobjects]:
            records.append({"bbox": _bbox4(block.get("bbox_page_in"),
                                           f"block {block.get('scene_id')} bbox_page_in"),
                            "kind": "block", "scene_id": str(block.get("scene_id", ""))})
        for other in elements:
            other_id = str(other.get("scene_id", ""))
            if other_id == current_id:
                continue
            for geometry in _element_group_geometry(other):
                records.append({**geometry, "scene_id": other_id})
        # Text notes are movable and are routed after this pass. Treating every
        # note as a hard blocker can send a standalone device far outside the
        # source layout when a short label happens to occupy a narrow gap.
        return records

    def margin_for(moving_kind: str, blocker_kind: str) -> float:
        if moving_kind == "interface" or blocker_kind == "interface":
            return max(0.05, clearance_in)
        if blocker_kind == "annotation":
            return max(0.08, clearance_in)
        if blocker_kind == "block":
            return clearance_in
        return 0.025

    def translated(box: tuple[float, float, float, float], dx: float, dy: float) \
            -> tuple[float, float, float, float]:
        return (box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy)

    for entry in elements:
        scene_id = str(entry.get("scene_id", ""))
        if entry.get("object_id") not in (None, "") or entry.get("subobject_id") not in (None, ""):
            continue
        moving = _element_group_geometry(entry)
        blockers = block_records(scene_id)
        conflicts = []
        for shape in moving:
            for blocker in blockers:
                margin = margin_for(shape["kind"], blocker["kind"])
                if _rect_clearance(shape["bbox"], blocker["bbox"]) < margin - 1e-8:
                    conflicts.append(blocker)
        if not conflicts:
            continue

        dx_values: set[float] = set()
        dy_values: set[float] = set()
        for shape in moving:
            box = shape["bbox"]
            for blocker in blockers:
                margin = margin_for(shape["kind"], blocker["kind"])
                other = blocker["bbox"]
                values_x = (other[0] - margin - box[2], other[2] + margin - box[0])
                values_y = (other[1] - margin - box[3], other[3] + margin - box[1])
                dx_values.update(round(v, 5) for v in values_x if 1e-5 < abs(v) <= max_shift_in)
                dy_values.update(round(v, 5) for v in values_y if 1e-5 < abs(v) <= max_shift_in)
        candidates: set[tuple[float, float]] = {(dx, 0.0) for dx in dx_values}
        candidates.update((0.0, dy) for dy in dy_values)
        nearest_x = sorted(dx_values, key=lambda value: (abs(value), value))[:40]
        nearest_y = sorted(dy_values, key=lambda value: (abs(value), value))[:40]
        candidates.update((dx, dy) for dx in nearest_x for dy in nearest_y
                          if math.hypot(dx, dy) <= max_shift_in)

        def fits(dx: float, dy: float) -> bool:
            for shape in moving:
                moved_box = translated(shape["bbox"], dx, dy)
                for blocker in blockers:
                    margin = margin_for(shape["kind"], blocker["kind"])
                    if _rect_clearance(moved_box, blocker["bbox"]) < margin - 1e-8:
                        return False
            return True

        ordered = sorted(candidates, key=lambda pair: (math.hypot(*pair), abs(pair[0]) + abs(pair[1]),
                                                       pair[1], pair[0]))
        chosen = next(((dx, dy) for dx, dy in ordered if fits(dx, dy)), None)
        if chosen is None:
            blocked_by = sorted({str(item.get("scene_id", "")) for item in conflicts})
            raise ValueError(f"Standalone element {scene_id} cannot be auto-placed within "
                             f"a local {max_shift_in:g} in search radius; blockers={blocked_by}. "
                             "Keep the source topology and adjust nearby summary geometry instead of "
                             "moving the device across the page.")
        dx, dy = chosen
        old_frame = list(entry["element_frame_bbox_page_in"])
        for key in ("element_frame_bbox_page_in", "icon_bbox_page_in", "label_bbox_page_in"):
            value = entry.get(key)
            if isinstance(value, (list, tuple)) and len(value) == 4:
                entry[key] = [float(value[0]) + dx, float(value[1]) + dy,
                              float(value[2]) + dx, float(value[3]) + dy]
        moved_interface_ids = {str(item.get("scene_id", ""))
                               for item in entry.get("interfaces", []) if item.get("scene_id")}
        for link in links:
            route = link.get("route_points_page_in")
            if not isinstance(route, list) or len(route) < 2:
                continue
            if str(link.get("source_interface_id", "")) in moved_interface_ids:
                for index in (0, 1):
                    route[index] = [float(route[index][0]) + dx, float(route[index][1]) + dy]
            if str(link.get("target_interface_id", "")) in moved_interface_ids:
                for index in (-1, -2):
                    route[index] = [float(route[index][0]) + dx, float(route[index][1]) + dy]
        for annotation in annotations:
            if str(annotation.get("source_element_id", "")) != scene_id:
                continue
            points = annotation.get("points_page_in")
            if isinstance(points, list) and points:
                points[0] = [float(points[0][0]) + dx, float(points[0][1]) + dy]
        corrections.append({"scene_id": scene_id, "delta_x_in": dx, "delta_y_in": dy,
                            "from_bbox_page_in": old_frame,
                            "to_bbox_page_in": list(entry["element_frame_bbox_page_in"]),
                            "cleared_blockers": sorted({str(item.get("scene_id", ""))
                                                         for item in conflicts})})
    return corrections


def _auto_place_text_annotations(elements: list[dict[str, Any]],
                                 objects: list[dict[str, Any]],
                                 subobjects: list[dict[str, Any]],
                                 annotations: list[dict[str, Any]],
                                 links: list[dict[str, Any]] | None = None,
                                 clearance_in: float = 0.02,
                                 max_shift_in: float = 2.0) -> list[dict[str, Any]]:
    """Nudge text annotations to the nearest clear space without losing context."""
    links = links or []
    blocks = [*objects, *subobjects]
    block_boxes = {str(item.get("scene_id", "")): _bbox4(
        item.get("bbox_page_in"), f"block {item.get('scene_id')} bbox_page_in") for item in blocks}
    physical: list[dict[str, Any]] = []
    for element in elements:
        for geometry in _element_group_geometry(element):
            physical.append({"scene_id": str(element.get("scene_id", "")),
                             "bbox": tuple(geometry["bbox"]), "kind": geometry["kind"]})
    connected_ids: set[str] = set()
    clearance_by_interface: dict[str, float] = {}
    for link in links:
        clearance = max(0.0, float(link.get("route_clearance_in", 0.06)))
        for key in ("source_interface_id", "target_interface_id"):
            interface_id = str(link.get(key, ""))
            if interface_id:
                connected_ids.add(interface_id)
                clearance_by_interface[interface_id] = max(
                    clearance_by_interface.get(interface_id, 0.0), clearance)
    for element in elements:
        frame = _bbox4(element.get("element_frame_bbox_page_in"),
                       f"element {element.get('scene_id')} element_frame_bbox_page_in")
        left, bottom, right, top = frame
        for interface in element.get("interfaces", []):
            interface_id = str(interface.get("scene_id", ""))
            if interface_id not in connected_ids:
                continue
            side = str(interface.get("side", "right"))
            span = float(interface.get("width_in", 0.0))
            thickness = float(interface.get("height_in", 0.14))
            offset = float(interface.get("offset_in", 0.0))
            if span <= 0 or thickness <= 0:
                continue
            if side in ("left", "right"):
                cx = left - span / 2 if side == "left" else right + span / 2
                cy = (bottom + top) / 2 + offset
                angle = 0.0
            elif side in ("top", "bottom"):
                cx = (left + right) / 2 + offset
                cy = bottom - span / 2 if side == "bottom" else top + span / 2
                angle = 90.0
            else:
                continue
            port_box = _rotated_bbox_page(cx, cy, span, thickness, angle)
            pl, pb, pr, pt = port_box
            clearance = clearance_by_interface.get(interface_id, 0.06)
            distance = max(0.01, clearance + 0.012)
            if side == "left":
                start, end = (pl, cy), (pl - distance, cy)
            elif side == "right":
                start, end = (pr, cy), (pr + distance, cy)
            elif side == "top":
                start, end = ((pl + pr) / 2, pt), ((pl + pr) / 2, pt + distance)
            else:
                start, end = ((pl + pr) / 2, pb), ((pl + pr) / 2, pb - distance)
            pad = clearance + 0.01
            physical.append({"scene_id": interface_id + "_wire_exit",
                             "bbox": (min(start[0], end[0]) - pad,
                                      min(start[1], end[1]) - pad,
                                      max(start[0], end[0]) + pad,
                                      max(start[1], end[1]) + pad),
                             "kind": "wire_exit"})
    corrections: list[dict[str, Any]] = []
    text_entries = [entry for entry in annotations
                    if str(entry.get("kind", "text")) == "text" and entry.get("bbox_page_in")]

    # Many source annotations arrive with a generously sized empty box. Tighten
    # the editable text figure to its Calibri content first, so obstacle handling
    # uses the real caption footprint instead of a large invisible rectangle.
    for entry in text_entries:
        scene_id = str(entry.get("scene_id", "text"))
        original = _bbox4(entry["bbox_page_in"], f"annotation {scene_id} bbox_page_in")
        lines = str(entry.get("text", "")).splitlines() or [str(entry.get("text", ""))]
        font_pt = max(2.0, min(36.0, float(entry.get("font_size_pt", 8.0))))
        content_width = max((len(line) * font_pt * 0.62 / 72.0 + 0.08 for line in lines), default=0.12)
        content_height = max(0.08, len(lines) * font_pt * 1.2 / 72.0 + 0.035)
        center_x, center_y = (original[0] + original[2]) / 2, (original[1] + original[3]) / 2
        compact = (center_x - content_width / 2, center_y - content_height / 2,
                   center_x + content_width / 2, center_y + content_height / 2)
        if any(abs(a - b) > 1e-6 for a, b in zip(original, compact)):
            entry["bbox_page_in"] = list(compact)
            corrections.append({"scene_id": scene_id, "correction": "compact_text_box",
                                "from_bbox_page_in": list(original),
                                "to_bbox_page_in": list(compact)})

    def move_box(box: tuple[float, float, float, float], dx: float, dy: float) -> tuple[float, float, float, float]:
        return box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy

    for entry in text_entries:
        scene_id = str(entry.get("scene_id", "text"))
        original = _bbox4(entry["bbox_page_in"], f"annotation {scene_id} bbox_page_in")
        owner_ids = {block_id for block_id, box in block_boxes.items()
                     if _rect_contains(box, original, tol=0.005)}
        other_text = [(str(other.get("scene_id", "")),
                       _bbox4(other["bbox_page_in"], f"annotation {other.get('scene_id')} bbox_page_in"))
                      for other in text_entries if other is not entry and other.get("bbox_page_in")]

        def blockers(candidate: tuple[float, float, float, float]) -> list[str]:
            hits: list[str] = []
            for block_id, box in block_boxes.items():
                if block_id in owner_ids:
                    if not _rect_contains(box, candidate, tol=0.005):
                        hits.append(block_id + "_containment")
                elif _rect_clearance(candidate, box) < clearance_in - 1e-8:
                    hits.append(block_id)
            for item in physical:
                if _rect_clearance(candidate, item["bbox"]) < clearance_in - 1e-8:
                    hits.append(str(item["scene_id"]) + "_" + str(item["kind"]))
            for other_id, box in other_text:
                if _rect_clearance(candidate, box) < clearance_in - 1e-8:
                    hits.append(other_id + "_text")
            return hits

        current_hits = blockers(original)
        if not current_hits:
            continue
        deltas = {(0.0, 0.0)}
        step = 0.05
        count = int(max_shift_in / step)
        for ix in range(-count, count + 1):
            for iy in range(-count, count + 1):
                dx, dy = round(ix * step, 4), round(iy * step, 4)
                if dx or dy:
                    if math.hypot(dx, dy) <= max_shift_in + 1e-8:
                        deltas.add((dx, dy))
        ordered = sorted(deltas, key=lambda pair: (math.hypot(*pair), abs(pair[0]) + abs(pair[1]), pair[1], pair[0]))
        chosen = next(((dx, dy) for dx, dy in ordered
                       if not blockers(move_box(original, dx, dy))), None)
        if chosen is None:
            raise ValueError(f"Text annotation {scene_id} cannot be moved to clear space within "
                             f"{max_shift_in:.2f} in; blockers={current_hits}.")
        dx, dy = chosen
        if abs(dx) < 1e-8 and abs(dy) < 1e-8:
            continue
        entry["bbox_page_in"] = list(move_box(original, dx, dy))
        corrections.append({"scene_id": scene_id, "correction": "move_text_clear",
                            "delta_x_in": dx, "delta_y_in": dy,
                            "from_bbox_page_in": list(original),
                            "to_bbox_page_in": entry["bbox_page_in"],
                            "cleared_blockers": current_hits})
    return corrections


def _validate_block_hierarchy(objects: list[dict[str, Any]],
                              subobjects: list[dict[str, Any]],
                              elements: list[dict[str, Any]]) -> None:
    """Require separate peer blocks while allowing deliberate parent-child containment."""
    bounds: dict[str, tuple[float, float, float, float]] = {}
    parents: dict[str, str] = {}
    for entry in objects:
        scene_id = str(entry["scene_id"])
        if scene_id in bounds:
            raise ValueError(f"Duplicate block Scene ID: {scene_id}")
        bounds[scene_id] = _bbox4(entry.get("bbox_page_in"), f"object {scene_id} bbox_page_in")
    for i, a in enumerate(objects):
        for b in objects[i + 1:]:
            if _boxes_overlap(bounds[str(a["scene_id"])], bounds[str(b["scene_id"])]):
                raise ValueError(f"Object blocks {a['scene_id']} and {b['scene_id']} overlap.")

    for entry in subobjects:
        scene_id = str(entry["scene_id"])
        parent_id = str(entry.get("parent_id", ""))
        if not parent_id or parent_id not in bounds:
            raise ValueError(f"Subobject {scene_id} must name an existing object or earlier subobject as parent_id.")
        if scene_id in bounds:
            raise ValueError(f"Duplicate block Scene ID: {scene_id}")
        child_box = _bbox4(entry.get("bbox_page_in"), f"subobject {scene_id} bbox_page_in")
        _validate_text_inside(bounds[parent_id], child_box, f"Subobject {scene_id}")
        bounds[scene_id] = child_box
        parents[scene_id] = parent_id
    for i, a in enumerate(subobjects):
        for b in subobjects[i + 1:]:
            if str(a.get("parent_id")) == str(b.get("parent_id")) and \
                    _boxes_overlap(bounds[str(a["scene_id"])], bounds[str(b["scene_id"])]):
                raise ValueError(f"Sibling subobject blocks {a['scene_id']} and {b['scene_id']} overlap.")

    element_ids: set[str] = set()
    for entry in elements:
        scene_id = str(entry["scene_id"])
        if scene_id in bounds or scene_id in element_ids:
            raise ValueError(f"Duplicate block Scene ID: {scene_id}")
        element_ids.add(scene_id)
        frame = _bbox4(entry.get("element_frame_bbox_page_in"),
                       f"element {scene_id} element_frame_bbox_page_in")
        object_id = str(entry.get("object_id", ""))
        subobject_id = str(entry.get("subobject_id", ""))
        if object_id and object_id not in bounds:
            raise ValueError(f"Element {scene_id} refers to unknown object {object_id}.")
        if subobject_id:
            if subobject_id not in parents:
                raise ValueError(f"Element {scene_id} refers to unknown subobject {subobject_id}.")
            _validate_text_inside(bounds[subobject_id], frame,
                                  f"Element {scene_id} frame in subobject {subobject_id}")
            root_id = subobject_id
            while root_id in parents:
                root_id = parents[root_id]
            if object_id and root_id != object_id:
                raise ValueError(f"Element {scene_id} object_id does not match its subobject parent.")
        elif object_id:
            _validate_text_inside(bounds[object_id], frame,
                                  f"Element {scene_id} frame in object {object_id}")
        else:
            # Standalone device frames must stay visibly clear of every solid
            # object and nested subobject. A zero distance also catches edge
            # and corner contact, which makes a free-standing element appear
            # attached to the neighboring object.
            for block_id, block_bbox in bounds.items():
                if _rect_clearance(frame, block_bbox) < 0.05:
                    raise ValueError(
                        f"Standalone element {scene_id} dashed frame must keep at least 0.05 in "
                        f"clearance from object/subobject {block_id}."
                    )
    for i, a in enumerate(elements):
        a_box = _bbox4(a.get("element_frame_bbox_page_in"),
                       f"element {a.get('scene_id')} element_frame_bbox_page_in")
        for b in elements[i + 1:]:
            b_box = _bbox4(b.get("element_frame_bbox_page_in"),
                           f"element {b.get('scene_id')} element_frame_bbox_page_in")
            if _boxes_overlap(a_box, b_box):
                raise ValueError(f"Network element blocks {a['scene_id']} and {b['scene_id']} overlap.")


def _scene_name(scene_id: str, prefix: str = "") -> str:
    safe = re.sub(r"[^A-Za-z0-9_]", "_", scene_id)
    return (prefix + safe)[:128]


def _tag_shape(shape: Any, scene_id: str, name_prefix: str = "") -> None:
    try:
        shape.NameU = _scene_name(scene_id, name_prefix)
    except Exception:
        pass
    _native_scene_tag(shape, scene_id)


def _text_style(shape: Any, text: str, *, font_size_pt: float = 8.0,
                bold: bool = False, align: str = "left", valign: str = "middle",
                font_rgb: list[int] | tuple[int, int, int] = (0, 0, 0)) -> None:
    size = float(font_size_pt)
    if not 4 <= size <= 36:
        raise ValueError("Text font size must be between 4 and 36 points.")
    if align not in ("left", "center", "right") or valign not in ("top", "middle", "bottom"):
        raise ValueError("Text alignment must use left/center/right and top/middle/bottom.")
    shape.Text = str(text)
    # Use the agreed typeface for every label created by the compound builder.
    shape.CellsU("Char.Font").FormulaU = 'FONT("Calibri")'
    shape.CellsU("Char.Size").FormulaU = f"{size:g} pt"
    shape.CellsU("Char.Style").FormulaU = "1" if bold else "0"
    _set_rgb(shape, "Char.Color", font_rgb)
    shape.CellsU("Para.HorzAlign").FormulaU = {"left": "0", "center": "1", "right": "2"}[align]
    shape.CellsU("VerticalAlign").FormulaU = {"top": "0", "middle": "1", "bottom": "2"}[valign]
    for cell, value in (("LeftMargin", 0.025), ("RightMargin", 0.025),
                        ("TopMargin", 0.015), ("BottomMargin", 0.015)):
        shape.CellsU(cell).FormulaU = f"{value} in"


def _draw_text_box(page: Any, scene_id: str, text: str,
                   bbox: tuple[float, float, float, float], *,
                   font_size_pt: float = 8.0, bold: bool = False,
                   align: str = "left", valign: str = "middle",
                   font_rgb: list[int] | tuple[int, int, int] = (0, 0, 0)) -> Any:
    shape = page.DrawRectangle(*bbox)
    shape.CellsU("FillForegndTrans").FormulaU = "100%"
    shape.CellsU("FillBkgndTrans").FormulaU = "100%"
    shape.CellsU("LinePattern").FormulaU = "0"
    _text_style(shape, text, font_size_pt=font_size_pt, bold=bold,
                align=align, valign=valign, font_rgb=font_rgb)
    _tag_shape(shape, scene_id, "text_")
    return shape


def _draw_custom_network_symbol(page: Any, scene_id: str, symbol_type: str,
                                bbox: tuple[float, float, float, float],
                                line_rgb: list[int] | tuple[int, int, int] = (35, 55, 70)) -> list[Any]:
    left, bottom, right, top = bbox
    width, height = right - left, top - bottom
    cx, cy = (left + right) / 2, (bottom + top) / 2
    shapes: list[Any] = []

    def line(suffix: str, x1: float, y1: float, x2: float, y2: float, weight: float = 1.5) -> None:
        shape = page.DrawLine(x1, y1, x2, y2)
        _set_rgb(shape, "LineColor", line_rgb)
        shape.CellsU("LineWeight").FormulaU = f"{weight:g} pt"
        shape.CellsU("BeginArrow").FormulaU = "0"
        shape.CellsU("EndArrow").FormulaU = "0"
        _tag_shape(shape, f"{scene_id}_{suffix}", "symbol_")
        shapes.append(shape)

    kind = symbol_type.casefold()
    if kind == "odf":
        line("stem", cx, bottom + height * 0.14, cx, cy + height * 0.1, 2.0)
        line("bar", left + width * 0.16, cy + height * 0.1,
             right - width * 0.16, cy + height * 0.1, 2.0)
        line("lower", cx - width * 0.12, bottom + height * 0.1,
             cx + width * 0.12, bottom + height * 0.1, 1.5)
    elif kind == "ddf":
        for i, x in enumerate((left + width * 0.32, right - width * 0.32)):
            line(f"rail_{i+1}", x, bottom + height * 0.16, x, top - height * 0.16, 1.5)
        for i, y in enumerate((bottom + height * 0.34, cy, top - height * 0.34)):
            line(f"bar_{i+1}", left + width * 0.23, y, right - width * 0.23, y, 1.5)
    elif kind == "cross_connect":
        shape = page.DrawRectangle(left + width * 0.2, bottom + height * 0.22,
                                  right - width * 0.2, top - height * 0.22)
        shape.CellsU("FillForegndTrans").FormulaU = "100%"
        _set_rgb(shape, "LineColor", line_rgb)
        shape.CellsU("LineWeight").FormulaU = "1.5 pt"
        _tag_shape(shape, f"{scene_id}_panel", "symbol_")
        shapes.append(shape)
        line("cross_a", left + width * 0.28, bottom + height * 0.3,
             right - width * 0.28, top - height * 0.3, 1.0)
        line("cross_b", left + width * 0.28, top - height * 0.3,
             right - width * 0.28, bottom + height * 0.3, 1.0)
    elif kind == "unknown_equipment":
        shape = page.DrawRectangle(left + width * 0.16, bottom + height * 0.16,
                                  right - width * 0.16, top - height * 0.16)
        shape.CellsU("FillForegndTrans").FormulaU = "100%"
        _set_rgb(shape, "LineColor", line_rgb)
        shape.CellsU("LineWeight").FormulaU = "1.5 pt"
        _tag_shape(shape, f"{scene_id}_body", "symbol_")
        shapes.append(shape)
        for i, y in enumerate((bottom + height * 0.38, cy, top - height * 0.38)):
            line(f"panel_{i+1}", left + width * 0.25, y, right - width * 0.25, y, 1.0)
        for i, x in enumerate((left + width * 0.31, cx, right - width * 0.31)):
            port = page.DrawOval(x - width * 0.025, cy - height * 0.025,
                                 x + width * 0.025, cy + height * 0.025)
            port.CellsU("FillForegndTrans").FormulaU = "100%"
            _set_rgb(port, "LineColor", line_rgb)
            port.CellsU("LineWeight").FormulaU = "1 pt"
            _tag_shape(port, f"{scene_id}_port_{i+1}", "symbol_")
            shapes.append(port)
    else:
        raise ValueError(f"Unsupported editable network symbol type: {symbol_type!r}.")
    return shapes


def _set_user_cell(shape: Any, name: str, formula: str) -> None:
    cell_name = "User." + re.sub(r"[^A-Za-z0-9_]", "_", name)
    try:
        shape.CellsU(cell_name).FormulaU = formula
    except Exception:
        shape.AddNamedRow(VIS_SECTION_USER, cell_name.split(".", 1)[1], 0)
        shape.CellsU(cell_name).FormulaU = formula


def _nearest_text_edge_point(origin: tuple[float, float],
                            bbox: tuple[float, float, float, float],
                            gap_in: float = 0.02) -> list[float]:
    """Return a point just outside the nearest side of a text box for an arrow tip."""
    left, bottom, right, top = bbox
    x, y = origin
    candidates = [
        (left - gap_in, min(top, max(bottom, y))),
        (right + gap_in, min(top, max(bottom, y))),
        (min(right, max(left, x)), bottom - gap_in),
        (min(right, max(left, x)), top + gap_in),
    ]
    chosen = min(candidates, key=lambda point: math.dist(origin, point))
    return [float(chosen[0]), float(chosen[1])]


def _route_auto_line_annotations(annotations: list[dict[str, Any]],
                                 obstacles: list[dict[str, Any]],
                                 object_for_element: dict[str, str],
                                 subobject_for_element: dict[str, str],
                                 subobject_parent: dict[str, str],
                                 interface_meta: dict[str, dict[str, Any]] | None = None,
                                 page_bounds: dict[str, float] | None = None,
                                 connected_wires: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Route every line annotation around device, object, and text bounds."""
    summaries: list[dict[str, Any]] = []
    text_obstacles = [
        {"scene_id": str(entry.get("scene_id", "annotation")) + "_text",
         "bbox_page_in": list(entry["bbox_page_in"]), "kind": "text"}
        for entry in annotations
        if str(entry.get("kind", "text")) in {"text", "table"} and entry.get("bbox_page_in")
    ]
    all_obstacles = [*obstacles, *text_obstacles]
    wire_exit_obstacles: list[dict[str, Any]] = []
    if interface_meta and connected_wires:
        port_plan = []
        exit_side_by_interface: dict[str, str] = {}
        for wire in connected_wires:
            for interface_key, side_key in (("source_interface_id", "source_side"),
                                            ("target_interface_id", "target_side")):
                interface_id = str(wire.get(interface_key, ""))
                side = str(wire.get(side_key, ""))
                if interface_id and side:
                    exit_side_by_interface[interface_id] = side
        for interface_id, meta in interface_meta.items():
            port_plan.append({"scene_id": str(interface_id),
                              "center_x_page_in": float(meta["center_x_page_in"]),
                              "center_y_page_in": float(meta["center_y_page_in"]),
                              "width_in": float(meta["width_in"]),
                              "height_in": float(meta["height_in"]),
                              "rotation_deg": float(meta.get("rotation_deg", 0)),
                              "side": exit_side_by_interface.get(str(interface_id),
                                                                  str(meta.get("side", "")))} )
        for scene_id, bbox in _native_interface_exit_obstacles(
                {"ports": port_plan, "wires": connected_wires}):
            wire_exit_obstacles.append({"scene_id": scene_id,
                                        "bbox_page_in": list(bbox),
                                        "kind": "wire_exit"})
    annotation_by_id = {str(entry.get("scene_id", "")): entry for entry in annotations
                        if str(entry.get("kind", "text")) in {"text", "table"}}
    for entry in annotations:
        if str(entry.get("kind", "text")) != "line":
            continue
        scene_id = str(entry.get("scene_id", "line"))
        points = entry.get("points_page_in")
        if not isinstance(points, list) or len(points) < 2:
            raise ValueError(f"Auto-routed line annotation {scene_id} needs at least two page points.")
        allowed = {str(value) for value in entry.get("allowed_obstacle_ids", []) if str(value)}
        source_element = str(entry.get("source_element_id", ""))
        parent_id = subobject_for_element.get(source_element, "") or object_for_element.get(source_element, "")
        while parent_id:
            allowed.add(parent_id)
            parent_id = subobject_parent.get(parent_id, "")
        source_interface = str(entry.get("source_interface_id", ""))
        annotation_exit_obstacles = [item for item in wire_exit_obstacles
                                     if str(item.get("scene_id", "")) !=
                                     "interface_exit:" + source_interface]
        blocked_items = [item for item in all_obstacles
                         if str(item.get("scene_id", "")) not in allowed and
                         len(item.get("bbox_page_in", [])) == 4]
        blocked_items.extend(annotation_exit_obstacles)
        blocked = [tuple(float(value) for value in item["bbox_page_in"])
                   for item in blocked_items]
        clearance = max(0.04, float(entry.get("route_clearance_in", 0.04)))
        annotation_bounds = None
        if page_bounds:
            page_width = float(page_bounds.get("page_width_in", 0))
            page_height = float(page_bounds.get("page_height_in", 0))
            if page_width > 0 and page_height > 0:
                annotation_bounds = (0.0, 0.0, page_width, page_height)
        target_text_id = str(entry.get("target_text_id", ""))
        target_text = annotation_by_id.get(target_text_id) if target_text_id else None
        if target_text_id and target_text is None:
            raise ValueError(f"Auto-routed annotation {scene_id} names missing target text {target_text_id!r}.")
        target_text_reposition = None

        def move_anchor_to_clear_space(anchor: list[float], hint: list[float]) -> dict[str, Any] | None:
            """Move a free annotation endpoint out of blocked geometry when needed."""
            containing = [item for item in blocked_items
                          if expanded_item(item)[0] < anchor[0] < expanded_item(item)[2]
                          and expanded_item(item)[1] < anchor[1] < expanded_item(item)[3]]
            if not containing:
                return None
            boxes = [expanded_item(item) for item in containing]
            union = (min(box[0] for box in boxes), min(box[1] for box in boxes),
                     max(box[2] for box in boxes), max(box[3] for box in boxes))
            left, bottom, right, top = union

            def clear(candidate: list[float]) -> bool:
                return not any(expanded_item(item)[0] < candidate[0] < expanded_item(item)[2]
                               and expanded_item(item)[1] < candidate[1] < expanded_item(item)[3]
                               for item in blocked_items)

            candidates: list[list[float]] = []
            for gap in (0.015, 0.03, 0.06, 0.10, 0.18, 0.30, 0.50):
                candidates.extend([
                    [left - gap, anchor[1]], [right + gap, anchor[1]],
                    [anchor[0], bottom - gap], [anchor[0], top + gap],
                    [left - gap, bottom - gap], [left - gap, top + gap],
                    [right + gap, bottom - gap], [right + gap, top + gap],
                    [hint[0], bottom - gap], [hint[0], top + gap],
                    [left - gap, hint[1]], [right + gap, hint[1]],
                ])
            clear_candidates = [candidate for candidate in candidates if clear(candidate)]
            if not clear_candidates:
                raise ValueError(f"Auto-routed annotation {scene_id} endpoint {anchor} is inside blocks "
                                 f"{[item.get('scene_id') for item in containing]} and no nearby free point was found.")
            moved = min(clear_candidates,
                        key=lambda candidate: math.dist(anchor, candidate) +
                        0.05 * math.dist(candidate, hint))
            return {"from": list(anchor), "to": [float(moved[0]), float(moved[1])],
                    "escaped_blocks": [str(item.get("scene_id", "")) for item in containing]}

        def item_clearance(item: dict[str, Any]) -> float:
            item_id = str(item.get("scene_id", ""))
            if target_text_id and item_id == target_text_id + "_text":
                return 0.0
            if item.get("kind") == "text":
                return min(clearance, 0.02)
            return clearance

        def expanded_item(item: dict[str, Any]) -> tuple[float, float, float, float]:
            box = tuple(float(value) for value in item["bbox_page_in"])
            margin = item_clearance(item)
            return (box[0] - margin, box[1] - margin,
                    box[2] + margin, box[3] + margin)

        source_frame = source_element + "_frame" if source_element else ""
        terminal_exit_items = [item for item in blocked_items
                               if str(item.get("scene_id", "")) in {source_interface, source_frame}]
        terminal_exit_ids = {str(item.get("scene_id", "")) for item in terminal_exit_items}
        terminal_exit_segment_count = 0
        route_waypoints = [[float(point[0]), float(point[1])] for point in points]
        start_anchor_adjustment = None
        end_anchor_adjustment = None
        # Use the actual post-layout interface edge as the annotation origin.
        # PDF-derived helper arrows can retain stale seed coordinates after
        # objects are spaced; an explicit interface reference is authoritative.
        source_meta = (interface_meta or {}).get(source_interface)
        if source_meta:
            source_side = str(entry.get("source_interface_side") or source_meta.get("side", ""))
            source_box = _rotated_bbox_page(
                float(source_meta["center_x_page_in"]),
                float(source_meta["center_y_page_in"]),
                float(source_meta["width_in"]), float(source_meta["height_in"]),
                float(source_meta.get("rotation_deg", 0)))
            left, bottom, right, top = source_box
            cx = float(source_meta["center_x_page_in"])
            cy = float(source_meta["center_y_page_in"])
            anchor = {"right": [right, cy], "left": [left, cy],
                      "top": [cx, top], "bottom": [cx, bottom]}.get(source_side)
            if anchor is None:
                raise ValueError(f"Auto-routed annotation {scene_id} has invalid source interface side {source_side!r}.")
            route_waypoints[0] = [float(anchor[0]), float(anchor[1])]
        else:
            original_start = route_waypoints[0]
            start_anchor_adjustment = move_anchor_to_clear_space(original_start, route_waypoints[1])
            if start_anchor_adjustment:
                route_waypoints[0] = start_anchor_adjustment["to"]
        target_waypoint_count = len(route_waypoints)
        if target_text_id and target_text is not None and len(route_waypoints) >= 2:
            text_bbox = _bbox4(target_text.get("bbox_page_in"),
                               f"target text {target_text_id} bbox_page_in")
            previous_point = tuple(route_waypoints[-2])
            preferred_target_point = _nearest_text_edge_point(previous_point, text_bbox)
            # Keep the arrow tip on its own text, but avoid choosing a boundary
            # point occupied by a neighboring label or interface. Avoid
            # corners as well: an orthogonal route can otherwise run along the
            # target text border instead of pointing into a readable segment.
            target_obstacle_id = target_text_id + "_text"
            def target_anchor_clear(point: list[float]) -> bool:
                px, py = float(point[0]), float(point[1])
                for item in blocked_items:
                    if str(item.get("scene_id", "")) == target_obstacle_id:
                        continue
                    left, bottom, right, top = expanded_item(item)
                    if left - 0.01 <= px <= right + 0.01 and bottom - 0.01 <= py <= top + 0.01:
                        return False
                return True

            approach_distance = max(0.12, clearance + 0.08)
            def find_feasible_approaches(
                    candidate_bbox: tuple[float, float, float, float]
                    ) -> list[tuple[float, list[float], list[float], str]]:
                left, bottom, right, top = candidate_bbox
                fractions = (0.10, 0.25, 0.50, 0.75, 0.90)
                edge_candidates = [
                    [left + (right - left) * fraction, bottom] for fraction in fractions
                ] + [
                    [left + (right - left) * fraction, top] for fraction in fractions
                ] + [
                    [left, bottom + (top - bottom) * fraction] for fraction in fractions
                ] + [
                    [right, bottom + (top - bottom) * fraction] for fraction in fractions
                ]
                approaches: list[tuple[float, list[float], list[float], str]] = []
                for candidate in edge_candidates:
                    target_point = [float(candidate[0]), float(candidate[1])]
                    target_side = min(
                        (("left", abs(target_point[0] - left)),
                         ("right", abs(target_point[0] - right)),
                         ("bottom", abs(target_point[1] - bottom)),
                         ("top", abs(target_point[1] - top))),
                        key=lambda pair: pair[1])[0]
                    tangent_margin = (min(0.04, (top - bottom) * 0.25)
                                      if target_side in {"left", "right"}
                                      else min(0.04, (right - left) * 0.25))
                    if target_side in {"left", "right"}:
                        target_point[1] = min(top - tangent_margin,
                                              max(bottom + tangent_margin, target_point[1]))
                        approach_point = [left - approach_distance, target_point[1]] if target_side == "left" \
                                         else [right + approach_distance, target_point[1]]
                    else:
                        target_point[0] = min(right - tangent_margin,
                                              max(left + tangent_margin, target_point[0]))
                        approach_point = [target_point[0], bottom - approach_distance] if target_side == "bottom" \
                                         else [target_point[0], top + approach_distance]
                    if target_anchor_clear(target_point) and target_anchor_clear(approach_point):
                        score = (math.dist(target_point, preferred_target_point) +
                                 0.05 * math.dist(target_point, previous_point))
                        approaches.append((score, target_point, approach_point, target_side))
                return approaches

            def routeable_approaches(
                    candidates: list[tuple[float, list[float], list[float], str]]
                    ) -> list[tuple[float, list[float], list[float], str]]:
                # Only accept a direct orthogonal path for annotation leaders.
                # A global visibility-graph detour can wrap around the page
                # and create a wall that blocks unrelated network cables.
                route_boxes = [expanded_item(item) for item in blocked_items
                               if str(item.get("scene_id", "")) not in terminal_exit_ids and
                               not (str(item.get("scene_id", "")) == target_obstacle_id)]
                # Check one nearby target point on every side before choosing
                # an edge. The closest point can be separated from its label
                # by a wall even when another edge has a short, clear approach.
                ranked_by_side: dict[str, tuple[float, list[float], list[float], str]] = {}
                for row in sorted(candidates, key=lambda item: item[0]):
                    ranked_by_side.setdefault(row[3], row)
                origin = (float(route_waypoints[0][0]), float(route_waypoints[0][1]))

                def direct_orthogonal_route(
                        start: tuple[float, float], end: tuple[float, float]
                        ) -> list[list[float]] | None:
                    bends = ((start[0], end[1]), (end[0], start[1]))
                    valid: list[list[list[float]]] = []
                    for bend in bends:
                        path: list[list[float]] = [[float(start[0]), float(start[1])]]
                        if math.dist(path[0], bend) > 1e-8:
                            path.append([float(bend[0]), float(bend[1])])
                        if math.dist(path[-1], end) > 1e-8:
                            path.append([float(end[0]), float(end[1])])
                        if all(not _segment_enters_bbox(first, last, box, clearance=0.005)
                               for first, last in zip(path, path[1:]) for box in route_boxes):
                            valid.append(path)
                    return min(valid, key=lambda path: sum(
                        math.dist(first, last) for first, last in zip(path, path[1:])),
                        default=None)

                direct_candidates = []
                for score, target_point, approach_point, side in ranked_by_side.values():
                    first_path = direct_orthogonal_route(
                        origin, (float(approach_point[0]), float(approach_point[1])))
                    last_path = direct_orthogonal_route(
                        (float(approach_point[0]), float(approach_point[1])),
                        (float(target_point[0]), float(target_point[1])))
                    if first_path is None or last_path is None:
                        continue
                    route_length = sum(math.dist(first, last)
                                       for path in (first_path, last_path)
                                       for first, last in zip(path, path[1:]))
                    direct_candidates.append((route_length + 0.02 * score,
                                              target_point, approach_point, side))
                if direct_candidates:
                    return sorted(direct_candidates, key=lambda row: row[0])
                return []

            feasible_approaches = routeable_approaches(
                find_feasible_approaches(text_bbox))
            direct_to_target = min((math.dist(route_waypoints[0], row[2]) +
                                    math.dist(row[2], row[1]) for row in feasible_approaches),
                                   default=math.inf)
            excessive_detour = (bool(feasible_approaches) and
                                feasible_approaches[0][0] > max(2.0, direct_to_target * 1.6))
            reposition_target = not feasible_approaches or excessive_detour
            baseline_placement_cost = (feasible_approaches[0][0]
                                       if feasible_approaches else math.inf)
            if reposition_target:
                # If every approach is blocked, or the only clear route makes
                # a large detour, move the editable label within its owner and
                # compare actual route lengths before accepting a new position.
                own_text_obstacle = next((item for item in blocked_items
                                          if str(item.get("scene_id", "")) == target_obstacle_id), None)
                owner_boxes = [tuple(float(value) for value in item["bbox_page_in"])
                               for item in all_obstacles
                               if str(item.get("scene_id", "")) in allowed and
                               len(item.get("bbox_page_in", [])) == 4 and
                               _rect_contains(tuple(float(value) for value in item["bbox_page_in"]),
                                              text_bbox, tol=0.005)]
                owner_box = min(owner_boxes, key=lambda box: (box[2] - box[0]) * (box[3] - box[1])) \
                    if owner_boxes else None
                has_owner_frame = owner_box is not None
                if owner_box is None:
                    # Free-standing PDF callouts have no owning object frame.
                    # Give them a bounded placement region around their source
                    # and current label so a clear edge can still be found.
                    if page_bounds:
                        page_width = float(page_bounds.get("page_width_in", 0.0))
                        page_height = float(page_bounds.get("page_height_in", 0.0))
                        owner_box = (0.1, 0.1, page_width - 0.1, page_height - 0.1) \
                            if page_width > 0 and page_height > 0 else None
                    if owner_box is None:
                        anchor_x, anchor_y = route_waypoints[0]
                        owner_box = (min(text_bbox[0], anchor_x) - 3.0,
                                     min(text_bbox[1], anchor_y) - 3.0,
                                     max(text_bbox[2], anchor_x) + 3.0,
                                     max(text_bbox[3], anchor_y) + 3.0)
                if own_text_obstacle is not None and owner_box is not None:
                    original_box = text_bbox
                    width, height = original_box[2] - original_box[0], original_box[3] - original_box[1]
                    fine_step = 0.05
                    page_box = ((0.0, 0.0,
                                 float(page_bounds.get("page_width_in", 0.0)),
                                 float(page_bounds.get("page_height_in", 0.0)))
                                if page_bounds else None)
                    # Keep the annotation inside its owner when possible. If
                    # its ports and callouts fill that region, allow a nearby
                    # position just outside the owner, still on-page and still
                    # connected to the same target text by the routed leader.
                    near_box = (owner_box[0] - 0.5, owner_box[1] - 0.5,
                                owner_box[2] + 0.5, owner_box[3] + 0.5)
                    scopes = [(owner_box, 1.5), (near_box, 3.0)]
                    if page_box and page_box[2] > 0 and page_box[3] > 0:
                        scopes = [(owner_box, 1.5),
                                  ((max(0.1, near_box[0]), max(0.1, near_box[1]),
                                    min(page_box[2] - 0.1, near_box[2]),
                                    min(page_box[3] - 0.1, near_box[3])), 3.0)]
                    best_placement = None
                    best_placement_cost = baseline_placement_cost
                    seen_offsets: set[tuple[float, float]] = set()
                    for search_box, max_shift in scopes:
                        origin_x, origin_y = route_waypoints[0]
                        original_center_x = (original_box[0] + original_box[2]) / 2
                        original_center_y = (original_box[1] + original_box[3]) / 2
                        offset_set: set[tuple[float, float]] = set()
                        # Coarse grid covers the local owner area without
                        # enumerating thousands of 0.05-in translations.
                        coarse_step = 0.25
                        coarse_count = int(math.ceil(max_shift / coarse_step))
                        for ix in range(-coarse_count, coarse_count + 1):
                            for iy in range(-coarse_count, coarse_count + 1):
                                dx, dy = ix * coarse_step, iy * coarse_step
                                if (dx or dy) and math.hypot(dx, dy) <= max_shift + 1e-9:
                                    offset_set.add((dx, dy))
                        # Add fine candidates around positions that place the
                        # note just above, below, left, or right of its leader
                        # source. These solve narrow gaps between object frames.
                        min_cx = search_box[0] + width / 2 + 0.005
                        max_cx = search_box[2] - width / 2 - 0.005
                        min_cy = search_box[1] + height / 2 + 0.005
                        max_cy = search_box[3] - height / 2 - 0.005
                        if min_cx <= max_cx and min_cy <= max_cy:
                            clamp = lambda value, low, high: min(high, max(low, value))
                            preferred_centers: list[tuple[float, float]] = []
                            for gap in (0.12, 0.25, 0.5, 1.0, 1.5, 2.0, 2.5):
                                preferred_centers.extend((
                                    (origin_x, origin_y - height / 2 - gap),
                                    (origin_x, origin_y + height / 2 + gap),
                                    (origin_x - width / 2 - gap, origin_y),
                                    (origin_x + width / 2 + gap, origin_y),
                                ))
                            for center_x, center_y in preferred_centers:
                                center_x = clamp(center_x, min_cx, max_cx)
                                center_y = clamp(center_y, min_cy, max_cy)
                                for ix in range(-2, 3):
                                    for iy in range(-2, 3):
                                        candidate_x = center_x + ix * fine_step
                                        candidate_y = center_y + iy * fine_step
                                        dx = candidate_x - original_center_x
                                        dy = candidate_y - original_center_y
                                        if math.hypot(dx, dy) <= max_shift + 1e-9:
                                            offset_set.add((round(dx, 6), round(dy, 6)))
                        offsets = list(offset_set)
                        offsets.sort(key=lambda pair: (
                            math.dist((original_center_x + pair[0], original_center_y + pair[1]),
                                      (origin_x, origin_y)) + 0.3 * math.hypot(*pair),
                            math.hypot(*pair), pair[1], pair[0]))
                        positions_checked = 0
                        for dx, dy in offsets:
                            offset_key = (round(dx, 6), round(dy, 6))
                            if offset_key in seen_offsets:
                                continue
                            candidate_box = (original_box[0] + dx, original_box[1] + dy,
                                             original_box[2] + dx, original_box[3] + dy)
                            if not _rect_contains(search_box, candidate_box, tol=-0.005):
                                continue
                            if page_box and (candidate_box[0] < page_box[0] + 0.1 or
                                             candidate_box[1] < page_box[1] + 0.1 or
                                             candidate_box[2] > page_box[2] - 0.1 or
                                             candidate_box[3] > page_box[3] - 0.1):
                                continue
                            anchor_x, anchor_y = route_waypoints[0]
                            if (candidate_box[0] - 0.01 <= anchor_x <= candidate_box[2] + 0.01 and
                                    candidate_box[1] - 0.01 <= anchor_y <= candidate_box[3] + 0.01):
                                continue
                            if any(_rect_clearance(candidate_box,
                                                   tuple(float(value) for value in item["bbox_page_in"]))
                                   < item_clearance(item) - 1e-8
                                   for item in blocked_items
                                   if str(item.get("scene_id", "")) != target_obstacle_id):
                                continue
                            # An offset outside the owner is invalid in the
                            # first scope but may be valid in the nearby scope.
                            # Mark only candidates that reached route scoring,
                            # otherwise the first scope suppresses that retry.
                            seen_offsets.add(offset_key)
                            # Count only valid free placements. Counting a
                            # few offsets before collision checks can
                            # spend the whole search budget on labels that are
                            # still on top of titles, devices, or other notes.
                            positions_checked += 1
                            if positions_checked > 4:
                                break
                            candidate_approaches = routeable_approaches(
                                find_feasible_approaches(candidate_box))
                            if candidate_approaches:
                                placement_cost = candidate_approaches[0][0] + 0.3 * math.hypot(dx, dy)
                                if placement_cost < best_placement_cost - 0.05:
                                    best_placement_cost = placement_cost
                                    best_placement = (candidate_box, candidate_approaches)
                        # Also search just outside the immediate owner when
                        # its best internal placement still forces a long
                        # leader around a wall. Compare both scopes by the
                        # same route-length cost before choosing.
                    if best_placement is not None:
                        text_bbox, feasible_approaches = best_placement
                        target_text["bbox_page_in"] = list(text_bbox)
                        own_text_obstacle["bbox_page_in"] = list(text_bbox)
                        target_text_reposition = {
                            "from_bbox_page_in": list(original_box),
                            "to_bbox_page_in": list(text_bbox),
                            "kept_inside_owner": (_rect_contains(owner_box, text_bbox, tol=0.005)
                                                  if has_owner_frame else None),
                        }
                if not feasible_approaches:
                    raise ValueError(f"Auto-routed annotation {scene_id} has no clear edge/approach pair "
                                     f"for target text {target_text_id}; automatic label relocation found no "
                                     "clear on-page position near its owner.")
            _, target_point, approach_point, target_side = min(feasible_approaches, key=lambda row: row[0])
            route_waypoints = [route_waypoints[0], approach_point, target_point]
            entry["_route_target_text_id"] = target_text_id
            entry["_route_target_point_page_in"] = target_point
            entry["_route_target_approach_side"] = target_side
        elif len(route_waypoints) >= 2:
            end_anchor_adjustment = move_anchor_to_clear_space(route_waypoints[-1], route_waypoints[-2])
            if end_anchor_adjustment:
                route_waypoints[-1] = end_anchor_adjustment["to"]
        source_exit_path: list[list[float]] = []
        if source_meta and source_interface:
            source_port = {**source_meta, "side": source_side}
            source_blockers = [(str(item.get("scene_id", "")),
                                tuple(float(value) for value in item["bbox_page_in"]))
                               for item in blocked_items]
            try:
                source_exit_path = _find_clear_endpoint_stub_path(
                    tuple(route_waypoints[0]), source_port, source_interface,
                    source_blockers, clearance=clearance, bounds=annotation_bounds)
            except ValueError as exc:
                raise ValueError(f"Auto-routed annotation {scene_id} cannot leave source "
                                 f"interface {source_interface} without crossing a block: {exc}") from exc
        endpoint_extension = 0.0
        if entry.get("flexible_end") and not target_text_id and len(route_waypoints) >= 2:
            origin = route_waypoints[-2]
            endpoint = route_waypoints[-1]
            vector_x, vector_y = endpoint[0] - origin[0], endpoint[1] - origin[1]
            vector_length = math.hypot(vector_x, vector_y)
            if vector_length > 1e-9:
                vector_x, vector_y = vector_x / vector_length, vector_y / vector_length

                def endpoint_blockers(point: list[float]) -> list[str]:
                    result = []
                    for item in blocked_items:
                        padded = expanded_item(item)
                        if padded[0] < point[0] < padded[2] and padded[1] < point[1] < padded[3]:
                            result.append(str(item.get("scene_id", "")))
                    return result

                hit_ids = endpoint_blockers(endpoint)
                if hit_ids:
                    step = max(0.05, clearance)
                    for index in range(1, int(math.ceil(6.0 / step)) + 1):
                        distance = step * index
                        candidate = [endpoint[0] + vector_x * distance,
                                     endpoint[1] + vector_y * distance]
                        if not endpoint_blockers(candidate):
                            route_waypoints[-1] = candidate
                            endpoint_extension = distance
                            break
                    else:
                        raise ValueError(f"Auto-routed annotation {scene_id} cannot extend its end "
                                         f"past blockers {hit_ids} within 6.00 in.")
        entry["_auto_end_extension_in"] = endpoint_extension
        blocked = [expanded_item(item) for item in blocked_items]
        skipped_waypoints: list[dict[str, Any]] = []
        clear_waypoints = [route_waypoints[0]]
        for waypoint_index, point in enumerate(route_waypoints[1:-1], 1):
            containing = []
            for item in blocked_items:
                padded = expanded_item(item)
                if padded[0] < point[0] < padded[2] and padded[1] < point[1] < padded[3]:
                    containing.append(str(item.get("scene_id", "")))
            if containing:
                skipped_waypoints.append({"index": waypoint_index,
                                          "point_page_in": point,
                                          "blocked_by": containing})
                continue
            clear_waypoints.append(point)
        clear_waypoints.append(route_waypoints[-1])
        if source_exit_path:
            clear_waypoints[0] = source_exit_path[-1]
            routed = [list(point) for point in source_exit_path]
        else:
            routed = [clear_waypoints[0]]
        for leg_index, (first, last) in enumerate(zip(clear_waypoints, clear_waypoints[1:])):
            leg_blocked = ([expanded_item(item) for item in blocked_items
                            if str(item.get("scene_id", "")) not in terminal_exit_ids]
                           if leg_index == 0 and terminal_exit_ids and not source_exit_path else blocked)
            start_point = (float(first[0]), float(first[1]))
            end_point = (float(last[0]), float(last[1]))
            try:
                leg = _orthogonal_route_around_boxes(
                    start_point, end_point, leg_blocked, clearance=0.0,
                    bounds=annotation_bounds)
            except ValueError as exc:
                blocked_ids = []
                for item in blocked_items:
                    if str(item.get("scene_id", "")) in terminal_exit_ids and leg_index == 0:
                        continue
                    padded = expanded_item(item)
                    if any(padded[0] < point[0] < padded[2] and
                           padded[1] < point[1] < padded[3]
                           for point in (start_point, end_point)):
                        blocked_ids.append(str(item.get("scene_id", "")))
                raise ValueError(f"Auto-routed annotation {scene_id} leg {leg_index + 1} "
                                 f"from {start_point} to {end_point} has blocked anchors "
                                 f"inside {blocked_ids}: {exc}") from exc
            if leg_index == 0:
                terminal_exit_segment_count = (min(1, max(0, len(leg) - 1))
                                               if terminal_exit_ids and not source_exit_path else 0)
                for item in terminal_exit_items:
                    raw_box = tuple(float(value) for value in item["bbox_page_in"])
                    if any(_segment_enters_bbox(a, b, raw_box) for a, b in zip(leg, leg[1:])):
                        raise ValueError(f"Auto-routed annotation {scene_id} enters its source "
                                         f"interface/device block {item.get('scene_id')}.")
            routed.extend([[float(point[0]), float(point[1])] for point in leg[1:]])
        compact: list[list[float]] = []
        for point in routed:
            if not compact or math.dist(compact[-1], point) > 1e-8:
                compact.append(point)
        for segment_index, (first, last) in enumerate(zip(compact, compact[1:])):
            segment_items = ([item for item in blocked_items
                              if str(item.get("scene_id", "")) not in terminal_exit_ids]
                             if segment_index < terminal_exit_segment_count and terminal_exit_ids
                             else blocked_items)
            source_stub_segment_count = max(0, len(source_exit_path) - 1)
            padded_hit = False
            padded_hit_ids: list[str] = []
            for item in segment_items:
                item_id = str(item.get("scene_id", ""))
                # The first source-exit segments must touch the originating
                # interface; their clearance envelope necessarily overlaps it.
                if (source_exit_path and segment_index < source_stub_segment_count
                        and item_id == source_interface):
                    continue
                # The last segment is required to terminate at the target
                # text edge. Allow boundary contact, while still rejecting
                # any path that enters the text interior.
                if (target_text_id and segment_index == len(compact) - 2
                        and item_id == target_obstacle_id):
                    raw_box = tuple(float(value) for value in item["bbox_page_in"])
                    if _segment_enters_bbox(first, last, raw_box, clearance=0.0):
                        padded_hit = True
                        padded_hit_ids.append(item_id)
                        break
                    continue
                if _segment_enters_bbox(first, last, expanded_item(item)):
                    padded_hit = True
                    padded_hit_ids.append(item_id)
                    break
            raw_exit_hit = (segment_index < terminal_exit_segment_count and any(
                _segment_enters_bbox(first, last, tuple(float(v) for v in item["bbox_page_in"]))
                for item in terminal_exit_items))
            if padded_hit or raw_exit_hit:
                raise ValueError(f"Auto-routed annotation {scene_id} segment {segment_index + 1} "
                                 f"from {first} to {last} still violates its {clearance:.3f} in clearance; "
                                 f"blockers={padded_hit_ids}.")
        entry["points_page_in"] = compact
        entry["_auto_routed_by_builder"] = True
        entry["_route_allowed_obstacle_ids"] = sorted(allowed)
        if terminal_exit_ids:
            entry["_route_exit_element_id"] = source_element
            entry["_route_exit_segment_count"] = terminal_exit_segment_count
        line_half_width = max(0.005, float(entry.get("line_width_pt", 1.0)) / 144.0)
        for segment_index, (first, last) in enumerate(zip(compact, compact[1:]), 1):
            line_obstacle = {
                "scene_id": f"{scene_id}_segment_{segment_index}",
                "bbox_page_in": [min(first[0], last[0]) - line_half_width,
                                 min(first[1], last[1]) - line_half_width,
                                 max(first[0], last[0]) + line_half_width,
                                 max(first[1], last[1]) + line_half_width],
                "kind": "annotation_line",
            }
            obstacles.append(line_obstacle)
            all_obstacles.append(line_obstacle)
        summaries.append({"scene_id": scene_id, "waypoints_before": target_waypoint_count,
                          "route_points_after": len(compact),
                          "start_anchor_adjustment": start_anchor_adjustment,
                          "end_anchor_adjustment": end_anchor_adjustment,
                          "target_text_id": target_text_id or None,
                          "target_text_reposition": target_text_reposition,
                          "target_point_page_in": entry.get("_route_target_point_page_in"),
                          "target_approach_side": entry.get("_route_target_approach_side"),
                          "skipped_blocked_waypoints": skipped_waypoints,
                          "route_clearance_in": clearance,
                          "endpoint_extension_in": endpoint_extension,
                          "allowed_obstacle_ids": sorted(allowed),
                          "source_exit_element_id": source_element if terminal_exit_ids else None,
                          "route_points_page_in": compact})
    return summaries


def _draw_annotation(page: Any, entry: dict[str, Any]) -> int:
    scene_id = str(entry["scene_id"])
    kind = str(entry.get("kind", "text"))
    if kind == "line":
        points = entry.get("points_page_in")
        if not isinstance(points, list) or len(points) < 2:
            raise ValueError(f"Line annotation {scene_id} needs at least two page points.")
        color = entry.get("line_rgb", [0, 0, 0])
        dash_patterns = {"solid": "1", "dash": "2", "dot": "3",
                         "dash_dot": "4", "dash_dot_dot": "5"}
        arrow_types = {"none": "0", "open": "2", "filled": "4",
                       "stealth": "5", "diamond": "8", "oval": "10"}
        dash_name = entry.get("dash")
        if dash_name is not None and dash_name not in dash_patterns:
            raise ValueError(f"Line annotation {scene_id} has unsupported dash pattern {dash_name!r}.")
        begin_arrow = entry.get("begin_arrow", "none")
        end_arrow = entry.get("end_arrow", "none")
        if begin_arrow not in arrow_types or end_arrow not in arrow_types:
            raise ValueError(f"Line annotation {scene_id} has an unsupported arrow type.")
        for index, (a, b) in enumerate(zip(points, points[1:]), 1):
            shape = page.DrawLine(float(a[0]), float(a[1]), float(b[0]), float(b[1]))
            _set_rgb(shape, "LineColor", color)
            shape.CellsU("LineWeight").FormulaU = f"{float(entry.get('line_width_pt', 1.0)):g} pt"
            if dash_name is not None:
                shape.CellsU("LinePattern").FormulaU = dash_patterns[dash_name]
            if index == 1:
                shape.CellsU("BeginArrow").FormulaU = arrow_types[begin_arrow]
            if index == len(points) - 1:
                shape.CellsU("EndArrow").FormulaU = arrow_types[end_arrow]
            auto_route = bool(entry.get("_auto_routed_by_builder"))
            _tag_shape(shape, f"{scene_id}_{index}",
                       "annotation_auto_" if auto_route else "annotation_")
            _set_user_cell(shape, "AnnotationLine", "TRUE")
            if auto_route:
                _set_user_cell(shape, "RouteAuto", "TRUE")
                _set_user_cell(shape, "RouteClearanceIn",
                               f"{float(entry.get('route_clearance_in', 0.12)):g}")
                if index == len(points) - 1 and entry.get("_route_target_text_id"):
                    _set_user_cell(shape, "RouteTargetText",
                                   '"' + str(entry["_route_target_text_id"]).replace('"', '""') + '"')
                allowed = entry.get("_route_allowed_obstacle_ids",
                                    entry.get("allowed_obstacle_ids", []))
                if allowed:
                    value = "|".join(str(item) for item in allowed)
                    _set_user_cell(shape, "RouteAllowedFrames",
                                   '"' + value.replace('"', '""') + '"')
                if index <= int(entry.get("_route_exit_segment_count", 0)) and entry.get("_route_exit_element_id"):
                    exit_id = str(entry["_route_exit_element_id"])
                    _set_user_cell(shape, "RouteExitElement", '"' + exit_id.replace('"', '""') + '"')
        return max(1, len(points) - 1)
    bbox = _bbox4(entry.get("bbox_page_in"), f"annotation {scene_id} bbox_page_in")
    if kind == "table":
        rows = entry.get("cells")
        if not isinstance(rows, list) or not rows or not isinstance(rows[0], list):
            raise ValueError(f"Table annotation {scene_id} requires a non-empty cells matrix.")
        row_count = len(rows)
        col_count = max(len(row) for row in rows)
        left, bottom, right, top = bbox
        col_widths = entry.get("column_widths_in") or [(right - left) / col_count] * col_count
        row_heights = entry.get("row_heights_in") or [(top - bottom) / row_count] * row_count
        if len(col_widths) != col_count or len(row_heights) != row_count:
            raise ValueError(f"Table annotation {scene_id} width/height arrays do not match its cells.")
        if abs(sum(float(v) for v in col_widths) - (right - left)) > 0.03 or \
                abs(sum(float(v) for v in row_heights) - (top - bottom)) > 0.03:
            raise ValueError(f"Table annotation {scene_id} dimensions do not match its cell sizes.")
        line_rgb = entry.get("line_rgb", [60, 60, 60])
        weight = float(entry.get("line_width_pt", 0.6))
        for r in range(row_count + 1):
            y = top - sum(float(v) for v in row_heights[:r])
            shape = page.DrawLine(left, y, right, y)
            _set_rgb(shape, "LineColor", line_rgb)
            shape.CellsU("LineWeight").FormulaU = f"{weight:g} pt"
            _tag_shape(shape, f"{scene_id}_row_{r+1}", "annotation_")
        for c in range(col_count + 1):
            x = left + sum(float(v) for v in col_widths[:c])
            shape = page.DrawLine(x, bottom, x, top)
            _set_rgb(shape, "LineColor", line_rgb)
            shape.CellsU("LineWeight").FormulaU = f"{weight:g} pt"
            _tag_shape(shape, f"{scene_id}_col_{c+1}", "annotation_")
        count = row_count + col_count + 2
        for r, row in enumerate(rows):
            for c in range(col_count):
                value = str(row[c]) if c < len(row) else ""
                if not value:
                    continue
                x1 = left + sum(float(v) for v in col_widths[:c])
                x2 = x1 + float(col_widths[c])
                y2 = top - sum(float(v) for v in row_heights[:r])
                y1 = y2 - float(row_heights[r])
                _draw_text_box(page, f"{scene_id}_r{r+1}_c{c+1}", value,
                               (x1, y1, x2, y2), font_size_pt=float(entry.get("font_size_pt", 7)),
                               bold=bool(entry.get("header_row") and r == 0),
                               align=str(entry.get("text_align", "left")), valign="middle")
                count += 1
        return count
    if kind == "rectangle":
        shape = page.DrawRectangle(*bbox)
        transparency = max(0.0, min(100.0, (1.0 - float(entry.get("fill_opacity", 0))) * 100.0))
        shape.CellsU("FillForegndTrans").FormulaU = f"{transparency:g}%"
        _set_rgb(shape, "FillForegnd", entry.get("fill_rgb", [255, 255, 255]))
        _set_rgb(shape, "LineColor", entry.get("line_rgb", [0, 0, 0]))
        shape.CellsU("LineWeight").FormulaU = f"{float(entry.get('line_width_pt', 1.0)):g} pt"
        shape.CellsU("LinePattern").FormulaU = "2" if entry.get("dash") == "dash" else "1"
        if entry.get("text"):
            _text_style(shape, str(entry["text"]), font_size_pt=float(entry.get("font_size_pt", 8)),
                        bold=bool(entry.get("bold", False)), align=str(entry.get("align", "left")),
                        valign=str(entry.get("valign", "middle")))
        _tag_shape(shape, scene_id, "annotation_")
        return 1
    shape = _draw_text_box(page, scene_id, str(entry.get("text", "")), bbox,
                           font_size_pt=float(entry.get("font_size_pt", 8)),
                           bold=bool(entry.get("bold", False)), align=str(entry.get("align", "left")),
                           valign=str(entry.get("valign", "middle")),
                           font_rgb=entry.get("font_rgb", [0, 0, 0]))
    return 1


@mcp.tool()
def build_network_page(input_vsdx: str, output_vsdx: str, page_name: str,
                       elements: list[dict[str, Any]], objects: list[dict[str, Any]] | None = None,
                       subobjects: list[dict[str, Any]] | None = None,
                       links: list[dict[str, Any]] | None = None,
                       annotations: list[dict[str, Any]] | None = None,
                       template_path: str = str(DEFAULT_TEMPLATE),
                       cisco_stencil_path: str = str(DEFAULT_CISCO_STENCIL),
                       overwrite: bool = False) -> dict[str, Any]:
    """Add complete Cisco-style equipment groups and native connected wires in one local operation.

    Each element gets a Cisco network master (or an editable ODF/DDF/cross-connect vector),
    its own dashed frame, editable label, optional native interface blocks, and object/site
    membership. Supply one element entry per physical device; separate devices with the same
    model/name are never merged. Device and object labels are embedded in their own editable
    frames and checked against icon/frame bounds. Optional subobjects add transparent dashed
    group frames inside a site or another subobject; their titles are text in the frame itself.
    Sibling object, subobject, and network-element blocks are checked for overlap, while
    parent-child frame containment is allowed. Links use the original dynamic wire masters
    and glue to native interface anchors.
    Object and subobject frames, annotations, compact editable tables, and connector waypoints
    are added in the same batch. The active page is resized to the final scene bounds so no placed device,
    interface, annotation, or wire route falls outside the page. All bounds and route points are
    absolute page inches. For PDF-derived diagrams, the caller must map these bounds from the
    source page and preserve the relative positions, order, and orientation of objects and
    equipment within objects; this builder does not arrange them on a grid. Make only minimal
    geometry changes to prevent text overlap or route wires around unrelated blocks, without
    changing the source topology.
    """
    source = _path(input_vsdx, extensions=(".vsdx",))
    output = _path(output_vsdx, extensions=(".vsdx",), must_exist=False)
    template = _path(template_path, extensions=(".vssx", ".vsdx"))
    cisco_file = _path(cisco_stencil_path, extensions=(".vssx", ".vsdx"))
    if output == source:
        raise ValueError("Output must be separate; the source VSDX is immutable.")
    if output.exists() and not overwrite:
        raise FileExistsError(output)
    if not isinstance(elements, list) or not elements:
        raise ValueError("Provide at least one network element in the elements array.")
    objects = objects or []
    subobjects = subobjects or []
    links = links or []
    annotations = annotations or []
    if (not isinstance(objects, list) or not isinstance(subobjects, list) or
            not isinstance(links, list) or not isinstance(annotations, list)):
        raise ValueError("objects, subobjects, links, and annotations must be arrays.")
    _prepare_interface_text_layout(elements, links, annotations)
    _prepare_element_text_layout(elements, objects, subobjects)
    owner_containment_corrections = _fit_elements_to_owner_bounds(
        elements, objects, subobjects, links, annotations)
    interface_owner_frame_corrections = _fit_blocks_to_interface_bounds(
        elements, objects, subobjects)
    standalone_interface_corrections: list[dict[str, Any]] = []
    standalone_interface_precheck_errors: list[dict[str, str]] = []
    for element in elements:
        if element.get("object_id") not in (None, "") or element.get("subobject_id") not in (None, ""):
            continue
        try:
            standalone_interface_corrections.extend(_auto_place_interface_labels(
                [element], objects, subobjects, links, annotations))
        except ValueError as exc:
            # A device may have no clear port side until its own frame is moved
            # locally below. Preserve this failure for diagnostics and retry in
            # the full interface pass after local placement.
            standalone_interface_precheck_errors.append({
                "scene_id": str(element.get("scene_id", "")), "error": str(exc)})
    auto_layout_corrections = _auto_place_standalone_elements(
        elements, objects, subobjects, links, annotations)
    annotation_auto_layout_corrections = _auto_place_text_annotations(
        elements, objects, subobjects, annotations, links=links)
    interface_auto_layout_corrections = _auto_place_interface_labels(
        elements, objects, subobjects, links, annotations)
    _validate_block_hierarchy(objects, subobjects, elements)
    temp = output.with_name(f".{output.stem}.{uuid.uuid4().hex}.pending.vsdx")
    backup = None
    if output.exists():
        backup = output.with_name(output.name + ".backup." + uuid.uuid4().hex[:8])
        shutil.copy2(output, backup)
    app = style_stencil = cisco_stencil = doc = None
    created_interfaces: dict[str, Any] = {}
    interface_meta: dict[str, dict[str, Any]] = {}
    created_wires: list[Any] = []
    wire_plan: list[dict[str, Any]] = []
    phase = "initialize"
    with _COM_LOCK:
        try:
            app = _start_visio()
            phase = "open source style stencil"
            style_stencil = _open(app, template, read_only=True)
            phase = "open Cisco Network Shapes stencil"
            cisco_stencil = _open(app, cisco_file, read_only=True)
            phase = "open source VSDX"
            doc = _open(app, source, read_only=False)
            phase = "select target page"
            page = doc.Pages.ItemU(page_name)
            phase = "resize page to editable scene"
            page_bounds = _resize_page_to_scene(page, elements, [*objects, *subobjects], links, annotations)
            phase = "load interface master"
            iface_master = style_stencil.Masters.ItemU(INTERFACE_MASTER)
            phase = "load Cisco masters"
            cisco_masters = cisco_stencil.Masters
            phase = "load red wire master"
            red_wire_master = style_stencil.Masters.ItemU(RED_MASTER)
            phase = "load green wire master"
            green_wire_master = style_stencil.Masters.ItemU(GREEN_MASTER)
            source_wire_masters = {RED_MASTER: red_wire_master, GREEN_MASTER: green_wire_master}
            document_wire_masters: dict[str, Any] = {}
            for master_name, source_master in source_wire_masters.items():
                embedded_name = EMBEDDED_WIRE_MASTER_NAMES[master_name]
                phase = "check embedded wire master " + master_name
                try:
                    candidate = doc.Masters.ItemU(embedded_name)
                    document_wire_masters[master_name] = (candidate if _same_signature(
                        _master_signature(source_master), _master_signature(candidate)) else None)
                except Exception:
                    document_wire_masters[master_name] = None
                if document_wire_masters[master_name] is None:
                    phase = "embed wire master " + master_name
                    embedded = doc.Masters.Drop(source_master, 0, 0)
                    try:
                        embedded.NameU = embedded_name
                    except Exception:
                        pass
                    document_wire_masters[master_name] = embedded

            object_bounds: dict[str, tuple[float, float, float, float]] = {}
            subobject_bounds: dict[str, tuple[float, float, float, float]] = {}
            subobject_parent: dict[str, str] = {}
            obstacles: list[dict[str, Any]] = []
            object_count = 0
            for entry in objects:
                scene_id = str(entry["scene_id"])
                phase = "draw object frame " + scene_id
                bbox = _bbox4(entry.get("bbox_page_in"), f"object {scene_id} bbox_page_in")
                left, bottom, right, top = bbox
                frame = page.DrawRectangle(left, bottom, right, top)
                frame.CellsU("FillForegndTrans").FormulaU = "0%"
                frame.CellsU("FillBkgndTrans").FormulaU = "0%"
                _set_rgb(frame, "FillForegnd", entry.get("fill_rgb", [242, 242, 242]))
                _set_rgb(frame, "LineColor", entry.get("line_rgb", [55, 55, 55]))
                frame.CellsU("LineWeight").FormulaU = f"{float(entry.get('line_width_pt', 1.0)):g} pt"
                frame.CellsU("LinePattern").FormulaU = "1"
                _tag_shape(frame, scene_id, "object_")
                object_bounds[scene_id] = bbox
                obstacles.append({"scene_id": scene_id, "bbox_page_in": list(bbox), "kind": "object"})
                object_count += 1
                title = str(entry.get("title", ""))
                if title:
                    title_box = entry.get("title_bbox_page_in") or [left + 0.12, top - 0.42, right - 0.12, top - 0.08]
                    title_bbox = _bbox4(title_box, f"object {scene_id} title_bbox_page_in")
                    _validate_text_inside(bbox, title_bbox, f"object {scene_id} title")
                    title_size = _fit_text_size(title, title_bbox[2] - title_bbox[0],
                                                title_bbox[3] - title_bbox[1],
                                                float(entry.get("title_font_size_pt", 8)))
                    if title_size is None:
                        raise ValueError(f"Object title for {scene_id} does not fit its solid rectangle.")
                    _text_style(frame, title, font_size_pt=title_size,
                                bold=bool(entry.get("title_bold", True)), align="left", valign="top")
                    _set_text_block_bbox(frame, bbox, title_bbox)
                    obstacles.append({"scene_id": scene_id + "_title_text",
                                      "bbox_page_in": list(title_bbox), "kind": "text"})

            subobject_count = 0
            for entry in subobjects:
                scene_id = str(entry["scene_id"])
                phase = "draw subobject frame " + scene_id
                parent_id = str(entry["parent_id"])
                bbox = _bbox4(entry.get("bbox_page_in"), f"subobject {scene_id} bbox_page_in")
                parent_bbox = object_bounds.get(parent_id, subobject_bounds.get(parent_id))
                if parent_bbox is None:
                    raise ValueError(f"Subobject {scene_id} parent {parent_id!r} must be listed before the child.")
                phase = "validate subobject bounds " + scene_id
                _validate_text_inside(parent_bbox, bbox, f"Subobject {scene_id}")
                left, bottom, right, top = bbox
                phase = "draw subobject shape " + scene_id
                frame = page.DrawRectangle(left, bottom, right, top)
                phase = "style subobject fill " + scene_id
                frame.CellsU("FillForegndTrans").FormulaU = "100%"
                frame.CellsU("FillBkgndTrans").FormulaU = "100%"
                phase = "style subobject line " + scene_id
                # Subobject frames match the dark dashed frames used in the
                # accepted source-style example, regardless of the input color.
                _set_rgb(frame, "LineColor", [65, 65, 65])
                frame.CellsU("LineWeight").FormulaU = f"{float(entry.get('line_width_pt', 1.0)):g} pt"
                frame.CellsU("LinePattern").FormulaU = str(int(entry.get("line_pattern", 2)))
                phase = "tag subobject " + scene_id
                _tag_shape(frame, scene_id, "subobject_")
                subobject_bounds[scene_id] = bbox
                subobject_parent[scene_id] = parent_id
                obstacles.append({"scene_id": scene_id, "bbox_page_in": list(bbox), "kind": "subobject"})
                title = str(entry.get("title", ""))
                if title:
                    phase = "draw subobject title " + scene_id
                    title_box = entry.get("title_bbox_page_in") or [left + 0.08, top - 0.30,
                                                                       right - 0.08, top - 0.06]
                    title_bbox = _bbox4(title_box, f"subobject {scene_id} title_bbox_page_in")
                    _validate_text_inside(bbox, title_bbox, f"subobject {scene_id} title")
                    title_size = _fit_text_size(title, title_bbox[2] - title_bbox[0],
                                                title_bbox[3] - title_bbox[1],
                                                float(entry.get("title_font_size_pt", 6.0)) )
                    if title_size is None:
                        raise ValueError(f"Subobject title for {scene_id} does not fit its dashed frame.")
                    _text_style(frame, title, font_size_pt=title_size,
                                bold=bool(entry.get("title_bold", False)),
                                align=str(entry.get("title_align", "left")), valign="top",
                                font_rgb=entry.get("font_rgb", [35, 35, 35]))
                    _set_text_block_bbox(frame, bbox, title_bbox)
                    obstacles.append({"scene_id": scene_id + "_title_text",
                                      "bbox_page_in": list(title_bbox), "kind": "text"})
                subobject_count += 1

            element_frames: dict[str, tuple[float, float, float, float]] = {}
            object_for_element: dict[str, str] = {}
            subobject_for_element: dict[str, str] = {}
            element_count = 0
            for entry in elements:
                scene_id = str(entry["scene_id"])
                frame_bbox = _bbox4(entry.get("element_frame_bbox_page_in"),
                                    f"element {scene_id} element_frame_bbox_page_in")
                element_frames[scene_id] = frame_bbox
                object_id = str(entry.get("object_id", ""))
                if object_id and object_id not in object_bounds:
                    raise ValueError(f"Element {scene_id} refers to unknown object {object_id}.")
                object_for_element[scene_id] = object_id
                subobject_id = str(entry.get("subobject_id", ""))
                subobject_for_element[scene_id] = subobject_id
                left, bottom, right, top = frame_bbox
                frame = page.DrawRectangle(left, bottom, right, top)
                frame.CellsU("FillForegndTrans").FormulaU = "100%"
                frame.CellsU("FillBkgndTrans").FormulaU = "100%"
                _set_rgb(frame, "LineColor", entry.get("frame_line_rgb", [33, 163, 102]))
                frame.CellsU("LineWeight").FormulaU = f"{float(entry.get('frame_line_width_pt', 1.5)):g} pt"
                frame.CellsU("LinePattern").FormulaU = "2"
                _tag_shape(frame, f"{scene_id}_frame", "element_frame_")
                if object_id:
                    _set_user_cell(frame, "OwnerObjectID", '"' + object_id.replace('"', '""') + '"')
                if subobject_id:
                    _set_user_cell(frame, "OwnerSubobjectID", '"' + subobject_id.replace('"', '""') + '"')
                if entry.get("standalone") is True:
                    _set_user_cell(frame, "Standalone", "TRUE")
                obstacles.append({"scene_id": f"{scene_id}_frame", "bbox_page_in": list(frame_bbox),
                                  "kind": "network_element"})

                label = str(entry.get("label", ""))
                if label:
                    label_box = _bbox4(entry.get("label_bbox_page_in") or
                                       [left + 0.04, bottom + 0.015, right - 0.04, bottom + 0.28],
                                       f"element {scene_id} label_bbox_page_in")
                    _validate_text_inside(frame_bbox, label_box, f"element {scene_id} label")
                    icon_box_check = _bbox4(entry.get("icon_bbox_page_in") or
                                            [left + 0.24, bottom + 0.32, right - 0.24, top - 0.26],
                                            f"element {scene_id} icon_bbox_page_in")
                    if label_box[3] > icon_box_check[1] - 0.025:
                        raise ValueError(f"Device label for {scene_id} overlaps its icon.")
                    label_size = float(entry.get("label_font_size_pt", 7))
                    if _fit_text_size(label, label_box[2] - label_box[0],
                                      label_box[3] - label_box[1], label_size) is None:
                        raise ValueError(f"Device label for {scene_id} does not fit its dashed frame.")
                    _text_style(frame, label, font_size_pt=label_size,
                                bold=bool(entry.get("label_bold", False)), align="center", valign="middle")
                    _set_text_block_bbox(frame, frame_bbox, label_box)
                    obstacles.append({"scene_id": scene_id + "_label_text",
                                      "bbox_page_in": list(label_box), "kind": "text"})

                icon_bbox = _bbox4(entry.get("icon_bbox_page_in") or
                                   [left + 0.24, bottom + 0.32, right - 0.24, top - 0.26],
                                   f"element {scene_id} icon_bbox_page_in")
                master_name = str(entry.get("master_name", ""))
                if master_name:
                    try:
                        master = cisco_masters.ItemU(master_name)
                    except Exception as exc:
                        raise ValueError(f"Cisco master {master_name!r} is not in the local stencil.") from exc
                    icon = page.Drop(master, (icon_bbox[0] + icon_bbox[2]) / 2,
                                     (icon_bbox[1] + icon_bbox[3]) / 2)
                    # Treat the requested icon bbox as a maximum fit box. Cisco
                    # stencil masters have intentional proportions; setting its
                    # width and height independently distorts the symbol.
                    native_width = float(icon.CellsU("Width").ResultIU)
                    native_height = float(icon.CellsU("Height").ResultIU)
                    target_width = icon_bbox[2] - icon_bbox[0]
                    target_height = icon_bbox[3] - icon_bbox[1]
                    if native_width <= 0 or native_height <= 0:
                        raise ValueError(f"Cisco master {master_name!r} has invalid native geometry.")
                    fit_scale = min(target_width / native_width, target_height / native_height)
                    icon.CellsU("Width").FormulaU = f"{native_width * fit_scale:g} in"
                    icon.CellsU("Height").FormulaU = f"{native_height * fit_scale:g} in"
                    _tag_shape(icon, scene_id, "icon_")
                else:
                    symbol_type = str(entry.get("symbol_type", ""))
                    _draw_custom_network_symbol(page, scene_id, symbol_type, icon_bbox,
                                                entry.get("icon_line_rgb", [35, 55, 70]))
                obstacles.append({"scene_id": scene_id + "_icon",
                                  "bbox_page_in": list(icon_bbox), "kind": "icon"})
                for interface in entry.get("interfaces", []):
                    interface_id = str(interface["scene_id"])
                    if interface_id in created_interfaces:
                        raise ValueError(f"Duplicate interface Scene ID: {interface_id}")
                    side = str(interface.get("side", "right"))
                    if side not in ("left", "right", "top", "bottom"):
                        raise ValueError(f"Interface {interface_id} side must be left/right/top/bottom.")
                    span = float(interface.get("width_in") or
                                 iface_master.Shapes.Item(1).CellsU("Width").ResultIU)
                    thickness = float(interface.get("height_in") or
                                       iface_master.Shapes.Item(1).CellsU("Height").ResultIU)
                    if span <= 0 or thickness <= 0:
                        raise ValueError(f"Interface {interface_id} width_in and height_in must be positive.")
                    offset = float(interface.get("offset_in", 0.0))
                    center_x = (left + right) / 2 + offset if side in ("top", "bottom") else (left - span / 2 if side == "left" else right + span / 2)
                    center_y = (bottom + top) / 2 + offset if side in ("left", "right") else (bottom - span / 2 if side == "bottom" else top + span / 2)
                    shape = page.Drop(iface_master, center_x, center_y)
                    shape.CellsU("Width").FormulaU = f"{span:g} in"
                    shape.CellsU("Height").FormulaU = f"{thickness:g} in"
                    shape.CellsU("Angle").FormulaU = "90 deg" if side in ("top", "bottom") else "0 deg"
                    # Set the editable text rectangle explicitly before storing the
                    # one-line label; the imported master otherwise keeps a narrow
                    # text block and wraps even though the shape itself is wide enough.
                    shape.CellsU("TxtWidth").FormulaU = f"{span:g} in"
                    shape.CellsU("TxtHeight").FormulaU = f"{thickness:g} in"
                    shape.CellsU("TxtPinX").FormulaU = f"{span / 2:g} in"
                    shape.CellsU("TxtPinY").FormulaU = f"{thickness / 2:g} in"
                    shape.CellsU("TxtLocPinX").FormulaU = f"{span / 2:g} in"
                    shape.CellsU("TxtLocPinY").FormulaU = f"{thickness / 2:g} in"
                    shape.Text = " ".join(str(interface.get("text", "")).replace("\r", " ")
                                           .replace("\n", " ").split())
                    shape.CellsU("Char.Font").FormulaU = 'FONT("Calibri")'
                    # The native interface master uses TEXTWIDTH(TheText) for its
                    # text block, so the label remains one line as the tag expands.
                    if interface.get("font_size_pt") is not None:
                        font_size = float(interface["font_size_pt"])
                        if not 2.0 <= font_size <= 36.0:
                            raise ValueError(f"Interface {interface_id} font_size_pt must be from 2 to 36.")
                        shape.CellsU("Char.Size").FormulaU = f"{font_size:g} pt"
                    _set_rgb(shape, "LineColor", interface.get("line_rgb", [51, 51, 51]))
                    _tag_shape(shape, interface_id, "interface_")
                    if object_id:
                        _set_user_cell(shape, "OwnerObjectID", '"' + object_id.replace('"', '""') + '"')
                    if subobject_id:
                        _set_user_cell(shape, "OwnerSubobjectID", '"' + subobject_id.replace('"', '""') + '"')
                    _set_user_cell(shape, "OwnerElementID", '"' + scene_id.replace('"', '""') + '"')
                    created_interfaces[interface_id] = shape
                    # Keep the unrotated master dimensions here. The geometry checker
                    # applies rotation itself when it builds the page-space bounding box.
                    interface_meta[interface_id] = {"side": side, "element_id": scene_id,
                                                     "object_id": object_id,
                                                     "subobject_id": subobject_id,
                                                     "center_x_page_in": center_x,
                                                     "center_y_page_in": center_y,
                                                     "width_in": span,
                                                     "height_in": thickness,
                                                     "rotation_deg": 0 if side in ("left", "right") else 90}
                    interface_bbox = _rotated_bbox_page(
                        center_x, center_y, span, thickness,
                        0 if side in ("left", "right") else 90)
                    obstacles.append({"scene_id": interface_id,
                                      "bbox_page_in": list(interface_bbox),
                                      "kind": "interface"})
                element_count += 1

            for shape in _collection_shapes(page.Shapes):
                for cell_name in ("User.NativeSceneID", "User.SceneID"):
                    try:
                        scene_id = str(shape.CellsU(cell_name).FormulaU).strip().strip('"')
                        if scene_id and scene_id not in ("0", ""):
                            created_interfaces.setdefault(scene_id, shape)
                    except Exception:
                        continue

            for entry in links:
                scene_id = str(entry["scene_id"])
                source_id, target_id = str(entry["source_interface_id"]), str(entry["target_interface_id"])
                if source_id not in created_interfaces or target_id not in created_interfaces:
                    raise ValueError(f"Link {scene_id} must reference two existing native interface Scene IDs.")
                start, end = created_interfaces[source_id], created_interfaces[target_id]
                start_meta, end_meta = interface_meta.get(source_id, {}), interface_meta.get(target_id, {})
                if not start_meta:
                    sx, sy = float(start.CellsU("PinX").ResultIU), float(start.CellsU("PinY").ResultIU)
                    tx, ty = float(end.CellsU("PinX").ResultIU), float(end.CellsU("PinY").ResultIU)
                    start_side = entry.get("source_side")
                    if start_side is None:
                        start_side = ("right" if tx >= sx else "left") if abs(tx - sx) >= abs(ty - sy) else \
                                     ("top" if ty >= sy else "bottom")
                    start_side = str(start_side)
                else:
                    start_side = str(entry.get("source_side", start_meta["side"]))
                if not end_meta:
                    sx, sy = float(start.CellsU("PinX").ResultIU), float(start.CellsU("PinY").ResultIU)
                    tx, ty = float(end.CellsU("PinX").ResultIU), float(end.CellsU("PinY").ResultIU)
                    end_side = entry.get("target_side")
                    if end_side is None:
                        end_side = ("left" if tx >= sx else "right") if abs(tx - sx) >= abs(ty - sy) else \
                                   ("bottom" if ty >= sy else "top")
                    end_side = str(end_side)
                else:
                    end_side = str(entry.get("target_side", end_meta["side"]))
                if start_side not in ("left", "right", "top", "bottom") or \
                        end_side not in ("left", "right", "top", "bottom"):
                    raise ValueError(f"Link {scene_id} interface sides must be left/right/top/bottom.")
                line_rgb = [int(v) for v in entry.get("line_rgb", [217, 75, 75])]
                if len(line_rgb) != 3 or any(v < 0 or v > 255 for v in line_rgb):
                    raise ValueError(f"Link {scene_id} line_rgb must be three 0-255 channels.")
                red_dist = sum((line_rgb[i] - [217, 75, 75][i]) ** 2 for i in range(3))
                green_dist = sum((line_rgb[i] - [33, 163, 102][i]) ** 2 for i in range(3))
                master_name = str(entry.get("wire_master_name") or
                                  (RED_MASTER if red_dist <= green_dist else GREEN_MASTER))
                if master_name not in document_wire_masters:
                    raise ValueError(f"Link {scene_id} wire master must be {RED_MASTER} or {GREEN_MASTER}.")
                start_anchor, end_anchor = _external_anchor(start, start_side), _external_anchor(end, end_side)
                x1, y1 = float(start.CellsU("PinX").ResultIU), float(start.CellsU("PinY").ResultIU)
                x2, y2 = float(end.CellsU("PinX").ResultIU), float(end.CellsU("PinY").ResultIU)
                wire = page.Drop(document_wire_masters[master_name], (x1 + x2) / 2, (y1 + y2) / 2)
                _tag_shape(wire, scene_id, "wire_")
                _set_rgb(wire, "LineColor", line_rgb)
                source_shape = source_wire_masters[master_name].Shapes.Item(1)
                wire.CellsU("LineWeight").FormulaU = f"{float(source_shape.CellsU('LineWeight').ResultIU):g} in"
                wire.CellsU("LinePattern").FormulaU = str(int(source_shape.CellsU("LinePattern").ResultIU))
                wire.CellsU("ShapeRouteStyle").FormulaU = "1"
                wire.CellsU("BeginX").GlueTo(start_anchor)
                wire.CellsU("EndX").GlueTo(end_anchor)
                created_wires.append(wire)
                allowed = []
                for meta in (start_meta, end_meta):
                    object_id = str(meta.get("object_id", ""))
                    subobject_id = str(meta.get("subobject_id", ""))
                    if object_id and object_id not in allowed:
                        allowed.append(object_id)
                    while subobject_id:
                        if subobject_id not in allowed:
                            allowed.append(subobject_id)
                        subobject_id = subobject_parent.get(subobject_id, "")
                route_clearance = max(0.0, float(entry.get("route_clearance_in", 0.06)))
                _set_user_cell(wire, "RouteAuto", "TRUE")
                _set_user_cell(wire, "RouteClearanceIn", f"{route_clearance:g}")
                if allowed:
                    _set_user_cell(wire, "RouteAllowedFrames",
                                   '"' + "|".join(allowed).replace('"', '""') + '"')
                wire_plan.append({"scene_id": scene_id, "route_points_page_in": entry.get("route_points_page_in"),
                                  "allowed_obstacle_ids": allowed,
                                  "route_clearance_in": route_clearance,
                                  "source_interface_id": source_id, "target_interface_id": target_id,
                                  "source_side": start_side, "target_side": end_side})

            auto_route_summaries = _route_auto_line_annotations(
                annotations, obstacles, object_for_element,
                subobject_for_element, subobject_parent, interface_meta, page_bounds,
                connected_wires=wire_plan)
            annotation_count = 0
            for entry in annotations:
                annotation_count += _draw_annotation(page, entry)
                if entry.get("bbox_page_in") and str(entry.get("kind", "text")) == "text":
                    obstacles.append({"scene_id": str(entry.get("scene_id", "annotation")) + "_text",
                                      "bbox_page_in": list(entry["bbox_page_in"]), "kind": "text"})

            port_plan = []
            interface_ids = {
                str(scene_id) for scene_id, shape in created_interfaces.items()
                if scene_id in interface_meta or str(getattr(shape, "NameU", "")).startswith("interface_")
            }
            for scene_id in sorted(interface_ids):
                meta = interface_meta.get(scene_id)
                if meta is None:
                    shape = created_interfaces[scene_id]
                    try:
                        angle_formula = str(shape.CellsU("Angle").FormulaU).strip()
                        match = re.search(r"[-+]?(?:\d*\.\d+|\d+\.?\d*)", angle_formula)
                        angle_deg = float(match.group(0)) if match else 0.0
                    except Exception:
                        angle_deg = 0.0
                    center_x = float(shape.CellsU("PinX").ResultIU)
                    center_y = float(shape.CellsU("PinY").ResultIU)
                    width = float(shape.CellsU("Width").ResultIU)
                    height = float(shape.CellsU("Height").ResultIU)
                    port_plan.append({"scene_id": scene_id, "center_x_page_in": center_x,
                                      "center_y_page_in": center_y, "width_in": width,
                                      "height_in": height, "rotation_deg": angle_deg})
                    continue
                port_plan.append({"scene_id": scene_id,
                                  "center_x_page_in": meta["center_x_page_in"],
                                  "center_y_page_in": meta["center_y_page_in"],
                                  "width_in": meta["width_in"], "height_in": meta["height_in"],
                                  "rotation_deg": meta["rotation_deg"], "side": meta.get("side")})
            plan = {"page_name": page_name, "ports": port_plan, "wires": wire_plan,
                    "obstacles": obstacles,
                    "page_bounds_in": [0.0, 0.0, float(page_bounds["page_width_in"]),
                                       float(page_bounds["page_height_in"])]}
            route_plan_dump = os.environ.get("VISIO_SCHEME_ROUTE_PLAN_DUMP", "").strip()
            if route_plan_dump:
                dump_path = Path(route_plan_dump).expanduser().resolve()
                dump_path.parent.mkdir(parents=True, exist_ok=True)
                dump_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
            phase = "save local network page"
            doc.SaveAs(str(temp))
            doc.Close()
            doc = None
            if wire_plan:
                phase = "persist native connector routes and check clearance"
                route_result = _patch_native_wire_routes_and_remove_legacy(temp, plan)
            else:
                route_result = {"route_vertex_counts": {}, "wire_interface_collisions": [],
                                "wire_obstacle_collisions": [], "wire_shared_segment_collisions": [],
                                "removed_temporary_shape_count": 0}
            if output.exists() and overwrite:
                output.unlink()
            temp.replace(output)
            return {"output_vsdx": str(output), "backup_path": str(backup) if backup else None,
                    "object_frame_count": len(objects), "subobject_frame_count": subobject_count,
                    "network_element_count": element_count,
                    "native_interface_count": len(interface_meta), "native_wire_count": len(created_wires),
                    "annotation_shape_count": annotation_count,
                    "auto_layout_correction_count": len(auto_layout_corrections),
                    "auto_layout_corrections": auto_layout_corrections,
                    "auto_annotation_correction_count": len(annotation_auto_layout_corrections),
                    "auto_annotation_corrections": annotation_auto_layout_corrections,
                    "auto_owner_containment_correction_count": len(owner_containment_corrections),
                    "auto_owner_containment_corrections": owner_containment_corrections,
                    "auto_owner_frame_correction_count": len(interface_owner_frame_corrections),
                    "auto_owner_frame_corrections": interface_owner_frame_corrections,
                    "auto_standalone_interface_correction_count": len(standalone_interface_corrections),
                    "auto_standalone_interface_corrections": standalone_interface_corrections,
                    "auto_standalone_interface_precheck_errors": standalone_interface_precheck_errors,
                    "auto_interface_correction_count": len(interface_auto_layout_corrections),
                    "auto_interface_corrections": interface_auto_layout_corrections,
                    "auto_routed_annotation_count": len(auto_route_summaries),
                    "auto_routed_annotations": auto_route_summaries,
                    "local_only": True,
                    **page_bounds,
                    "source_unchanged": True, **route_result}
        except Exception as exc:
            keep_failed_temp = os.environ.get("VISIO_SCHEME_KEEP_FAILED_TEMP", "").strip().lower() in {
                "1", "true", "yes", "on"
            }
            if not keep_failed_temp:
                try:
                    if temp.exists():
                        temp.unlink()
                except Exception:
                    pass
            return {"success": False, "phase": phase, "error_type": type(exc).__name__,
                    "message": str(exc), "repr": repr(exc), "source_unchanged": True,
                    "temporary_removed": not temp.exists(),
                    "temporary_path": str(temp) if temp.exists() else None}
        finally:
            _close(doc)
            _close(cisco_stencil)
            _close(style_stencil)
            _quit(app)


@mcp.tool()
def apply_native_style(input_vsdx: str, plan_path: str, output_vsdx: str,
                       template_path: str = str(DEFAULT_TEMPLATE),
                       overwrite: bool = False) -> dict[str, Any]:
    """Replace temporary ports and wires with the source file's native masters."""
    source = _path(input_vsdx, extensions=(".vsdx",))
    plan_file = _path(plan_path, extensions=(".json",))
    template = _path(template_path, extensions=(".vssx", ".vsdx"))
    output = _path(output_vsdx, extensions=(".vsdx",), must_exist=False)
    if output == source:
        raise ValueError("Output must be a separate VSDX; the input is immutable.")
    if output.exists() and not overwrite:
        raise FileExistsError(output)
    plan = json.loads(plan_file.read_text(encoding="utf-8-sig"))
    if not plan.get("ports") or not plan.get("wires"):
        raise ValueError("Style plan must contain interface and wire replacements.")
    if output.exists():
        backup = output.with_name(output.name + ".backup." + uuid.uuid4().hex[:8])
        shutil.copy2(output, backup)
    else:
        backup = None

    temp = output.with_name(f".{output.stem}.{uuid.uuid4().hex}.pending.vsdx")
    app = stencil = doc = None
    created_interfaces: dict[str, Any] = {}
    created_wires: list[Any] = []
    phase = "initialize"
    with _COM_LOCK:
        try:
            app = _start_visio()
            phase = "open native stencil"
            stencil = _open(app, template, read_only=True)
            phase = "open input diagram"
            doc = _open(app, source, read_only=False)
            phase = "select target page"
            page = doc.Pages.ItemU(str(plan.get("page_name", "Page-1")))
            masters = stencil.Masters
            iface_master = masters.ItemU(str(plan["template_masters"]["interface"]))
            source_wire_masters = {RED_MASTER: masters.ItemU(RED_MASTER),
                                   GREEN_MASTER: masters.ItemU(GREEN_MASTER)}
            document_wire_masters = {}
            for source_name, source_master in source_wire_masters.items():
                expected_name = EMBEDDED_WIRE_MASTER_NAMES[source_name]
                phase = "reuse or embed source wire master " + source_name
                embedded_master = None
                try:
                    existing_master = doc.Masters.ItemU(expected_name)
                    if _same_signature(_master_signature(source_master),
                                       _master_signature(existing_master)):
                        embedded_master = existing_master
                except Exception:
                    pass
                if embedded_master is None:
                    embedded_master = doc.Masters.Drop(source_master, 0, 0)
                    try:
                        embedded_master.NameU = expected_name
                    except Exception:
                        pass
                document_wire_masters[source_name] = embedded_master

            for entry in plan.get("cloud_frames", []):
                phase = "draw cloud frame " + str(entry.get("scene_id"))
                left, bottom, right, top = (float(v) for v in entry["bbox_page_in"])
                frame = page.DrawRectangle(left, bottom, right, top)
                phase = "name cloud frame " + str(entry.get("scene_id"))
                frame.NameU = re.sub(r"[^A-Za-z0-9_]", "_", str(entry["scene_id"]))
                phase = "tag cloud frame " + str(entry.get("scene_id"))
                _native_scene_tag(frame, str(entry["scene_id"]))
                phase = "style cloud frame " + str(entry.get("scene_id"))
                phase = "set frame transparency " + str(entry.get("scene_id"))
                frame.CellsU("FillForegndTrans").FormulaU = "100%"
                frame.CellsU("FillBkgndTrans").FormulaU = "100%"
                phase = "set frame line width " + str(entry.get("scene_id"))
                frame.CellsU("LineWeight").FormulaU = f"{float(entry.get('line_width_in', 0.0208333333))} in"
                phase = "set frame dash pattern " + str(entry.get("scene_id"))
                frame.CellsU("LinePattern").FormulaU = str(int(entry.get("line_pattern", 2)))
                phase = "set frame color " + str(entry.get("scene_id"))
                _set_rgb(frame, "LineColor", entry.get("line_rgb", [33, 163, 102]))

            for port in plan["ports"]:
                phase = "replace interface " + str(port.get("scene_id"))
                shape = page.Drop(iface_master, float(port["center_x_page_in"]),
                                  float(port["center_y_page_in"]))
                shape.CellsU("Width").FormulaU = f"{float(port['width_in'])} in"
                shape.CellsU("Height").FormulaU = f"{float(port['height_in'])} in"
                shape.CellsU("Angle").FormulaU = f"{float(port['rotation_deg'])} deg"
                shape.Text = ""
                shape.CellsU("Char.Font").FormulaU = 'FONT("Calibri")'
                _set_rgb(shape, "LineColor", port.get("line_rgb", [51, 51, 51]))
                shape.NameU = "interface_" + re.sub(r"[^A-Za-z0-9_]", "_", str(port["scene_id"]))
                _native_scene_tag(shape, str(port["scene_id"]))
                created_interfaces[str(port["scene_id"])] = shape

            for wire in plan["wires"]:
                phase = "replace wire " + str(wire.get("scene_id"))
                master_name = str(wire["master_name"])
                if master_name not in source_wire_masters:
                    raise ValueError(f"Unsupported native wire master {master_name}")
                start = created_interfaces[str(wire["start_port_scene_id"])]
                end = created_interfaces[str(wire["end_port_scene_id"])]
                # Drop the user's actual dynamic-connector master. The previous
                # implementation only copied its line style onto a generic connector.
                source_wire_shape = source_wire_masters[master_name].Shapes.Item(1)
                source_line_weight_in = float(source_wire_shape.CellsU("LineWeight").ResultIU)
                source_line_pattern = int(source_wire_shape.CellsU("LinePattern").ResultIU)
                start_plan = next(p for p in plan["ports"] if p["scene_id"] == wire["start_port_scene_id"])
                end_plan = next(p for p in plan["ports"] if p["scene_id"] == wire["end_port_scene_id"])
                phase = "drop native wire master " + str(wire.get("scene_id"))
                wire_shape = page.Drop(
                    document_wire_masters[master_name],
                    (float(start_plan["anchor_x_page_in"]) + float(end_plan["anchor_x_page_in"])) / 2,
                    (float(start_plan["anchor_y_page_in"]) + float(end_plan["anchor_y_page_in"])) / 2)
                phase = "name native wire " + str(wire.get("scene_id"))
                wire_shape.NameU = "wire_" + re.sub(r"[^A-Za-z0-9_]", "_", str(wire["scene_id"]))
                phase = "tag native wire " + str(wire.get("scene_id"))
                _native_scene_tag(wire_shape, str(wire["scene_id"]))
                phase = "style native wire " + str(wire.get("scene_id"))
                _set_rgb(wire_shape, "LineColor", wire.get("line_rgb", [51, 51, 51]))
                wire_shape.CellsU("LineWeight").FormulaU = f"{source_line_weight_in} in"
                wire_shape.CellsU("LinePattern").FormulaU = str(source_line_pattern)
                phase = "glue native wire start " + str(wire.get("scene_id"))
                wire_shape.CellsU("BeginX").GlueTo(start.CellsU(
                    "Connections." + str(start_plan["connection_point"])))
                phase = "glue native wire end " + str(wire.get("scene_id"))
                wire_shape.CellsU("EndX").GlueTo(end.CellsU(
                    "Connections." + str(end_plan["connection_point"])))
                phase = "set native right-angle route " + str(wire.get("scene_id"))
                wire_shape.CellsU("ShapeRouteStyle").FormulaU = "1"
                created_wires.append(wire_shape)

            phase = "save VSDX temporary"
            doc.SaveAs(str(temp))
            doc.Close()
            doc = None
            phase = "transfer source routes and remove temporary shapes"
            route_result = _patch_native_wire_routes_and_remove_legacy(temp, plan)
            if output.exists() and overwrite:
                output.unlink()
            temp.replace(output)
            return {"output_vsdx": str(output), "backup_path": str(backup) if backup else None,
                    "interface_count": len(created_interfaces),
                    "native_wire_count": len(created_wires),
                    "cloud_frame_count": len(plan.get("cloud_frames", [])),
                    **route_result,
                    "interface_master": INTERFACE_MASTER,
                    "embedded_wire_masters": list(EMBEDDED_WIRE_MASTER_NAMES.values()),
                    "native_wire_masters_used": list(EMBEDDED_WIRE_MASTER_NAMES.values()),
                    "wire_masters": {name: sum(1 for w in plan["wires"] if w["master_name"] == name)
                                     for name in source_wire_masters}}
        except Exception as exc:
            try:
                if temp.exists():
                    temp.unlink()
            except Exception:
                pass
            return {"success": False, "phase": phase, "error_type": type(exc).__name__,
                    "message": str(exc), "repr": repr(exc), "input_unchanged": True,
                    "temporary_removed": not temp.exists()}
        finally:
            _close(doc)
            _close(stencil)
            _quit(app)


@mcp.tool()
def audit_native_style(vsdx_path: str, plan_path: str,
                      template_path: str = str(DEFAULT_TEMPLATE)) -> dict[str, Any]:
    """Read a saved VSDX back through Visio and audit masters, points, glue, and frames."""
    path = _path(vsdx_path, extensions=(".vsdx",))
    plan_file = _path(plan_path, extensions=(".json",))
    template_file = _path(template_path, extensions=(".vssx", ".vsdx"))
    plan = json.loads(plan_file.read_text(encoding="utf-8-sig"))
    with zipfile.ZipFile(path) as package:
        bad_member = package.testzip()
        if bad_member:
            raise ValueError(f"VSDX package is corrupt at {bad_member}")
        page_member = _page_xml_member(package, str(plan.get("page_name", "Page-1")))
        route_page_root = ET.fromstring(package.read(page_member))
        route_vertex_counts = _native_wire_route_vertices(
            package, str(plan.get("page_name", "Page-1")),
            [str(entry["scene_id"]) for entry in plan["wires"]])
        route_collisions = _native_wire_interface_collisions(route_page_root, plan)
        obstacle_collisions = _native_wire_obstacle_collisions(route_page_root, plan)
        shared_segment_collisions = _native_wire_shared_segment_collisions(route_page_root, plan)
    app = stencil = doc = None
    phase = "initialize audit"
    with _COM_LOCK:
        try:
            phase = "open audit Visio"
            app = _start_visio()
            phase = "open styled VSDX"
            stencil = _open(app, template_file, read_only=True)
            doc = _open(app, path, read_only=True)
            phase = "select audit page"
            page = doc.Pages.ItemU(str(plan.get("page_name", "Page-1")))
            phase = "walk saved shapes"
            shapes = list(_collection_shapes(page.Shapes))
            document_master_matches: dict[str, list[str]] = {}
            for source_name in (RED_MASTER, GREEN_MASTER):
                expected_master_signature = _master_signature(stencil.Masters.ItemU(source_name))
                matching_names = []
                expected_name = EMBEDDED_WIRE_MASTER_NAMES[source_name]
                try:
                    candidate_master = doc.Masters.ItemU(expected_name)
                    if _same_signature(expected_master_signature, _master_signature(candidate_master)):
                        matching_names.append(str(candidate_master.NameU))
                except Exception:
                    pass
                document_master_matches[source_name] = matching_names
            by_name: dict[str, Any] = {}
            for shape in shapes:
                try:
                    by_name[str(shape.NameU)] = shape
                except Exception:
                    continue
            native_names = {
                str(entry["scene_id"]): "interface_" + re.sub(r"[^A-Za-z0-9_]", "_", str(entry["scene_id"]))
                for entry in plan["ports"]
            }
            native_wire_names = {
                str(entry["scene_id"]): "wire_" + re.sub(r"[^A-Za-z0-9_]", "_", str(entry["scene_id"]))
                for entry in plan["wires"]
            }
            native_names.update({
                str(entry["scene_id"]): re.sub(r"[^A-Za-z0-9_]", "_", str(entry["scene_id"]))
                for entry in plan.get("cloud_frames", [])
            })
            native_name_candidates = {scene_id: [name] for scene_id, name in native_names.items()}
            for entry in plan.get("cloud_frames", []):
                scene = str(entry["scene_id"])
                legacy_name = "style_frame_" + re.sub(r"[^A-Za-z0-9_]", "_", scene)
                native_name_candidates[scene].append(legacy_name)
            tagged = {scene_id: by_name[name] for scene_id, names in native_name_candidates.items()
                      for name in names if name in by_name}
            native_wires = {scene_id: by_name[name] for scene_id, name in native_wire_names.items()
                            if name in by_name}
            interface_expected = {str(p["scene_id"]) for p in plan["ports"]}
            wire_expected = {str(w["scene_id"]) for w in plan["wires"]}
            frame_expected = {str(f["scene_id"]) for f in plan.get("cloud_frames", [])}
            missing = sorted(((interface_expected | frame_expected) - set(tagged)) |
                             (wire_expected - set(native_wires)))
            interface_rows = []
            bad_port_geometry: list[str] = []
            for entry in plan["ports"]:
                shape = tagged.get(str(entry["scene_id"]))
                if shape is None:
                    continue
                phase = "inspect interface " + str(entry["scene_id"])
                cps = _connections(shape)
                actual_pin_x = float(shape.CellsU("PinX").ResultIU)
                actual_pin_y = float(shape.CellsU("PinY").ResultIU)
                actual_width = float(shape.CellsU("Width").ResultIU)
                actual_height = float(shape.CellsU("Height").ResultIU)
                angle_formula = str(shape.CellsU("Angle").FormulaU)
                angle_match = re.search(r"(-?\d+(?:\.\d+)?)\s*deg", angle_formula, re.I)
                actual_angle_deg = float(angle_match.group(1)) if angle_match else None
                expected_geometry = (float(entry["center_x_page_in"]), float(entry["center_y_page_in"]),
                                     float(entry["width_in"]), float(entry["height_in"]))
                actual_geometry = (actual_pin_x, actual_pin_y, actual_width, actual_height)
                geometry_matches_plan = all(abs(a - b) < 0.005 for a, b in zip(actual_geometry, expected_geometry))
                angle_matches_plan = (actual_angle_deg is not None and
                                      abs(actual_angle_deg - float(entry["rotation_deg"])) < 0.5)
                block_bbox = _rotated_bbox_page(actual_pin_x, actual_pin_y, actual_width, actual_height,
                                                actual_angle_deg if actual_angle_deg is not None else 0)
                frame_left, frame_bottom, frame_right, frame_top = (float(v) for v in entry["frame_bbox_page_in"])
                block_left, block_bottom, block_right, block_top = block_bbox
                side = str(entry["side"])
                page_contact_error = (abs(block_right - frame_left) if side == "left" else
                                      abs(block_left - frame_right) if side == "right" else
                                      abs(block_top - frame_bottom) if side == "bottom" else
                                      abs(block_bottom - frame_top))
                page_tangent_margin = (min(block_bottom - frame_bottom, frame_top - block_top)
                                       if side in ("left", "right") else
                                       min(block_left - frame_left, frame_right - block_right))
                block_outside_frame = (block_left < frame_left - 0.005 if side == "left" else
                                       block_right > frame_right + 0.005 if side == "right" else
                                       block_bottom < frame_bottom - 0.005 if side == "bottom" else
                                       block_top > frame_top + 0.005)
                interface_rows.append({"scene_id": entry["scene_id"], "master_name": str(shape.Master.NameU),
                                       "connection_points": len(cps), "text_blank": str(shape.Text) == "",
                                       "side": entry["side"], "connection_point": entry["connection_point"],
                                       "frame_contact_error_in": float(entry["frame_contact_error_in"]),
                                       "frame_tangent_margin_in": float(entry["frame_tangent_margin_in"]),
                                       "geometry_matches_plan": geometry_matches_plan,
                                       "angle_matches_plan": angle_matches_plan,
                                       "frame_contact_error_page_in": page_contact_error,
                                       "frame_tangent_margin_page_in": page_tangent_margin,
                                       "outside_frame": block_outside_frame,
                                       "block_bbox_page_in": block_bbox,
                                       "frame_bbox_page_in": [frame_left, frame_bottom, frame_right, frame_top],
                                       "center_page_in": [actual_pin_x, actual_pin_y],
                                       "size_in": [actual_width, actual_height]})
                expected_signature = _master_signature(stencil.Masters.ItemU(INTERFACE_MASTER))
                actual_signature = _master_signature(shape.Master)
                interface_rows[-1]["master_matches_source"] = _same_signature(expected_signature, actual_signature)
                interface_rows[-1]["master_signature"] = actual_signature
            wire_rows = []
            for entry in plan["wires"]:
                shape = native_wires.get(str(entry["scene_id"]))
                if shape is None:
                    continue
                phase = "inspect wire " + str(entry["scene_id"])
                begin = str(shape.CellsU("BeginX").FormulaU)
                end = str(shape.CellsU("EndX").FormulaU)
                start_name = native_names.get(str(entry["start_port_scene_id"]))
                end_name = native_names.get(str(entry["end_port_scene_id"]))
                source_master_shape = stencil.Masters.ItemU(str(entry["master_name"])).Shapes.Item(1)
                source_weight = float(source_master_shape.CellsU("LineWeight").ResultIU)
                source_pattern = int(source_master_shape.CellsU("LinePattern").ResultIU)
                current_weight = float(shape.CellsU("LineWeight").ResultIU)
                current_pattern = int(shape.CellsU("LinePattern").ResultIU)
                current_color = _rgb_from_formula(str(shape.CellsU("LineColor").FormulaU))
                begin_x = float(shape.CellsU("BeginX").ResultIU)
                begin_y = float(shape.CellsU("BeginY").ResultIU)
                end_x = float(shape.CellsU("EndX").ResultIU)
                end_y = float(shape.CellsU("EndY").ResultIU)
                try:
                    route_style_matches_source = int(shape.CellsU("ShapeRouteStyle").ResultIU) == 1
                except Exception:
                    route_style_matches_source = False
                line_style_matches_source = (abs(current_weight - source_weight) < 0.00001 and
                                             current_pattern == source_pattern)
                expected_color = list(entry.get("line_rgb", [51, 51, 51]))
                start_plan = next(p for p in plan["ports"] if p["scene_id"] == entry["start_port_scene_id"])
                end_plan = next(p for p in plan["ports"] if p["scene_id"] == entry["end_port_scene_id"])
                start_anchor_matches = (abs(begin_x - float(start_plan["anchor_x_page_in"])) < 0.005 and
                                        abs(begin_y - float(start_plan["anchor_y_page_in"])) < 0.005)
                end_anchor_matches = (abs(end_x - float(end_plan["anchor_x_page_in"])) < 0.005 and
                                      abs(end_y - float(end_plan["anchor_y_page_in"])) < 0.005)
                try:
                    connector_master_name = str(shape.Master.NameU)
                    actual_master_signature = _master_signature(shape.Master)
                except Exception:
                    connector_master_name = None
                    actual_master_signature = None
                expected_embedded_master = EMBEDDED_WIRE_MASTER_NAMES[str(entry["master_name"])]
                expected_master_signature = _master_signature(stencil.Masters.ItemU(str(entry["master_name"])))
                master_signature_matches = (actual_master_signature is not None and
                                            _same_signature(expected_master_signature, actual_master_signature))
                master_name_matches = connector_master_name == expected_embedded_master
                if (not master_name_matches and connector_master_name and master_signature_matches):
                    # Visio may suffix an otherwise identical imported native master
                    # when older style-server versions embedded it more than once.
                    master_name_matches = bool(re.fullmatch(
                        re.escape(expected_embedded_master) + r"\.\d+", connector_master_name))
                try:
                    is_1d_connector = bool(shape.OneD)
                except Exception:
                    is_1d_connector = False
                route_vertex_count = route_vertex_counts.get(str(entry["scene_id"]), 0)
                wire_rows.append({"scene_id": entry["scene_id"], "master_name": connector_master_name,
                                  "source_wire_style_master": str(entry["master_name"]),
                                  "expected_native_master": expected_embedded_master,
                                  "uses_expected_native_master": master_name_matches,
                                  "native_master_signature_matches_source": master_signature_matches,
                                  "is_1d_connector": is_1d_connector,
                                  "begin_glued_to_interface": "Connections.X" in begin,
                                  "end_glued_to_interface": "Connections.X" in end,
                                  "begin_targets_expected_interface": start_name is not None and
                                      f"{start_name}!Connections.{start_plan['connection_point']}" in begin,
                                  "end_targets_expected_interface": end_name is not None and
                                      f"{end_name}!Connections.{end_plan['connection_point']}" in end,
                                  "native_connector_shape_replaced": int(shape.ID) != int(entry["old_shape_id"]),
                                  "right_angle_route_style": route_style_matches_source,
                                  "route_vertex_count": route_vertex_count,
                                  "route_geometry_present": route_vertex_count >= 2,
                                  "begin_matches_planned_endpoint": start_anchor_matches,
                                  "end_matches_planned_endpoint": end_anchor_matches,
                                  "begin_point_page_in": [begin_x, begin_y],
                                  "end_point_page_in": [end_x, end_y],
                                  "line_style_matches_source_master": line_style_matches_source,
                                  "line_color_matches_scheme": current_color == expected_color,
                                  "begin_formula": begin, "end_formula": end})
            frames = []
            for entry in plan.get("cloud_frames", []):
                shape = tagged.get(str(entry["scene_id"]))
                if shape is not None:
                    phase = "inspect frame " + str(entry["scene_id"])
                    frame_bbox_actual = _rotated_bbox_page(
                        float(shape.CellsU("PinX").ResultIU), float(shape.CellsU("PinY").ResultIU),
                        float(shape.CellsU("Width").ResultIU), float(shape.CellsU("Height").ResultIU), 0)
                    frame_bbox_expected = [float(v) for v in entry["bbox_page_in"]]
                    frame_bbox_matches_plan = all(abs(a - b) < 0.005
                                                  for a, b in zip(frame_bbox_actual, frame_bbox_expected))
                    frames.append({"scene_id": entry["scene_id"],
                                   "line_pattern": int(shape.CellsU("LinePattern").ResultIU),
                                   "line_color": str(shape.CellsU("LineColor").FormulaU),
                                   "frame_bbox_matches_plan": frame_bbox_matches_plan,
                                   "bbox_page_in": frame_bbox_actual})
            no_ports = [r["scene_id"] for r in interface_rows if r["connection_points"] != 6 or not r["text_blank"]]
            bad_port_geometry = [r["scene_id"] for r in interface_rows
                                 if not r["geometry_matches_plan"] or not r["angle_matches_plan"] or
                                 r["frame_contact_error_in"] > 0.005 or
                                 r["frame_tangent_margin_in"] < -0.005 or
                                 r["frame_contact_error_page_in"] > 0.005 or
                                 r["frame_tangent_margin_page_in"] < -0.005 or not r["outside_frame"]]
            bad_wires = [r["scene_id"] for r in wire_rows if not r["begin_glued_to_interface"] or
                         not r["end_glued_to_interface"] or not r["begin_targets_expected_interface"] or
                         not r["end_targets_expected_interface"] or not r["uses_expected_native_master"] or
                         not r["native_master_signature_matches_source"] or not r["is_1d_connector"] or
                         not r["native_connector_shape_replaced"] or not r["right_angle_route_style"] or
                         not r["route_geometry_present"] or
                         not r["begin_matches_planned_endpoint"] or not r["end_matches_planned_endpoint"] or
                         not r["line_style_matches_source_master"] or
                         not r["line_color_matches_scheme"]]
            wrong_masters = [r["scene_id"] for r in interface_rows if not r.get("master_matches_source")]
            wrong_wire_masters = [r["scene_id"] for r in wire_rows if
                                  not r.get("uses_expected_native_master") or
                                  not r.get("native_master_signature_matches_source")]
            wire_master_usage = {name: sum(1 for row in wire_rows if row["master_name"] == name)
                                 for name in EMBEDDED_WIRE_MASTER_NAMES.values()}
            bad_frames = [r["scene_id"] for r in frames if r["line_pattern"] != 2]
            bad_frame_geometry = [r["scene_id"] for r in frames if not r["frame_bbox_matches_plan"]]
            missing_embedded_wire_masters = [name for name, matches in document_master_matches.items() if not matches]
            passed = (not missing and not no_ports and not bad_port_geometry and not bad_wires and not wrong_masters and
                      not wrong_wire_masters and not bad_frames and not bad_frame_geometry and
                      not missing_embedded_wire_masters and
                      not route_collisions and not obstacle_collisions and
                      not shared_segment_collisions and
                      len(frames) == len(frame_expected))
            return {"path": str(path), "passed": passed, "expected": {"interfaces": len(interface_expected),
                    "wires": len(wire_expected), "cloud_frames": len(frame_expected)},
                    "persisted": {"interfaces": len(interface_rows), "wires": len(wire_rows), "cloud_frames": len(frames)},
                    "missing_scene_ids": missing, "interfaces_without_six_points_or_not_blank": no_ports,
                    "interfaces_not_touching_exactly_one_frame_side": bad_port_geometry,
                    "wrong_interface_masters": wrong_masters, "wrong_wire_masters": wrong_wire_masters,
                    "wire_masters_missing_from_document_stencil": missing_embedded_wire_masters,
                    "embedded_wire_master_names": document_master_matches,
                    "native_wire_master_usage": wire_master_usage,
                    "wires_without_two_interface_glues": bad_wires, "cloud_frames_not_dashed": bad_frames,
                    "wires_entering_interface_rectangles": route_collisions,
                    "wires_entering_unrelated_frames": obstacle_collisions,
                    "wires_sharing_route_segments": shared_segment_collisions,
                    "cloud_frames_with_wrong_geometry": bad_frame_geometry,
                    "interfaces": interface_rows, "wires": wire_rows, "cloud_frames": frames}
        except Exception as exc:
            return {"path": str(path), "passed": False, "phase": phase,
                    "error_type": type(exc).__name__, "message": str(exc), "repr": repr(exc)}
        finally:
            _close(doc)
            _close(stencil)
            _quit(app)


@mcp.tool()
def export_page_preview(vsdx_path: str, page_name: str, output_path: str) -> dict[str, Any]:
    """Render one saved Visio page to a local PNG or SVG using native Visio export."""
    source = _path(vsdx_path, extensions=(".vsdx",))
    output = _path(output_path, extensions=(".png", ".svg"), must_exist=False)
    if output.exists():
        raise FileExistsError(output)
    app = doc = None
    with _COM_LOCK:
        try:
            app = _start_visio()
            doc = _open(app, source, read_only=True)
            page = doc.Pages.ItemU(page_name)
            page.Export(str(output))
            if not output.is_file() or output.stat().st_size < 64:
                raise RuntimeError("Visio returned without writing a usable preview.")
            return {"output_path": str(output), "format": output.suffix[1:].lower(),
                    "size_bytes": output.stat().st_size, "page_name": page_name}
        finally:
            _close(doc)
            _quit(app)


if __name__ == "__main__":
    mcp.run()
