#!/usr/bin/env python3
"""Local structural and geometry QA for the editable L2/L3 Visio scheme set.

The checker reads the VSDX Open Packaging Convention XML directly. It does not
modify the drawings, use OCR, call cloud services, or claim source-topology
acceptance without an explicit inventory or manual PDF comparison.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
import zipfile
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET


NS = "{http://schemas.microsoft.com/office/visio/2012/main}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
TOL = 0.025
TOUCH_TOL = 0.065
ROUTE_TOL = 0.12
OBJECT_CLEARANCE_TOL = 0.05
GREEN = {"#21a366", "#33b050", "#00b050", "#00a86b", "#00b06b", "#009958"}
KEYBOARD_PUNCTUATION = set("!@#$%^&*()-_=+[]{}\\|;:'\",./<>?`~")
ADMIN_SCHEME_EXCLUSIONS = re.compile(
    r"согласован|утвержда|разработал|проверил|подпис|контактная информация|телефон|факс|исполнитель|фио|должност|\bдат[аы]\b",
    re.I,
)
NATIVE_VECTOR_TERMS = (
    "odf", "ddf", "кросс", "cross-connect", "cross connect", "атс", "atc",
    "телефон", "разъем", "соединитель", "оптический разъем", "кросс рду",
)


@dataclass
class Finding:
    severity: str
    code: str
    file: str
    page: str
    shape: str = ""
    related: str = ""
    message: str = ""
    bbox_in: list[float] | None = None


@dataclass
class ShapeInfo:
    id: str
    name: str
    kind: str
    master: str
    text: str
    cells: dict[str, str]
    bbox: tuple[float, float, float, float] | None
    raw: ET.Element = field(repr=False)
    transform: tuple[float, float, float, float, float, float] = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


@dataclass
class PageInfo:
    name: str
    width: float
    height: float
    part: str
    shapes: list[ShapeInfo]
    connects: list[dict[str, str]]


def fnum(value: Any, default: float = 0.0) -> float:
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def cell_map(shape: ET.Element) -> dict[str, str]:
    return {c.get("N", ""): c.get("V", "") for c in shape.findall(NS + "Cell")}


def user_cell(shape: ShapeInfo | ET.Element, name: str) -> str:
    raw = shape.raw if isinstance(shape, ShapeInfo) else shape
    for section in raw.findall(NS + "Section"):
        if section.get("N") != "User":
            continue
        for row in section.findall(NS + "Row"):
            if row.get("N") != name:
                continue
            value = row.find(NS + "Cell[@N='Value']")
            if value is not None:
                return (value.get("V") or "").strip().strip('"')
    return ""


def shape_text(shape: ET.Element) -> str:
    node = shape.find(NS + "Text")
    if node is None:
        return ""
    # Text after <cp>/<pp> is stored as a tail, so itertext is required.
    return "".join(node.itertext()).replace("\r\n", "\n").replace("\r", "\n").strip()


def text_font_families(shape: ET.Element) -> set[str]:
    """Return explicit font families used by the shape's text runs."""
    fonts: set[str] = set()
    for cell in shape.iter(NS + "Cell"):
        if cell.get("N") not in {"Font", "Char.Font"}:
            continue
        formula = (cell.get("F") or "").strip()
        value = (cell.get("V") or "").strip()
        match = re.fullmatch(r'FONT\("([^"]+)"\)', formula, re.I)
        if match:
            fonts.add(match.group(1).strip())
        elif formula.startswith("THEMEVAL("):
            fonts.add("THEME (unresolved)")
        elif value and not re.fullmatch(r"-?\d+(?:\.\d+)?", value):
            fonts.add(value)
        elif formula:
            fonts.add(formula)
    return fonts


def shape_bbox(cells: dict[str, str]) -> tuple[float, float, float, float] | None:
    try:
        x, y = fnum(cells["PinX"]), fnum(cells["PinY"])
        w, h = abs(fnum(cells["Width"])), abs(fnum(cells["Height"]))
        # ShapeSheet angle cell values in VSDX are radians, even though Visio
        # UI and COM report the corresponding rotation in degrees.
        angle = fnum(cells.get("Angle"))
        # Axis-aligned envelope of a rotated rectangle.
        ew = abs(w * math.cos(angle)) + abs(h * math.sin(angle))
        eh = abs(h * math.cos(angle)) + abs(w * math.sin(angle))
        return (x - ew / 2, y - eh / 2, x + ew / 2, y + eh / 2)
    except (KeyError, TypeError, ValueError):
        return None


def apply_transform(t: tuple[float, float, float, float, float, float], x: float, y: float) -> tuple[float, float]:
    a, b, c, d, tx, ty = t
    return a * x + c * y + tx, b * x + d * y + ty


def compose_transform(a: tuple[float, float, float, float, float, float],
                      b: tuple[float, float, float, float, float, float]) -> tuple[float, float, float, float, float, float]:
    aa, ab, ac, ad, atx, aty = a
    ba, bb, bc, bd, btx, bty = b
    return (aa * ba + ac * bb, ab * ba + ad * bb,
            aa * bc + ac * bd, ab * bc + ad * bd,
            aa * btx + ac * bty + atx, ab * btx + ad * bty + aty)


def transformed_bbox(cells: dict[str, str], t: tuple[float, float, float, float, float, float]) -> tuple[float, float, float, float] | None:
    try:
        x, y = fnum(cells["PinX"]), fnum(cells["PinY"])
        w, h = abs(fnum(cells["Width"])), abs(fnum(cells["Height"]))
        angle = fnum(cells.get("Angle"))
        corners = []
        for ox, oy in ((-w / 2, -h / 2), (-w / 2, h / 2), (w / 2, -h / 2), (w / 2, h / 2)):
            lx = x + ox * math.cos(angle) - oy * math.sin(angle)
            ly = y + ox * math.sin(angle) + oy * math.cos(angle)
            corners.append(apply_transform(t, lx, ly))
        xs, ys = [v[0] for v in corners], [v[1] for v in corners]
        return min(xs), min(ys), max(xs), max(ys)
    except (KeyError, TypeError, ValueError):
        return None


def group_transform(group: ET.Element) -> tuple[float, float, float, float, float, float]:
    """Map a group's child-coordinate space into its parent-coordinate space."""
    c = cell_map(group)
    pinx, piny = fnum(c.get("PinX")), fnum(c.get("PinY"))
    locx = fnum(c.get("LocPinX"), fnum(c.get("Width")) / 2)
    locy = fnum(c.get("LocPinY"), fnum(c.get("Height")) / 2)
    width, height = abs(fnum(c.get("Width"))), abs(fnum(c.get("Height")))
    children = group.find(NS + "Shapes")
    local_boxes = [shape_bbox(cell_map(s)) for s in (list(children) if children is not None else []) if s.tag == NS + "Shape"]
    local_boxes = [b for b in local_boxes if b]
    if local_boxes:
        left, bottom = min(b[0] for b in local_boxes), min(b[1] for b in local_boxes)
        right, top = max(b[2] for b in local_boxes), max(b[3] for b in local_boxes)
        src_w, src_h = right - left, top - bottom
        sx = width / src_w if src_w > 1e-9 else 1.0
        sy = height / src_h if src_h > 1e-9 else 1.0
        cx, cy = (left + right) / 2, (bottom + top) / 2
    else:
        sx = sy = 1.0
        cx, cy = locx, locy
    angle = fnum(c.get("Angle"))
    fx = -1.0 if fnum(c.get("FlipX")) else 1.0
    fy = -1.0 if fnum(c.get("FlipY")) else 1.0
    a = math.cos(angle) * sx * fx
    b = math.sin(angle) * sx * fx
    cc = -math.sin(angle) * sy * fy
    d = math.cos(angle) * sy * fy
    tx, ty = pinx - a * cx - cc * cy, piny - b * cx - d * cy
    return a, b, cc, d, tx, ty


def overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> tuple[float, float]:
    return max(0.0, min(a[2], b[2]) - max(a[0], b[0])), max(0.0, min(a[3], b[3]) - max(a[1], b[1]))


def contains(a: tuple[float, float, float, float], b: tuple[float, float, float, float], tol: float = TOL) -> bool:
    return b[0] >= a[0] - tol and b[1] >= a[1] - tol and b[2] <= a[2] + tol and b[3] <= a[3] + tol


def distance_to_rect(x: float, y: float, b: tuple[float, float, float, float]) -> float:
    dx = max(b[0] - x, 0.0, x - b[2])
    dy = max(b[1] - y, 0.0, y - b[3])
    return math.hypot(dx, dy)


def text_lines(text: str) -> list[str]:
    return [line.strip() for line in text.split("\n") if line.strip()]


def font_inches(shape: ET.Element) -> float:
    sizes = []
    for sec in shape.findall(NS + "Section"):
        if sec.get("N") != "Character":
            continue
        for row in sec.findall(NS + "Row"):
            for c in row.findall(NS + "Cell"):
                if c.get("N") == "Size":
                    v = fnum(c.get("V"))
                    if v > 0:
                        # These files store values such as 0.0833 with U=PT;
                        # visually that is an inch-scale font height, not .08 pt.
                        sizes.append(v if v < 1 else v / 72.0)
    return max(sizes, default=0.0833)


def estimate_text_size(shape: ShapeInfo) -> tuple[float, float]:
    """Conservative rendered-glyph estimate in inches, excluding fixed text boxes."""
    lines = text_lines(shape.text)
    if not lines:
        return 0.0, 0.0
    fs = font_inches(shape.raw)
    weighted = []
    for line in lines:
        # Narrow spaces/punctuation and wide capitals/Cyrillic are accounted for
        # approximately; rendered-page visual review remains a separate gate.
        units = sum(0.32 if c.isspace() else 0.38 if c in "ilI.,:;!'|" else 0.82 if c in "MWШЩЖФЮ" else 0.56 for c in line)
        weighted.append(units * fs)
    return max(weighted, default=0.0), len(lines) * fs * 1.28


def estimated_glyph_width(text: str, font_height_in: float) -> float:
    units = sum(0.32 if c.isspace() else 0.38 if c in "ilI.,:;!'|" else 0.82 if c in "MWШЩЖФЮ" else 0.56 for c in text)
    return units * font_height_in


def wrap_device_label(text: str, max_width: float, font_height_in: float) -> tuple[int, float]:
    """Estimate normal Visio word wrapping at spaces, hyphens and slashes."""
    lines_used = 0
    max_unbreakable = 0.0
    for hard_line in text_lines(text):
        chunks = re.findall(r"[^\s/-]+(?:[-/])?|\s+", hard_line)
        current = ""
        for chunk in chunks:
            proposed = (current + chunk).strip()
            width = estimated_glyph_width(proposed, font_height_in)
            if not current or width <= max_width:
                current = proposed
                max_unbreakable = max(max_unbreakable, width)
                continue
            lines_used += 1
            current = chunk.strip()
            piece_width = estimated_glyph_width(current, font_height_in)
            max_unbreakable = max(max_unbreakable, piece_width)
        if current:
            lines_used += 1
    return max(1, lines_used), max_unbreakable


def text_box(shape: ShapeInfo, estimated: bool = True) -> tuple[float, float, float, float] | None:
    if not shape.bbox or not shape.text:
        return None
    b = shape.bbox
    c = shape.cells
    if shape.name.startswith(("element_frame_", "object_", "subobject_", "sub_object_", "frame_n")) and "TxtWidth" in c:
        try:
            pinx, piny = fnum(c["PinX"]), fnum(c["PinY"])
            locx = fnum(c.get("LocPinX"), fnum(c["Width"]) / 2)
            locy = fnum(c.get("LocPinY"), fnum(c["Height"]) / 2)
            tx = fnum(c.get("TxtPinX"), locx)
            ty = fnum(c.get("TxtPinY"), locy)
            tw = abs(fnum(c.get("TxtWidth"), fnum(c["Width"])))
            th = abs(fnum(c.get("TxtHeight"), fnum(c["Height"])))
            cx, cy = pinx - locx + tx, piny - locy + ty
            angle = fnum(c.get("Angle")) + fnum(c.get("TxtAngle"))
            pts = [apply_transform(shape.transform,
                                   cx + ox * math.cos(angle) - oy * math.sin(angle),
                                   cy + ox * math.sin(angle) + oy * math.cos(angle))
                   for ox, oy in ((-tw / 2, -th / 2), (-tw / 2, th / 2), (tw / 2, -th / 2), (tw / 2, th / 2))]
            xs, ys = [v[0] for v in pts], [v[1] for v in pts]
            return min(xs), min(ys), max(xs), max(ys)
        except (KeyError, ValueError):
            pass
    if estimated:
        w, h = estimate_text_size(shape)
        w = min(max(w, 0.05), abs(fnum(c.get("Width"), b[2] - b[0])))
        h = min(max(h, 0.05), abs(fnum(c.get("Height"), b[3] - b[1])))
        cx, cy = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2
        return (cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)
    return b


def parse_page_xml(zf: zipfile.ZipFile, part: str, name: str, page_w: float, page_h: float) -> PageInfo:
    root = ET.fromstring(zf.read("visio/pages/" + part))
    shapes = []

    def walk(container: ET.Element, transform: tuple[float, float, float, float, float, float]) -> None:
        for node in list(container):
            if node.tag != NS + "Shape":
                continue
            cells = cell_map(node)
            shapes.append(ShapeInfo(
                id=node.get("ID", ""), name=node.get("NameU") or node.get("Name") or "",
                kind=node.get("Type", ""), master=node.get("Master", ""),
                text=shape_text(node), cells=cells, bbox=transformed_bbox(cells, transform), raw=node,
                transform=transform,
            ))
            children = node.find(NS + "Shapes")
            if children is not None:
                walk(children, compose_transform(transform, group_transform(node)))

    shapes_node = root.find(NS + "Shapes")
    if shapes_node is not None:
        walk(shapes_node, (1.0, 0.0, 0.0, 1.0, 0.0, 0.0))
    conns_node = root.find(NS + "Connects")
    connects = [dict(c.attrib) for c in list(conns_node)] if conns_node is not None else []
    return PageInfo(name=name, width=page_w, height=page_h, part=part, shapes=shapes, connects=connects)


def master_aspects(zf: zipfile.ZipFile) -> dict[str, float]:
    result: dict[str, float] = {}
    try:
        masters_root = ET.fromstring(zf.read("visio/masters/masters.xml"))
        rel_root = ET.fromstring(zf.read("visio/masters/_rels/masters.xml.rels"))
        rels = {r.get("Id", ""): r.get("Target", "") for r in rel_root}
        for master in masters_root.iter(NS + "Master"):
            mid = master.get("ID", "")
            rel = master.find(NS + "Rel")
            rid = next((v for k, v in (rel.attrib.items() if rel is not None else []) if k.endswith("}id")), "")
            target = rels.get(rid, "")
            if not target:
                continue
            path = target.lstrip("/") if target.startswith("/") else "visio/masters/" + target.replace("..", "")
            try:
                rt = ET.fromstring(zf.read(path))
            except KeyError:
                # Relationship targets normally resolve relative to visio/masters.
                parent = Path("visio/masters")
                bits = []
                for item in (parent / target).parts:
                    if item == "..":
                        if bits:
                            bits.pop()
                    elif item not in (".", ""):
                        bits.append(item)
                rt = ET.fromstring(zf.read("/".join(bits)))
            candidates = list(rt.iter(NS + "Shape"))
            if not candidates:
                continue
            c = cell_map(candidates[0])
            w, h = abs(fnum(c.get("Width"))), abs(fnum(c.get("Height")))
            if w > 0 and h > 0:
                result[mid] = w / h
    except (KeyError, ET.ParseError, zipfile.BadZipFile):
        pass
    return result


def master_text_fonts(zf: zipfile.ZipFile) -> dict[str, set[str]]:
    """Resolve explicit text fonts inherited from page-shape masters."""
    result: dict[str, set[str]] = {}
    try:
        masters_root = ET.fromstring(zf.read("visio/masters/masters.xml"))
        rel_root = ET.fromstring(zf.read("visio/masters/_rels/masters.xml.rels"))
        rels = {r.get("Id", ""): r.get("Target", "") for r in rel_root}
        for master in masters_root.iter(NS + "Master"):
            mid = master.get("ID", "")
            rel = master.find(NS + "Rel")
            rid = next((v for k, v in (rel.attrib.items() if rel is not None else []) if k.endswith("}id")), "")
            target = rels.get(rid, "")
            if not target:
                continue
            path = target.lstrip("/") if target.startswith("/") else "visio/masters/" + target.replace("..", "")
            try:
                root = ET.fromstring(zf.read(path))
            except KeyError:
                bits = []
                for item in (Path("visio/masters") / target).parts:
                    if item == "..":
                        if bits:
                            bits.pop()
                    elif item not in (".", ""):
                        bits.append(item)
                root = ET.fromstring(zf.read("/".join(bits)))
            fonts: set[str] = set()
            for shape in root.iter(NS + "Shape"):
                if shape_text(shape):
                    fonts.update(text_font_families(shape))
            if fonts:
                result[mid] = fonts
    except (KeyError, ET.ParseError, zipfile.BadZipFile):
        return result
    return result


def document_text_style_fonts(zf: zipfile.ZipFile) -> dict[str, set[str]]:
    """Resolve the effective font for document TextStyle references.

    Visio commonly stores a shape's TextStyle as a reference to a document
    StyleSheet. The actual Character.Font may be inherited through another
    StyleSheet (for example, Normal -> Theme). Looking only at cells physically
    embedded in the page shape incorrectly reports those shapes as fontless.
    """
    try:
        root = ET.fromstring(zf.read("visio/document.xml"))
    except (KeyError, ET.ParseError, zipfile.BadZipFile):
        return {}
    styles = {node.get("ID", ""): node for node in root.iter(NS + "StyleSheet") if node.get("ID")}
    cache: dict[str, set[str]] = {}

    def resolve(style_id: str, seen: set[str] | None = None) -> set[str]:
        if style_id in cache:
            return set(cache[style_id])
        if not style_id or style_id not in styles:
            return set()
        seen = set() if seen is None else set(seen)
        if style_id in seen:
            return set()
        seen.add(style_id)
        style = styles[style_id]
        direct = text_font_families(style)
        if direct:
            cache[style_id] = direct
            return set(direct)
        inherited = resolve(style.get("TextStyle", ""), seen)
        cache[style_id] = inherited
        return set(inherited)

    return {style_id: resolve(style_id) for style_id in styles}


def route_points(shape: ShapeInfo) -> list[tuple[float, float]]:
    c = shape.cells
    try:
        pinx, piny = fnum(c["PinX"]), fnum(c["PinY"])
        locx = fnum(c.get("LocPinX"), fnum(c["Width"]) / 2)
        locy = fnum(c.get("LocPinY"), fnum(c["Height"]) / 2)
    except KeyError:
        return []
    angle = fnum(c.get("Angle"))
    result = []

    def local_to_page(gx: float, gy: float) -> tuple[float, float]:
        x, y = pinx + gx - locx, piny + gy - locy
        if angle:
            dx, dy = x - pinx, y - piny
            x = pinx + dx * math.cos(angle) - dy * math.sin(angle)
            y = piny + dx * math.sin(angle) + dy * math.cos(angle)
        return apply_transform(shape.transform, x, y)

    geom = [s for s in shape.raw.findall(NS + "Section") if (s.get("N") or "").startswith("Geometry")]
    for section in geom:
        section_points = []
        for row in section.findall(NS + "Row"):
            if row.get("T") not in ("MoveTo", "LineTo"):
                continue
            # Visio geometry rows omit coordinates that equal zero. A missing
            # MoveTo coordinate is therefore 0, and a connector with no
            # initial MoveTo starts at its local origin. Treating an omitted
            # coordinate as NaN dropped real endpoints and produced false
            # wire_endpoint_gap reports for correctly glued native connectors.
            vals = {x.get("N"): fnum(x.get("V"), 0.0) for x in row.findall(NS + "Cell")}
            if row.get("T") == "LineTo" and not section_points:
                section_points.append(local_to_page(0.0, 0.0))
            section_points.append(local_to_page(vals.get("X", 0.0), vals.get("Y", 0.0)))
        result.extend(section_points)
    if len(result) < 2:
        # Some Visio dynamic connectors persist only Begin/End cells.
        if all(k in c for k in ("BeginX", "BeginY", "EndX", "EndY")):
            result = [apply_transform(shape.transform, fnum(c["BeginX"]), fnum(c["BeginY"])),
                      apply_transform(shape.transform, fnum(c["EndX"]), fnum(c["EndY"]))]
    return result


def segment_rect_interior(a: tuple[float, float], b: tuple[float, float], r: tuple[float, float, float, float], margin: float = 0.012) -> bool:
    """True when a line segment traverses the interior (not just touches the edge)."""
    left, bottom, right, top = r[0] + margin, r[1] + margin, r[2] - margin, r[3] - margin
    if left >= right or bottom >= top:
        return False
    dx, dy = b[0] - a[0], b[1] - a[1]
    lo, hi = 0.0, 1.0
    for p, q in ((-dx, a[0] - left), (dx, right - a[0]), (-dy, a[1] - bottom), (dy, top - a[1])):
        if abs(p) < 1e-12:
            if q < 0:
                return False
            continue
        t = q / p
        if p < 0:
            lo = max(lo, t)
        else:
            hi = min(hi, t)
        if lo > hi:
            return False
    return (hi - lo) * math.hypot(dx, dy) > 0.04


def point_segment_distance(p: tuple[float, float], a: tuple[float, float], b: tuple[float, float]) -> float:
    dx, dy = b[0] - a[0], b[1] - a[1]
    denom = dx * dx + dy * dy
    if denom == 0:
        return math.hypot(p[0] - a[0], p[1] - a[1])
    t = max(0.0, min(1.0, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / denom))
    return math.hypot(p[0] - (a[0] + t * dx), p[1] - (a[1] + t * dy))


def line_overlap_length(a1: tuple[float, float], a2: tuple[float, float], b1: tuple[float, float], b2: tuple[float, float], tol: float = 0.025) -> float:
    da = (a2[0] - a1[0], a2[1] - a1[1])
    db = (b2[0] - b1[0], b2[1] - b1[1])
    la, lb = math.hypot(*da), math.hypot(*db)
    if la < 1e-9 or lb < 1e-9:
        return 0.0
    cross = abs(da[0] * db[1] - da[1] * db[0]) / (la * lb)
    if cross > 0.015 or point_segment_distance(b1, a1, a2) > tol or point_segment_distance(b2, a1, a2) > tol:
        return 0.0
    ux, uy = da[0] / la, da[1] / la
    p1, p2 = 0.0, la
    q1 = (b1[0] - a1[0]) * ux + (b1[1] - a1[1]) * uy
    q2 = (b2[0] - a1[0]) * ux + (b2[1] - a1[1]) * uy
    return max(0.0, min(p2, max(q1, q2)) - max(p1, min(q1, q2)))


def segment_intersection_point(a1: tuple[float, float], a2: tuple[float, float],
                               b1: tuple[float, float], b2: tuple[float, float],
                               tol: float = 0.005) -> tuple[float, float] | None:
    """Return a contact point for two route segments, including collinear overlap."""
    rx, ry = a2[0] - a1[0], a2[1] - a1[1]
    sx, sy = b2[0] - b1[0], b2[1] - b1[1]
    denom = rx * sy - ry * sx
    qx, qy = b1[0] - a1[0], b1[1] - a1[1]
    if abs(denom) > 1e-12:
        t = (qx * sy - qy * sx) / denom
        u = (qx * ry - qy * rx) / denom
        if -tol <= t <= 1 + tol and -tol <= u <= 1 + tol:
            return (a1[0] + t * rx, a1[1] + t * ry)
        return None
    if abs(qx * ry - qy * rx) > tol * max(1.0, math.hypot(rx, ry)):
        return None
    if line_overlap_length(a1, a2, b1, b2, tol=tol) > tol:
        if abs(rx) >= abs(ry):
            lo = max(min(a1[0], a2[0]), min(b1[0], b2[0]))
            hi = min(max(a1[0], a2[0]), max(b1[0], b2[0]))
            x = (lo + hi) / 2
            y = a1[1] if abs(ry) < 1e-12 else a1[1] + (x - a1[0]) * ry / rx
            return (x, y)
        lo = max(min(a1[1], a2[1]), min(b1[1], b2[1]))
        hi = min(max(a1[1], a2[1]), max(b1[1], b2[1]))
        y = (lo + hi) / 2
        x = a1[0] if abs(rx) < 1e-12 else a1[0] + (y - a1[1]) * rx / ry
        return (x, y)
    endpoints = (a1, a2, b1, b2)
    touching = [(point, other) for point in (a1, a2) for other in (b1, b2)
                if math.dist(point, other) <= tol]
    if touching:
        return tuple((touching[0][0][i] + touching[0][1][i]) / 2 for i in (0, 1))
    for point in endpoints:
        if point_segment_distance(point, a1, a2) <= tol and point_segment_distance(point, b1, b2) <= tol:
            return point
    return None


class Auditor:
    def __init__(self, inventory: dict[str, Any] | None = None):
        self.findings: list[Finding] = []
        self.page_summaries: list[dict[str, Any]] = []
        self.manual_pages: list[dict[str, str]] = []
        self.inventory = inventory or {}

    def add(self, severity: str, code: str, file: str, page: str, shape: str = "", related: str = "", message: str = "", bbox: tuple[float, float, float, float] | None = None) -> None:
        self.findings.append(Finding(severity, code, file, page, shape, related, message, [round(v, 4) for v in bbox] if bbox else None))

    def audit_file(self, path: Path, source_pdf: str = "", preview_dir: Path | None = None,
                   page_names: set[str] | None = None) -> None:
        filename = path.name
        try:
            with zipfile.ZipFile(path) as zf:
                bad = zf.testzip()
                if bad:
                    self.add("error", "package_crc", filename, "", message=f"Поврежден элемент архива: {bad}")
                    return
                names = set(zf.namelist())
                if "visio/pages/pages.xml" not in names or "visio/pages/_rels/pages.xml.rels" not in names:
                    self.add("error", "not_editable_vsdx", filename, "", message="В пакете отсутствует структура страниц Visio")
                    return
                page_root = ET.fromstring(zf.read("visio/pages/pages.xml"))
                rel_root = ET.fromstring(zf.read("visio/pages/_rels/pages.xml.rels"))
                rels = {r.get("Id", ""): r.get("Target", "") for r in rel_root}
                masters = master_aspects(zf)
                inherited_fonts = master_text_fonts(zf)
                text_style_fonts = document_text_style_fonts(zf)
                pages: list[PageInfo] = []
                for pnode in page_root.iter(NS + "Page"):
                    pname = pnode.get("NameU") or pnode.get("Name") or ""
                    rel = pnode.find(NS + "Rel")
                    rid = next((v for k, v in (rel.attrib.items() if rel is not None else []) if k.endswith("}id")), "")
                    target = rels.get(rid, "")
                    if not target:
                        self.add("error", "page_relationship_missing", filename, pname, message="Не найден XML-ресурс страницы")
                        continue
                    ps = pnode.find(NS + "PageSheet")
                    pc = cell_map(ps) if ps is not None else {}
                    pages.append(parse_page_xml(zf, target, pname, fnum(pc.get("PageWidth")), fnum(pc.get("PageHeight"))))
                if not pages:
                    self.add("error", "no_pages", filename, "", message="В файле не найдено страниц Visio")
                    return
                if page_names is None:
                    l3 = [p for p in pages if p.name.strip().upper() == "L3"]
                    l2 = [p for p in pages if re.fullmatch(r"L2\s+лист\s+\d+", p.name.strip(), re.I)]
                    if len(l3) != 1:
                        self.add("error", "l3_page_count", filename, "", message=f"Нужно ровно 1 страницу L3; найдено {len(l3)}")
                    if not l2:
                        self.add("error", "l2_pages_missing", filename, "", message="Не найдены страницы с именами L2 лист N")
                    pnames = [p.name for p in pages]
                    for name, count in Counter(pnames).items():
                        if count > 1:
                            self.add("error", "duplicate_page_name", filename, name, message=f"Имя страницы повторяется {count} раза")
                    l2nums = [int(re.search(r"(\d+)$", p.name).group(1)) for p in l2]
                    if len(l2nums) != len(set(l2nums)):
                        self.add("error", "duplicate_source_page_number", filename, "", message="Повторяется номер исходного листа L2")
                    expected_order = [p.name for p in sorted(l2, key=lambda page: int(re.search(r"(\d+)$", page.name).group(1)))] + [p.name for p in l3]
                    if len(l3) == 1 and pnames != expected_order:
                        self.add("error", "page_order", filename, "", message="Порядок листов должен быть L2 по номеру исходной страницы, затем L3")

                selected_pages = pages
                if page_names is not None:
                    by_page_name = {p.name: p for p in pages}
                    missing = sorted(page_names - by_page_name.keys())
                    for missing_name in missing:
                        self.add("error", "page_scope_missing", filename, missing_name,
                                 message="Запрошенная страница для QA отсутствует в VSDX")
                    selected_pages = [p for p in pages if p.name in page_names]

                # A complete page-sized bitmap cannot masquerade as an editable redraw.
                for page in selected_pages:
                    self.audit_page(filename, page, masters, inherited_fonts, text_style_fonts, preview_dir)
                self.audit_inventory(filename, selected_pages)
                self.page_summaries.extend({"file": filename, "page": p.name, "width_in": p.width, "height_in": p.height,
                                            "shapes": len(p.shapes), "objects": sum(s.name.startswith("object_") for s in p.shapes),
                                            "subobjects": sum(s.name.startswith(("subobject_", "sub_object_")) for s in p.shapes),
                                            "device_frames": sum(s.name.startswith("element_frame_") for s in p.shapes),
                                            "icons": sum(s.name.startswith("icon_") for s in p.shapes),
                                            "interfaces": sum(s.name.startswith("interface_") for s in p.shapes),
                                            "wires": sum(s.name.startswith("wire_") for s in p.shapes)} for p in selected_pages)
                for p in selected_pages:
                    self.manual_pages.append({"file": filename, "page": p.name, "source_pdf": source_pdf,
                                              "source_check": "pending", "visual_check": "pending"})
        except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError) as exc:
            self.add("error", "file_read_error", filename, "", message=f"Не удалось прочитать VSDX: {exc}")

    def audit_page(self, filename: str, page: PageInfo, masters: dict[str, float],
                   inherited_fonts: dict[str, set[str]], text_style_fonts: dict[str, set[str]],
                   preview_dir: Path | None) -> None:
        p = page.name
        by_id = {s.id: s for s in page.shapes}
        by_name = {s.name: s for s in page.shapes}
        objects = [s for s in page.shapes if s.name.startswith("object_")]
        subobjects = [s for s in page.shapes if s.name.startswith(("subobject_", "sub_object_"))]
        legacy_group_frames = [s for s in page.shapes if re.fullmatch(r"frame_n\d+\.\d+", s.name) and int(fnum(s.cells.get("LinePattern"), -1)) == 1]
        legacy_device_frames = [s for s in page.shapes if re.fullmatch(r"frame_n\d+", s.name) and int(fnum(s.cells.get("LinePattern"), -1)) == 2]
        frames = [s for s in page.shapes if s.name.startswith("element_frame_")] + legacy_device_frames
        icons = [s for s in page.shapes if s.name.startswith("icon_")]
        interfaces = [s for s in page.shapes if s.name.startswith("interface_")]
        wires = [s for s in page.shapes if s.name.startswith("wire_")]
        auto_lines = [s for s in page.shapes
                      if s.name.startswith("annotation_auto_") or
                      user_cell(s, "AnnotationLine").strip().casefold() in {"true", "1"}]
        annotations = [s for s in page.shapes if s.name.startswith(("text_", "label_")) and s.text]
        solid_boxes = objects + legacy_group_frames
        dashed_subobjects = subobjects
        blocks_by_scene = {
            user_cell(block, "NativeSceneID"): block
            for block in solid_boxes + subobjects
            if user_cell(block, "NativeSceneID")
        }
        text_by_scene = {
            user_cell(shape, "NativeSceneID"): shape
            for shape in page.shapes
            if shape.text.strip() and user_cell(shape, "NativeSceneID")
        }
        for text_shape in (s for s in page.shapes if s.text.strip()):
            families = text_font_families(text_shape.raw)
            if not families:
                families = text_style_fonts.get(text_shape.raw.get("TextStyle", ""), set())
            if not families and text_shape.master:
                families = inherited_fonts.get(text_shape.master, set())
            if not families:
                self.add("error", "text_font_unspecified", filename, p, text_shape.name,
                         message="У текстовой фигуры не задан шрифт Calibri явно", bbox=text_shape.bbox)
            else:
                non_calibri = sorted(font for font in families if font.casefold() != "calibri")
                if non_calibri:
                    self.add("error", "text_font_not_calibri", filename, p, text_shape.name,
                             message=f"Все надписи должны быть Calibri; найдено: {', '.join(non_calibri)}", bbox=text_shape.bbox)
        for sub in dashed_subobjects:
            allowed_subobject_colors = {"#414141", "#404040", "#464646", "#000000"}
            if int(fnum(sub.cells.get("LinePattern"), -1)) != 2 or sub.cells.get("LineColor", "").lower() not in allowed_subobject_colors:
                self.add("error", "subobject_frame_style", filename, p, sub.name,
                         f"Рамка подобъекта должна быть темно-серой и пунктирной; LinePattern={sub.cells.get('LinePattern')}, LineColor={sub.cells.get('LineColor')}", sub.bbox)
            if fnum(sub.cells.get("FillForegndTrans"), 1.0) < 0.99:
                self.add("error", "subobject_frame_fill", filename, p, sub.name, message="Пунктирная рамка подобъекта должна быть прозрачной", bbox=sub.bbox)
            if not sub.text.strip():
                self.add("error", "subobject_title_missing", filename, p, sub.name, message="У подобъекта нет названия внутри рамки", bbox=sub.bbox)
            self.check_text_fit(filename, p, sub, sub.bbox, "subobject_title_fit")

        # Site/object boxes: solid, filled, named in the editable rectangle.
        for obj in solid_boxes:
            b = obj.bbox
            if not obj.text.strip():
                self.add("error", "object_title_missing", filename, p, obj.name, message="Название объекта/подобъекта должно быть внутри его прямоугольника", bbox=b)
            lp = int(fnum(obj.cells.get("LinePattern"), -1))
            color = obj.cells.get("LineColor", "").lower()
            fill = obj.cells.get("FillForegnd", "").lower()
            trans = fnum(obj.cells.get("FillForegndTrans"), 1.0)
            if lp != 1 or trans >= 0.99 or (fill and fill not in {"#f2f2f2", "#f3f3f3", "#f4f4f4", "#ffffff", "#f0f0f0"}):
                self.add("error", "object_frame_style", filename, p, obj.name, message=f"Рамка объекта должна быть сплошной и иметь светлую заливку; LinePattern={lp}, Fill={fill}, transparency={trans:g}", bbox=b)
            self.check_text_fit(filename, p, obj, b, "object_title_fit")

        for i, a in enumerate(solid_boxes + subobjects):
            if not a.bbox:
                continue
            for bshape in (solid_boxes + subobjects)[i + 1:]:
                if not bshape.bbox or contains(a.bbox, bshape.bbox) or contains(bshape.bbox, a.bbox):
                    continue
                dx, dy = overlap(a.bbox, bshape.bbox)
                if dx > TOL and dy > TOL:
                    self.add("error", "object_block_overlap", filename, p, a.name, bshape.name,
                             f"Соседние объектные блоки перекрываются на {dx:.3f} x {dy:.3f} in", a.bbox)

        # Detect the oversized page around a much smaller actual object layout.
        measured = [s.bbox for s in solid_boxes if s.bbox]
        if measured and page.width > 0 and page.height > 0:
            left, bottom = min(b[0] for b in measured), min(b[1] for b in measured)
            right, top = max(b[2] for b in measured), max(b[3] for b in measured)
            fill_x, fill_y = (right - left) / page.width, (top - bottom) / page.height
            if fill_y < 0.55 or fill_x < 0.60:
                self.add("warning", "page_excess_whitespace", filename, p,
                         message=f"Объектные блоки занимают {fill_x:.0%} ширины и {fill_y:.0%} высоты страницы; проверьте лишнее пустое поле")

        # Every network element is independent, dashed, green, editable and inside an object.
        frame_suffixes = {}
        for frame in frames:
            if frame.name.startswith("element_frame_"):
                suffix = frame.name[len("element_frame_"):]
                suffix = suffix[:-len("_frame")] if suffix.endswith("_frame") else suffix
            else:
                suffix = frame.name[len("frame_"):]
            frame_suffixes[suffix] = frame
            legacy_label = by_name.get("label_" + suffix)
            has_embedded_label = bool(frame.text.strip())
            if not has_embedded_label and legacy_label and legacy_label.text.strip() and frame.bbox and legacy_label.bbox and contains(frame.bbox, legacy_label.bbox):
                has_embedded_label = True
                self.add("error", "device_label_separate_shape", filename, p, legacy_label.name, frame.name,
                         "Подпись элемента находится внутри блока, но создана отдельной фигурой текста")
            if not has_embedded_label:
                self.add("error", "device_label_missing", filename, p, frame.name, message="Нет подписи внутри пунктирного блока устройства", bbox=frame.bbox)
            if int(fnum(frame.cells.get("LinePattern"), -1)) != 2 or frame.cells.get("LineColor", "").lower() not in GREEN:
                self.add("error", "device_frame_style", filename, p, frame.name,
                         f"Рамка элемента должна быть зеленой пунктирной; LinePattern={frame.cells.get('LinePattern')}, LineColor={frame.cells.get('LineColor')}", frame.bbox)
            if fnum(frame.cells.get("FillForegndTrans"), 1.0) < 0.99:
                self.add("error", "device_frame_fill", filename, p, frame.name, message="Пунктирная рамка элемента не должна иметь непрозрачную заливку", bbox=frame.bbox)
            icon_name = "icon_" + suffix
            icon = by_name.get(icon_name)
            if icon is None and not any(term in frame.text.lower() for term in NATIVE_VECTOR_TERMS):
                # Some non-network equipment symbols are assembled from editable
                # primitive shapes instead of a Cisco stencil master. Count that as
                # an icon only when the frame contains the named body shape for this
                # device; stray lines or interface wires do not satisfy the rule.
                vector_members = [
                    s for s in page.shapes
                    if s.name.startswith("symbol_" + suffix + "_")
                    and s.kind != "Foreign" and s.bbox and frame.bbox
                    and contains(frame.bbox, s.bbox, tol=0.015)
                ]
                # A native editable symbol may be assembled from multiple
                # named primitives (for example, a patch panel plus its ports).
                has_vector_icon = len(vector_members) >= 2
                if not has_vector_icon:
                    self.add("error", "device_icon_missing", filename, p, frame.name,
                             f"Не найдена отдельная иконка {icon_name} или редактируемый векторный символ", frame.bbox)
            if icon and frame.bbox and icon.bbox:
                if not contains(frame.bbox, icon.bbox, tol=0.015):
                    self.add("error", "icon_outside_frame", filename, p, icon.name, frame.name, "Иконка выходит за собственную пунктирную рамку", icon.bbox)
                if icon.master in masters:
                    master_ratio = masters[icon.master]
                    ratio = abs(fnum(icon.cells.get("Width"))) / max(abs(fnum(icon.cells.get("Height"))), 1e-9)
                    err = abs(ratio / master_ratio - 1.0)
                    if err > 0.025:
                        self.add("error", "icon_aspect_ratio", filename, p, icon.name, frame.name,
                                 f"Соотношение сторон отличается от мастера на {err * 100:.1f}%", icon.bbox)
                else:
                    self.add("warning", "icon_master_unknown", filename, p, icon.name, frame.name,
                             f"Не удалось определить мастер {icon.master}; соотношение сторон не подтверждено", icon.bbox)
                tbox = text_box(frame, estimated=False)
                if tbox and overlap(tbox, icon.bbox)[0] > TOL and overlap(tbox, icon.bbox)[1] > TOL:
                    self.add("warning", "device_text_icon_overlap_estimate", filename, p, frame.name, icon.name,
                             "Области текста и иконки пересекаются; требуется визуальное подтверждение фактических глифов", tbox)
            if frame.bbox:
                enclosing = [o for o in solid_boxes + subobjects if o.bbox and contains(o.bbox, frame.bbox)]
                owner_id = user_cell(frame, "OwnerSubobjectID") or user_cell(frame, "OwnerObjectID")
                declared_owner = blocks_by_scene.get(owner_id) if owner_id else None
                standalone = user_cell(frame, "Standalone").casefold() in {"true", "1", "yes"}
                if owner_id:
                    if declared_owner is None:
                        self.add("error", "device_owner_missing", filename, p, frame.name, owner_id,
                                 "Указанный объект/подобъект не найден на странице", frame.bbox)
                    elif not declared_owner.bbox or not contains(declared_owner.bbox, frame.bbox):
                        self.add("error", "device_owner_containment", filename, p, frame.name, declared_owner.name,
                                 "Рамка устройства должна целиком находиться внутри указанного объекта/подобъекта", frame.bbox)
                elif standalone:
                    if enclosing:
                        self.add("error", "standalone_inside_object", filename, p, frame.name, enclosing[0].name,
                                 "Элемент помечен как отдельный, но геометрически находится внутри объекта", frame.bbox)
                    for other in solid_boxes + subobjects:
                        if not other.bbox:
                            continue
                        dx, dy = overlap(frame.bbox, other.bbox)
                        gap_x = max(other.bbox[0] - frame.bbox[2], frame.bbox[0] - other.bbox[2], 0.0)
                        gap_y = max(other.bbox[1] - frame.bbox[3], frame.bbox[1] - other.bbox[3], 0.0)
                        separation = math.hypot(gap_x, gap_y)
                        if (dx > 0 and dy > 0) or separation <= OBJECT_CLEARANCE_TOL:
                            self.add("error", "standalone_device_object_clearance", filename, p, frame.name, other.name,
                                     "Пунктирная рамка элемента вне объекта пересекает или касается объектной рамки", frame.bbox)
                elif not enclosing:
                    self.add("error", "device_owner_undeclared", filename, p, frame.name,
                             message="У устройства не указан объект/подобъект и не подтверждено standalone=true", bbox=frame.bbox)
                else:
                    self.add("error", "device_owner_undeclared", filename, p, frame.name, enclosing[0].name,
                             "Для устройства внутри объекта в сводке не указан владелец", frame.bbox)
            self.check_text_fit(filename, p, frame, frame.bbox, "device_label_fit")

        for icon in icons:
            suffix = icon.name[len("icon_"):]
            if suffix not in frame_suffixes:
                # Older L3 pages use frame_nXXX instead of element_frame_pN_nXXX_frame.
                legacy_suffix = suffix.removeprefix("n")
                legacy_frame = by_name.get("frame_n" + legacy_suffix)
                if not legacy_frame or int(fnum(legacy_frame.cells.get("LinePattern"), -1)) != 2:
                    self.add("error", "icon_frame_missing", filename, p, icon.name, message="У отдельной иконки нет собственной пунктирной рамки", bbox=icon.bbox)

        # A physical block must not sit over another physical block, except true nesting.
        for i, a in enumerate(frames):
            for bshape in frames[i + 1:]:
                if not a.bbox or not bshape.bbox or contains(a.bbox, bshape.bbox) or contains(bshape.bbox, a.bbox):
                    continue
                dx, dy = overlap(a.bbox, bshape.bbox)
                if dx > TOL and dy > TOL:
                    self.add("error", "device_block_overlap", filename, p, a.name, bshape.name,
                             f"Пунктирные блоки двух элементов перекрываются на {dx:.3f} x {dy:.3f} in", a.bbox)

        # Interface tags are one-line, readable and touch a single device-frame side.
        for iface in interfaces:
            if not iface.text.strip():
                self.add("error", "interface_label_missing", filename, p, iface.name, message="Интерфейсная бирка пустая", bbox=iface.bbox)
            if "\n" in iface.text:
                self.add("error", "interface_multiline", filename, p, iface.name,
                         "Текст интерфейса должен быть в одну строку", iface.bbox)
            if "..." in iface.text or "…" in iface.text:
                self.add("error", "text_truncated", filename, p, iface.name, message="В подписи интерфейса есть многоточие/обрезка", bbox=iface.bbox)
            self.check_text_fit(filename, p, iface, iface.bbox, "interface_text_fit")
            # Verify a single rendered line against both the physical tag width
            # and the ShapeSheet text block width. The builder reserves the same
            # conservative Calibri width plus native tag margins.
            fs_in = font_inches(iface.raw)
            required_span = (len(" ".join(iface.text.split())) * fs_in * 72.0 * 0.70 + 7.2) / 72.0
            physical_span = abs(fnum(iface.cells.get("Width"), 0.0))
            text_span = abs(fnum(iface.cells.get("TxtWidth"), physical_span))
            if physical_span + 1e-4 < required_span or text_span + 1e-4 < required_span:
                self.add("error", "interface_wrapped_width", filename, p, iface.name,
                         f"Бирка должна оставаться в одну строку: требуется {required_span:.3f} in, ширина фигуры {physical_span:.3f} in, текстового блока {text_span:.3f} in",
                         iface.bbox)
            if iface.bbox:
                hit_frames = []
                for frame in frames:
                    if not frame.bbox:
                        continue
                    dx, dy = overlap(iface.bbox, frame.bbox)
                    if dx > TOL and dy > TOL:
                        hit_frames.append(frame)
                        self.add("error", "interface_enters_device_frame", filename, p, iface.name, frame.name,
                                 "Интерфейсная бирка заходит внутрь пунктирного блока устройства", iface.bbox)
                nearest = []
                cx, cy = (iface.bbox[0] + iface.bbox[2]) / 2, (iface.bbox[1] + iface.bbox[3]) / 2
                for frame in frames:
                    if not frame.bbox:
                        continue
                    fb = frame.bbox
                    proj_x = max(0.0, min(iface.bbox[2], fb[2]) - max(iface.bbox[0], fb[0]))
                    proj_y = max(0.0, min(iface.bbox[3], fb[3]) - max(iface.bbox[1], fb[1]))
                    gap_x = max(fb[0] - iface.bbox[2], iface.bbox[0] - fb[2], 0.0)
                    gap_y = max(fb[1] - iface.bbox[3], iface.bbox[1] - fb[3], 0.0)
                    edge_gap = min(gap_x if proj_y > 0 else float("inf"), gap_y if proj_x > 0 else float("inf"))
                    if edge_gap <= TOUCH_TOL:
                        nearest.append((edge_gap, frame))
                nearest.sort(key=lambda q: q[0])
                if not nearest:
                    self.add("error", "interface_not_touching_device", filename, p, iface.name,
                             "Не найдено касание интерфейсной бирки одной стороной рамки устройства", iface.bbox)
                elif len(nearest) > 1 and abs(nearest[0][0] - nearest[1][0]) < 0.01:
                    self.add("error", "interface_ambiguous_attachment", filename, p, iface.name,
                             nearest[0][1].name + " / " + nearest[1][1].name,
                             "Бирка близко к нескольким рамкам; вручную подтвердите правильную сторону", iface.bbox)

                owner_ids = [user_cell(iface, "OwnerObjectID"), user_cell(iface, "OwnerSubobjectID")]
                owner_ids = [value for value in owner_ids if value]
                owners = []
                if owner_ids:
                    for owner_id in owner_ids:
                        owner = blocks_by_scene.get(owner_id)
                        if owner is None:
                            self.add("error", "interface_owner_missing", filename, p, iface.name, owner_id,
                                     "Не найдена рамка объекта или подобъекта, указанная владельцем интерфейса", iface.bbox)
                        else:
                            owners.append(owner)
                elif nearest:
                    attached_frame = nearest[0][1]
                    owners = [owner for owner in solid_boxes + subobjects
                              if owner.bbox and attached_frame.bbox and contains(owner.bbox, attached_frame.bbox, tol=0.005)]
                for owner in owners:
                    if owner.bbox and not contains(owner.bbox, iface.bbox, tol=0.005):
                        self.add("error", "interface_outside_owner", filename, p, iface.name, owner.name,
                                 "Интерфейсная бирка должна целиком находиться внутри рамки своего объекта/подобъекта",
                                 iface.bbox)

        for index, iface in enumerate(interfaces):
            if not iface.bbox:
                continue
            for other in interfaces[index + 1:]:
                if not other.bbox:
                    continue
                dx, dy = overlap(iface.bbox, other.bbox)
                if dx > TOL and dy > TOL:
                    self.add("error", "interface_block_overlap", filename, p, iface.name, other.name,
                             "Блоки интерфейсов не должны накладываться друг на друга", iface.bbox)

        # Embedded text and independent annotations: no clipping, ellipsis, keyboard-only issues.
        text_shapes = [s for s in page.shapes if s.text.strip()]
        dedicated_text_owners = {s.name for s in (solid_boxes + subobjects + frames + interfaces)}
        embedded_title_boxes: list[tuple[ShapeInfo, tuple[float, float, float, float]]] = []
        block_shapes = [*solid_boxes, *subobjects, *frames, *icons, *interfaces]
        for owner in [*solid_boxes, *subobjects]:
            if not owner.text.strip():
                continue
            title_bbox = text_box(owner, estimated=False)
            if not title_bbox:
                continue
            embedded_title_boxes.append((owner, title_bbox))
            for obstacle in block_shapes:
                if obstacle.id == owner.id or not obstacle.bbox:
                    continue
                # The owner's own enclosing object/site frame is expected to contain its title.
                if (obstacle in solid_boxes + subobjects and owner.bbox and
                        contains(obstacle.bbox, owner.bbox, tol=0.005)):
                    continue
                dx, dy = overlap(title_bbox, obstacle.bbox)
                if dx > TOL and dy > TOL:
                    rule = "object_title_collision" if owner in solid_boxes else "subobject_title_collision"
                    self.add("error", rule, filename, p, owner.name, obstacle.name,
                             "Зона названия объекта/подобъекта перекрывает рамку, иконку или бирку; блоки должны быть разведены",
                             title_bbox)
        for s in text_shapes:
            if "..." in s.text or "…" in s.text:
                self.add("error", "text_truncated", filename, p, s.name, message="В тексте есть многоточие или явная обрезка", bbox=s.bbox)
            bad = sorted(set(ch for ch in s.text if not (ch.isalpha() or ch.isdigit() or ch.isspace() or ch in KEYBOARD_PUNCTUATION)))
            if bad:
                self.add("error", "non_keyboard_symbols", filename, p, s.name,
                         "Символы вне обычной русской/английской клавиатуры: " + " ".join(repr(x) for x in bad[:12]), s.bbox)
            if ADMIN_SCHEME_EXCLUSIONS.search(s.text):
                self.add("error", "administrative_metadata_present", filename, p, s.name,
                         message="На технической схеме оставлена подпись для согласования, утверждения, ответственного лица или контактных данных", bbox=s.bbox)
            # Dedicated owners were already checked against their own text rectangle.
            if s.name not in dedicated_text_owners:
                self.check_text_fit(filename, p, s, s.bbox,
                                    "text_height_fit" if len(text_lines(s.text)) > 1 else "text_width_fit")

        # Conservative glyph estimate avoids treating a fixed 2.6-inch text container
        # as if every pixel were ink; ambiguous intersections are warnings for render QA.
        text_geoms = []
        for ann in annotations:
            tb = text_box(ann, estimated=True)
            if tb:
                text_geoms.append((ann, tb))
                for other in interfaces:
                    if other.bbox and contains(other.bbox, tb):
                        self.add("warning", "interface_label_separate_shape", filename, p, ann.name, other.name,
                                 "Текст интерфейса находится отдельной фигурой внутри бирки; по правилу его следует хранить в самой бирке", tb)
                for other in icons:
                    if other.bbox and overlap(tb, other.bbox)[0] > TOL and overlap(tb, other.bbox)[1] > TOL:
                        self.add("warning", "text_over_icon_estimate", filename, p, ann.name, other.name,
                                 "Текст пересекает иконку по оценке размера глифов", tb)
                for other in interfaces:
                    if other.bbox and overlap(tb, other.bbox)[0] > TOL and overlap(tb, other.bbox)[1] > TOL and not contains(other.bbox, tb):
                        self.add("warning", "text_over_interface_estimate", filename, p, ann.name, other.name,
                                 "Текст перекрывает интерфейсную бирку", tb)
                for other in frames:
                    if other.bbox and overlap(tb, other.bbox)[0] > TOL and overlap(tb, other.bbox)[1] > TOL and not contains(other.bbox, tb):
                        self.add("warning", "text_over_device_block_estimate", filename, p, ann.name, other.name,
                                 "Текст перекрывает пунктирный блок устройства или выходит на него", tb)
            # A one-line annotation with an actual break is an error only for interfaces;
            # other labels may retain source line breaks if they fit their own container.
        for idx, (a, ab) in enumerate(text_geoms):
            for b, bb in text_geoms[idx + 1:]:
                if overlap(ab, bb)[0] > TOL and overlap(ab, bb)[1] > TOL:
                    self.add("warning", "text_text_overlap_estimate", filename, p, a.name, b.name,
                             "Расчетные области текста перекрываются; проверить и развести", ab)
            for owner, title_bbox in embedded_title_boxes:
                if a.id == owner.id:
                    continue
                if overlap(ab, title_bbox)[0] > TOL and overlap(ab, title_bbox)[1] > TOL:
                    self.add("error", "text_embedded_title_overlap", filename, p, a.name, owner.name,
                             "Отдельная подпись перекрывает встроенное название объекта/подобъекта", ab)

        # Wires stay separate, connect to two interface shapes, and avoid unrelated blocks.
        endpoint_map: dict[str, list[ShapeInfo]] = defaultdict(list)
        for co in page.connects:
            source_id, target_id = co.get("FromSheet", ""), co.get("ToSheet", "")
            if source_id in by_id and by_id[source_id].name.startswith("wire_"):
                endpoint_map[source_id].append(by_id.get(target_id))
        routes = {}
        for wire in wires:
            endpoints = [x for x in endpoint_map.get(wire.id, []) if x is not None]
            endpoint_ifaces = [x for x in endpoints if x.name.startswith("interface_")]
            if len(endpoints) != 2 or len(endpoint_ifaces) != 2 or len({x.id for x in endpoint_ifaces}) != 2:
                self.add("error", "wire_endpoints", filename, p, wire.name,
                         ", ".join(x.name for x in endpoints),
                         f"Провод должен быть склеен с двумя отдельными интерфейсными блоками; найдено связей {len(endpoints)}, интерфейсов {len(endpoint_ifaces)}", wire.bbox)
            m = re.search(r"wire_(p\d+)_e(\d+)$", wire.name)
            if m and len(endpoint_ifaces) == 2:
                expected = {f"interface_{m.group(1)}_e{m.group(2)}_source_iface",
                            f"interface_{m.group(1)}_e{m.group(2)}_target_iface"}
                actual = {x.name for x in endpoint_ifaces}
                if actual != expected:
                    self.add("warning", "wire_endpoint_identity", filename, p, wire.name,
                             ", ".join(sorted(actual)), "Концы провода не соответствуют биркам source/target с тем же ID")
            pts = route_points(wire)
            if len(pts) < 2:
                self.add("warning", "wire_geometry_unknown", filename, p, wire.name,
                         message="Не удалось прочитать маршрут провода из Geometry")
                continue
            routes[wire.name] = pts
            for endpoint in endpoint_ifaces:
                if endpoint.bbox and min(distance_to_rect(*pts[0], endpoint.bbox), distance_to_rect(*pts[-1], endpoint.bbox)) > ROUTE_TOL:
                    self.add("warning", "wire_endpoint_gap", filename, p, wire.name, endpoint.name,
                             "Геометрический конец провода отстоит от склеенной бирки интерфейса", wire.bbox)
            target_ids = {x.id for x in endpoint_ifaces}
            # Routing metadata is stored in Visio's User section, not as
            # top-level ShapeSheet cells. Read the same values the builder wrote.
            route_clearance = max(0.0, fnum(user_cell(wire, "RouteClearanceIn"), 0.06))
            if route_clearance < 0.04 - 1e-8:
                self.add("error", "wire_clearance_too_small", filename, p, wire.name,
                         message=(f"Зазор маршрута {route_clearance:.3f} in меньше минимума "
                                  "0.040 in; провод может визуально сливаться с соседним"),
                         bbox=wire.bbox)
            allowed_ids = set(user_cell(wire, "RouteAllowedFrames").split("|"))
            allowed_names = {name for scene in allowed_ids if scene for name in
                              ("object_" + scene, "subobject_" + scene, "sub_object_" + scene)}
            block_obstacles: list[ShapeInfo] = [*solid_boxes, *dashed_subobjects, *frames, *icons]
            for obstacle in block_obstacles:
                if not obstacle.bbox or obstacle.name in allowed_names:
                    continue
                l, b, r, t = obstacle.bbox
                padded = (l-route_clearance, b-route_clearance,
                          r+route_clearance, t+route_clearance)
                if any(segment_rect_interior(a, z, padded) for a, z in zip(pts, pts[1:])):
                    code = "wire_through_device" if obstacle.name.startswith(("element_frame_", "frame_n", "icon_")) else "wire_through_object"
                    self.add("error", code, filename, p, wire.name, obstacle.name,
                             f"Провод заходит в блок/иконку или проходит ближе {route_clearance:.2f} in",
                             obstacle.bbox)
                    break
            obstacles: list[ShapeInfo] = [*interfaces]
            for obstacle in obstacles:
                if not obstacle.bbox or obstacle.id in target_ids:
                    continue
                l, b, r, t = obstacle.bbox
                padded = (l-route_clearance, b-route_clearance,
                          r+route_clearance, t+route_clearance)
                for a, b in zip(pts, pts[1:]):
                    if segment_rect_interior(a, b, padded):
                        code = "wire_through_interface"
                        self.add("error", code, filename, p, wire.name, obstacle.name,
                                 f"Провод проходит через чужую бирку интерфейса или подходит ближе {route_clearance:.2f} in",
                                 obstacle.bbox)
                        break
            for ann in annotations:
                tb = text_box(ann, estimated=True)
                if tb and any(segment_rect_interior(a, b, tb) for a, b in zip(pts, pts[1:])):
                    self.add("error", "wire_through_text_estimate", filename, p, wire.name, ann.name,
                             "Маршрут пересекает область подписи; сборщик должен автоматически обойти текстовый блок", tb)
            for owner, title_bbox in embedded_title_boxes:
                if any(segment_rect_interior(a, b, title_bbox) for a, b in zip(pts, pts[1:])):
                    self.add("error", "wire_through_embedded_title", filename, p, wire.name, owner.name,
                             "Провод проходит через встроенное название объекта/подобъекта", title_bbox)
            for x, y in pts:
                if x < -TOL or y < -TOL or x > page.width + TOL or y > page.height + TOL:
                    self.add("warning", "wire_outside_page", filename, p, wire.name,
                             message="Маршрут провода выходит за границы страницы", bbox=wire.bbox)
                    break

        wire_list = list(routes.items())
        for i, (na, pa) in enumerate(wire_list):
            for nb, pb in wire_list[i + 1:]:
                duplicated = False
                for a1, a2 in zip(pa, pa[1:]):
                    for b1, b2 in zip(pb, pb[1:]):
                        if line_overlap_length(a1, a2, b1, b2) > 0.12:
                            self.add("error", "wires_merged", filename, p, na, nb,
                                     "Два провода совпадают на общем участке более 0.12 in", None)
                            duplicated = True
                            break
                    if duplicated:
                        break

        # Auto-routed page-edge lines must remain clear of all unrelated blocks.
        for line in auto_lines:
            pts = route_points(line)
            if len(pts) < 2:
                self.add("error", "auto_line_geometry_unknown", filename, p, line.name,
                         message="Не удалось прочитать точки автоматической выносной линии", bbox=line.bbox)
                continue
            allowed_ids = set(user_cell(line, "RouteAllowedFrames").split("|"))
            allowed_names = {name for scene in allowed_ids if scene for name in
                             ("object_" + scene, "subobject_" + scene, "sub_object_" + scene)}
            clearance = max(0.0, fnum(user_cell(line, "RouteClearanceIn"), 0.0))
            exit_element = user_cell(line, "RouteExitElement")
            exit_frame_name = "element_frame_" + re.sub(r"[^A-Za-z0-9_]", "_", exit_element) + "_frame" if exit_element else ""
            block_shapes = [*solid_boxes, *subobjects, *frames, *icons]
            for obstacle in block_shapes:
                if not obstacle.bbox or obstacle.name in allowed_names:
                    continue
                l, b, r, t = obstacle.bbox
                terminal_exit = bool(exit_element and obstacle.name == exit_frame_name)
                padding = 0.0 if terminal_exit else clearance
                padded = (l-padding, b-padding, r+padding, t+padding)
                if any(segment_rect_interior(a, z, padded) for a, z in zip(pts, pts[1:])):
                    self.add("error", "auto_line_clearance", filename, p, line.name,
                             obstacle.name,
                             ("Выходная часть линии заходит внутрь исходного блока" if terminal_exit else
                              f"Автоматическая линия пересекает рамку/иконку или подходит ближе {clearance:.2f} in"),
                             obstacle.bbox)
                    break
            for obstacle in interfaces:
                if obstacle.bbox and any(segment_rect_interior(a, z, obstacle.bbox)
                                         for a, z in zip(pts, pts[1:])):
                    self.add("error", "auto_line_through_interface", filename, p, line.name,
                             obstacle.name,
                             "Автоматическая линия проходит через интерфейсную бирку", obstacle.bbox)
                    break
            for ann in text_shapes:
                tb = text_box(ann, estimated=True)
                if tb and any(segment_rect_interior(a, z, tb) for a, z in zip(pts, pts[1:])):
                    self.add("error", "auto_line_through_text", filename, p, line.name, ann.name,
                             "Вспомогательная стрелка пересекает текст или подпись", tb)
                    break
            for owner, title_bbox in embedded_title_boxes:
                if any(segment_rect_interior(a, z, title_bbox) for a, z in zip(pts, pts[1:])):
                    self.add("error", "auto_line_through_embedded_title", filename, p, line.name, owner.name,
                             "Вспомогательная линия пересекает встроенное название объекта/подобъекта", title_bbox)
                    break
            for wire_name, wire_pts in routes.items():
                crossing = None
                for first, last in zip(pts, pts[1:]):
                    for wire_first, wire_last in zip(wire_pts, wire_pts[1:]):
                        contact = segment_intersection_point(first, last, wire_first, wire_last)
                        if contact is None:
                            continue
                        shared_route_end = (
                            min(math.dist(contact, pts[0]), math.dist(contact, pts[-1])) <= 0.02 and
                            min(math.dist(contact, wire_pts[0]), math.dist(contact, wire_pts[-1])) <= 0.02
                        )
                        if not shared_route_end:
                            crossing = contact
                            break
                    if crossing is not None:
                        break
                if crossing is not None:
                    self.add("warning", "auto_line_crosses_wire", filename, p, line.name, wire_name,
                             f"Вспомогательная линия пересекает провод в точке {crossing[0]:.3f}, {crossing[1]:.3f} in; проверить PDF",
                             None)
            target_text_id = user_cell(line, "RouteTargetText")
            if target_text_id:
                target = text_by_scene.get(target_text_id)
                if target is None or target.bbox is None:
                    self.add("error", "auto_line_target_text_missing", filename, p, line.name, target_text_id,
                             "Для выноски не найдена связанная текстовая надпись", line.bbox)
                else:
                    if fnum(line.cells.get("EndArrow"), 0.0) <= 0:
                        self.add("error", "auto_line_target_arrow_missing", filename, p, line.name, target.name,
                                 "Выноска, связанная с надписью, должна иметь стрелку на конце", line.bbox)
                    endpoint = pts[-1]
                    left, bottom, right, top = target.bbox
                    inside = left + 1e-4 < endpoint[0] < right - 1e-4 and bottom + 1e-4 < endpoint[1] < top - 1e-4
                    gap = distance_to_rect(endpoint[0], endpoint[1], target.bbox)
                    if inside or gap > 0.08:
                        self.add("error", "auto_line_target_text_mismatch", filename, p, line.name, target.name,
                                 f"Конец стрелки должен указывать на связанную надпись; отступ от нее {gap:.3f} in",
                                 target.bbox)

        # Every network element should have a touching interface tag and at least
        # one wire glued to one of its tags. This is only a candidate warning:
        # source sheets may intentionally show a spare or off-page endpoint, so
        # compare every finding with the PDF before deleting or adding equipment.
        wire_counts_by_interface: Counter[str] = Counter()
        for endpoints in endpoint_map.values():
            for endpoint in endpoints:
                if endpoint is not None and endpoint.name.startswith("interface_"):
                    wire_counts_by_interface[endpoint.id] += 1

        attached_interfaces: dict[str, list[ShapeInfo]] = defaultdict(list)
        for iface in interfaces:
            if not iface.bbox:
                continue
            for frame in frames:
                if not frame.bbox:
                    continue
                fb, ib = frame.bbox, iface.bbox
                proj_x = max(0.0, min(ib[2], fb[2]) - max(ib[0], fb[0]))
                proj_y = max(0.0, min(ib[3], fb[3]) - max(ib[1], fb[1]))
                gap_x = max(fb[0] - ib[2], ib[0] - fb[2], 0.0)
                gap_y = max(fb[1] - ib[3], ib[1] - fb[3], 0.0)
                edge_gap = min(gap_x if proj_y > 0 else float("inf"),
                               gap_y if proj_x > 0 else float("inf"))
                if edge_gap <= TOUCH_TOL:
                    attached_interfaces[frame.id].append(iface)

        for frame in frames:
            contacts = attached_interfaces.get(frame.id, [])
            connected = [iface for iface in contacts if wire_counts_by_interface[iface.id] > 0]
            if not contacts:
                self.add("warning", "device_without_interface", filename, p, frame.name,
                         message="У сетевого элемента нет интерфейсной бирки, касающейся его рамки; сравните с PDF и проверьте возможный лишний блок", bbox=frame.bbox)
            elif not connected:
                self.add("warning", "device_without_connection", filename, p, frame.name,
                         ", ".join(iface.name for iface in contacts),
                         "Бирки касаются рамки, но ни одна не приклеена к проводу; проверьте источник и возможный пропуск соединения", frame.bbox)

        # Device frames should not collide with independent annotations.
        # The estimate is intentionally conservative; final visual acceptance is explicit.
        if preview_dir:
            preview = preview_dir / f"{Path(filename).stem}__{p.replace(' ', '_')}.png"
            if not preview.exists() or preview.stat().st_size == 0:
                self.add("warning", "preview_missing", filename, p, message=f"Нет PNG для визуальной проверки: {preview}")

        if page.width > 0 and page.height > 0:
            page_area = page.width * page.height
            for s in page.shapes:
                if s.kind == "Foreign" and s.bbox:
                    area = max(0.0, s.bbox[2] - s.bbox[0]) * max(0.0, s.bbox[3] - s.bbox[1])
                    if area / page_area > 0.70:
                        self.add("error", "whole_page_raster_background", filename, p, s.name,
                                 message="Foreign object covers most of the page; editable reconstruction cannot be replaced by a full-page image", bbox=s.bbox)

    def check_text_fit(self, filename: str, page: str, shape: ShapeInfo,
                       owner: tuple[float, float, float, float] | None, code: str) -> None:
        if not shape.text.strip():
            return
        c = shape.cells
        # Embedded labels have a dedicated text rectangle; free text uses shape dimensions.
        if any(k in c for k in ("TxtWidth", "TxtHeight")):
            avail_w = abs(fnum(c.get("TxtWidth"), fnum(c.get("Width"))))
            avail_h = abs(fnum(c.get("TxtHeight"), fnum(c.get("Height"))))
        else:
            avail_w = abs(fnum(c.get("Width"), owner[2] - owner[0] if owner else 0.0))
            avail_h = abs(fnum(c.get("Height"), owner[3] - owner[1] if owner else 0.0))
        width, height = estimate_text_size(shape)
        wrap_note = ""
        if code == "device_label_fit" and avail_w > 0:
            wrapped_count, width = wrap_device_label(shape.text, avail_w, font_inches(shape.raw))
            height = wrapped_count * font_inches(shape.raw) * 1.28
            wrap_note = f" после оценки переноса ({wrapped_count} строк)"
        if width > avail_w + 0.04 or height > avail_h + 0.04:
            self.add("warning", code, filename, page, shape.name,
                     f"Оценка текста {width:.2f} x {height:.2f} in больше поля {avail_w:.2f} x {avail_h:.2f} in{wrap_note}; возможна обрезка", owner)

    def audit_inventory(self, filename: str, pages: list[PageInfo]) -> None:
        # Optional explicit source inventory, never guessed from OCR.
        file_data = self.inventory.get(filename) or self.inventory.get(Path(filename).stem)
        if not file_data:
            return
        expected_pages = file_data.get("pages", file_data) if isinstance(file_data, dict) else {}
        for page in pages:
            key = page.name
            expected = expected_pages.get(key) if isinstance(expected_pages, dict) else None
            if expected is None:
                continue
            frames = [s for s in page.shapes if s.name.startswith("element_frame_")]
            expected_devices = expected.get("devices", [])
            if "device_count" in expected and len(frames) != expected["device_count"]:
                self.add("error", "inventory_device_count", filename, page.name,
                         message=f"По проверенной ведомости устройств должно быть {expected['device_count']}, на странице {len(frames)}")
            if expected_devices:
                actual = Counter(norm_label(s.text) for s in frames)
                exp = Counter(norm_label(x) for x in expected_devices)
                missing = list((exp - actual).elements())
                extra = list((actual - exp).elements())
                if missing or extra:
                    self.add("error", "inventory_device_labels", filename, page.name,
                             message=f"Устройства не совпадают с ведомостью; отсутствуют={missing}; лишние={extra}")


def norm_label(s: str) -> str:
    return re.sub(r"\s+", " ", s.casefold().strip())


def source_topology_status_from_inventory(inventory: dict[str, Any] | None,
                                          filenames: list[str]) -> str:
    if not inventory or not filenames:
        return "not_verified_without_inventory_or_manual_pdf_review"
    statuses: list[str] = []
    for filename in filenames:
        data = inventory.get(filename) or inventory.get(Path(filename).stem)
        if not isinstance(data, dict):
            return "not_verified_without_inventory_or_manual_pdf_review"
        status = str(data.get("source_review_status", "")).casefold()
        if status not in {"manual_checked", "synthetic_fixture"}:
            return "not_verified_without_inventory_or_manual_pdf_review"
        statuses.append(status)
    if all(status == "manual_checked" for status in statuses):
        return "manually_checked_source_summary"
    if all(status == "synthetic_fixture" for status in statuses):
        return "synthetic_fixture_not_source_verified"
    return "mixed_or_unverified_source_inventory"


def source_for_file(stem: str, source_dir: Path | None) -> str:
    if not source_dir or not source_dir.exists():
        return ""
    prefix = re.match(r"\d+", stem)
    files = sorted(source_dir.rglob("*.pdf"))
    station = {
        "01": ("коноша", "рду"), "02": ("шангалы", "рду"),
        # The source filename has a Latin C in place of Cyrillic С in "Савино".
        "03": ("авино",), "04": ("обозерская",), "05": ("плесецк",),
        "06": ("первомайский",), "07": ("заовражье",),
        "08": ("коноша", "цус спмэс"),
    }
    if prefix:
        n = prefix.group(0).zfill(2)
        keys = station.get(n, ())
        for source in files:
            text = (source.stem + " " + " ".join(p.name for p in source.parents)).casefold()
            if keys and all(k in text for k in keys):
                return str(source)
    return ""


def write_outputs(auditor: Auditor, out_dir: Path, input_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    counts = Counter(f.code for f in auditor.findings)
    severities = Counter(f.severity for f in auditor.findings)
    data = {
        "tool": "qa_visio_rules.py",
        "input": str(input_dir.resolve()),
        "pages_audited": len(auditor.page_summaries),
        "files_audited": len({x["file"] for x in auditor.page_summaries}),
        "finding_count": len(auditor.findings),
        "severity_counts": dict(severities),
        "counts_by_rule": dict(sorted(counts.items())),
        "structural_status": "failed" if severities["error"] else "partial" if severities["warning"] else "passed",
        "source_topology_status": source_topology_status_from_inventory(
            auditor.inventory, sorted({x["file"] for x in auditor.page_summaries})),
        "visual_status": "manual_review_required",
        "page_summaries": auditor.page_summaries,
        "findings": [asdict(f) for f in auditor.findings],
        "manual_review": auditor.manual_pages,
    }
    (out_dir / "qa_report.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = ["# QA схем L2/L3", "", f"Вход: `{input_dir.resolve()}`", "",
             f"Проверено файлов: **{data['files_audited']}**; страниц: **{data['pages_audited']}**.",
             f"Результат структурной проверки: **{data['structural_status']}**; ошибок: **{severities['error']}**, предупреждений: **{severities['warning']}**.",
             "", f"Статус исходной сводки: **{data['source_topology_status']}**. Он отражает только явную отметку в ведомости и сам по себе не подтверждает содержимое PDF.",
             "Визуальная проверка итогового рендера остается обязательной; скрипт не делает OCR и не подтверждает топологию по растру автоматически.",
             "", "## Найдено по правилам", ""]
    if counts:
        lines += ["| Правило | Найдено |", "|---|---:|"]
        lines += [f"| `{code}` | {count} |" for code, count in sorted(counts.items())]
    else:
        lines.append("Автоматических нарушений не найдено.")
    orphan_count = sum(1 for f in auditor.findings if f.code in {"device_without_interface", "device_without_connection"})
    lines += ["", f"Кандидатов на проверку неподключенных устройств: **{orphan_count}**. Подробный список с путем к PDF находится в `unconnected_devices.csv`.", ""]
    lines += ["", "## По файлам", ""]
    for filename in sorted({x["file"] for x in auditor.page_summaries}):
        summ = [x for x in auditor.page_summaries if x["file"] == filename]
        hit = [f for f in auditor.findings if f.file == filename]
        lines.append(f"### {filename}")
        lines.append("")
        lines.append(f"Страниц: {len(summ)}; ошибок: {sum(f.severity == 'error' for f in hit)}; предупреждений: {sum(f.severity == 'warning' for f in hit)}.")
        for page in sorted({f.page for f in hit}):
            phits = [f for f in hit if f.page == page]
            lines.append("")
            lines.append(f"**{page or '(файл)'}**")
            for f in phits:
                tail = f" (`{f.shape}`" + (f", `{f.related}`" if f.related else "") + ")" if f.shape else ""
                lines.append(f"- **{f.severity.upper()} `{f.code}`**{tail}: {f.message}")
        lines.append("")
    lines += ["## Проверки по PDF, которые остаются ручными", "",
              "Для каждого листа ниже статус `pending`: сверьте по оригинальному PDF и отметьте `pass`/`fail` в `manual_review.csv`.", "",
              "На каждом листе сверить: границы объектов и подобъектов; количество и модели отдельных устройств; позиции элементов внутри объекта; все надписи и настройки в исходном месте; интерфейсы и подписи портов; цвета/вид проводов и точную топологию; отсутствие наложений в PNG на полном масштабе.", "",
              "## Как запустить", "",
              "```powershell", "python .\\qa_visio_rules.py --input .\\delivery_manual --output .\\_work\\qa_rules_latest --sources \"путь-к-папке-с-исходными-PDF\"", "```", "",
              "Для автоматической сверки количества/подписей добавьте проверенную ведомость: `--inventory inventory.json`. Она должна содержать вручную подтвержденные данные, например `{\"файл.vsdx\": {\"pages\": {\"L2 лист 1\": {\"device_count\": 4, \"devices\": [\"Router\", \"Switch\"]}}}}`.", ""]
    (out_dir / "qa_report.md").write_text("\n".join(lines), encoding="utf-8")
    with (out_dir / "manual_review.csv").open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=["file", "page", "source_pdf", "source_check", "visual_check"])
        writer.writeheader()
        writer.writerows(auditor.manual_pages)

    orphan_codes = {"device_without_interface", "device_without_connection"}
    page_sources = {(x["file"], x["page"]): x["source_pdf"] for x in auditor.manual_pages}
    orphan_rows = []
    for finding in auditor.findings:
        if finding.code not in orphan_codes:
            continue
        orphan_rows.append({
            "file": finding.file,
            "page": finding.page,
            "source_pdf": page_sources.get((finding.file, finding.page), ""),
            "shape": finding.shape,
            "finding": finding.code,
            "related_interfaces": finding.related,
            "review_status": "pending_source_review",
            "recommended_action": (
                "Compare this frame with the same PDF page. Remove only if absent; if present, add its interface tag and source connections."
                if finding.code == "device_without_interface" else
                "Compare with the same PDF page and glue the correct wire to the device interface."
            ),
        })
    with (out_dir / "unconnected_devices.csv").open("w", newline="", encoding="utf-8-sig") as fh:
        fields = ["file", "page", "source_pdf", "shape", "finding", "related_interfaces", "review_status", "recommended_action"]
        writer = csv.DictWriter(fh, fieldnames=fields)
        writer.writeheader()
        writer.writerows(orphan_rows)


def main() -> int:
    default_root = Path(__file__).resolve().parent / "delivery_manual"
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", type=Path, default=default_root, help="Папка с редактируемыми VSDX или один VSDX")
    ap.add_argument("--output", type=Path, default=Path(__file__).resolve().parent / "_work" / "qa_rules_latest")
    ap.add_argument("--sources", type=Path, default=None, help="Папка с исходными PDF для списка ручной сверки")
    ap.add_argument("--previews", type=Path, default=None, help="Папка с PNG-рендерами Visio")
    ap.add_argument("--inventory", type=Path, default=None, help="Вручную проверенный JSON-инвентарь объектов/устройств")
    ap.add_argument("--page", action="append", default=None,
                    help="Проверить только указанную страницу (повторяемый параметр); глобальные проверки книги пропускаются")
    args = ap.parse_args()
    root = args.input.expanduser().resolve()
    out_dir = args.output.expanduser().resolve()
    inventory = json.loads(args.inventory.read_text(encoding="utf-8")) if args.inventory else None
    files = [root] if root.is_file() else sorted(root.glob("*.vsdx"))
    if not files:
        print(f"Не найдены VSDX: {root}", file=sys.stderr)
        return 2
    auditor = Auditor(inventory=inventory)
    for path in files:
        auditor.audit_file(path, source_for_file(path.stem, args.sources), args.previews,
                           set(args.page) if args.page else None)
    write_outputs(auditor, out_dir, root)
    counts = Counter(f.severity for f in auditor.findings)
    print(f"QA complete: {len(files)} files, {len(auditor.page_summaries)} pages; errors={counts['error']}, warnings={counts['warning']}")
    print(f"Markdown: {out_dir / 'qa_report.md'}")
    print(f"JSON: {out_dir / 'qa_report.json'}")
    print(f"Manual checklist: {out_dir / 'manual_review.csv'}")
    print(f"Unconnected element review: {out_dir / 'unconnected_devices.csv'}")
    return 1 if counts["error"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
