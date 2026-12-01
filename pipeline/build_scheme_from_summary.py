from __future__ import annotations

import argparse
import copy
import hashlib
import json
import math
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any
from prepare_vsdx_template import prepare_clean_vsdx


HERE = Path(__file__).resolve().parent
PROJECT = HERE
RUNNER = PROJECT / "run_style_mcp_payload.py"
QA = PROJECT / "qa_visio_rules.py"
RENDER = PROJECT / "render_visio_previews.ps1"
DEFAULT_PYTHON = Path(os.environ.get("VISIO_SCHEME_PYTHON", sys.executable)).expanduser()
DEFAULT_FONT = "Calibri"
DEFAULT_OBJECT_FILL = [242, 242, 242]
DEFAULT_NETWORK_GREEN = [33, 163, 102]
EMBEDDED_TITLE_CLEARANCE_IN = 0.08
EMBEDDED_TITLE_MAX_SHIFT_IN = 1.5
EMBEDDED_TITLE_OWNER_MARGIN_IN = 0.02
LAYOUT_OBSTACLE_CLEARANCE_IN = 0.005
ALLOWED_ROOT = Path(os.environ.get("VISIO_SCHEME_ALLOWED_ROOT",
                                  str(Path.home() / "Desktop" / "работа"))).expanduser().resolve()
TEXT_SUBSTITUTIONS = {
    "\u2116": "N",
    "\u00a0": " ",
    "\u202f": " ",
    "\u2013": "-",
    "\u2014": "-",
    "\u2018": "'",
    "\u2019": "'",
    "\u201c": '"',
    "\u201d": '"',
    "\u00d7": "x",
    "\u00b1": "+/-",
    "\u2192": "->",
    "\u2190": "<-",
    "\u2194": "<->",
    "\u00b0": " deg",
    "\u03bc": "u",
    "\u00b5": "u",
    "\u2082": "2",
    "\u2083": "3",
}


def read_json(path: Path) -> dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("Summary root must be a JSON object")
    return data


def normalize_summary_text(summary: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, str]]]:
    """Apply keyboard-safe text substitutions without editing the source summary."""
    normalized = json.loads(json.dumps(summary, ensure_ascii=False))
    changes: list[dict[str, str]] = []

    def clean(value: str, location: str, one_line: bool = False) -> str:
        result = value.replace("\r\n", "\n").replace("\r", "\n")
        for source, target in TEXT_SUBSTITUTIONS.items():
            if source in result:
                result = result.replace(source, target)
                changes.append({"location": location, "from": source, "to": target})
        if one_line:
            result = " ".join(result.split())
        return result

    for group in ("objects", "subobjects"):
        for index, item in enumerate(normalized.get(group, [])):
            if isinstance(item.get("title"), str):
                item["title"] = clean(item["title"], f"{group}[{index}].title")
    for index, item in enumerate(normalized.get("elements", [])):
        if isinstance(item.get("label"), str):
            item["label"] = clean(item["label"], f"elements[{index}].label")
        for port_index, port in enumerate(item.get("interfaces", [])):
            if isinstance(port.get("text"), str):
                port["text"] = clean(port["text"], f"elements[{index}].interfaces[{port_index}].text", one_line=True)
    for index, item in enumerate(normalized.get("annotations", [])):
        if isinstance(item.get("text"), str):
            item["text"] = clean(item["text"], f"annotations[{index}].text")
        cells = item.get("cells")
        if isinstance(cells, list):
            item["cells"] = [[clean(value, f"annotations[{index}].cells[{row}][{column}]")
                               if isinstance(value, str) else value
                               for column, value in enumerate(values)]
                              for row, values in enumerate(cells)]
    return normalized, changes


def _boxes_overlap(a: list[float], b: list[float], clearance: float = 0.0) -> bool:
    return (min(a[2], b[2]) - max(a[0], b[0]) > -clearance and
            min(a[3], b[3]) - max(a[1], b[1]) > -clearance)


def _boxes_overlap_xy(a: list[float], b: list[float], margin_x: float,
                      margin_y: float) -> bool:
    return (min(a[2], b[2]) - max(a[0], b[0]) > -margin_x and
            min(a[3], b[3]) - max(a[1], b[1]) > -margin_y)


def _translated_box(box_value: list[float], dx: float, dy: float) -> list[float]:
    return [box_value[0] + dx, box_value[1] + dy,
            box_value[2] + dx, box_value[3] + dy]


def _summary_interface_bbox_norm(element: dict[str, Any], port: dict[str, Any]) -> list[float]:
    """Return the tag bounds where Visio places it, touching its device frame."""
    frame = element["frame_bbox_norm"]
    raw = port["bbox_norm"]
    side = str(port.get("side", "right"))
    if side in ("left", "right"):
        span = (raw[2] - raw[0])
        thickness = (raw[3] - raw[1])
        center = (raw[1] + raw[3]) / 2
        if side == "left":
            return [frame[0] - span, center - thickness / 2,
                    frame[0], center + thickness / 2]
        return [frame[2], center - thickness / 2,
                frame[2] + span, center + thickness / 2]
    if side in ("top", "bottom"):
        span = (raw[3] - raw[1])
        thickness = (raw[2] - raw[0])
        center = (raw[0] + raw[2]) / 2
        half_thickness = thickness / 2
        if side == "top":
            return [center - half_thickness, frame[1] - span,
                    center + half_thickness, frame[1]]
        return [center - half_thickness, frame[3],
                center + half_thickness, frame[3] + span]
    raise ValueError(f"Interface {port.get('id')!r} has invalid side {side!r}.")


def _subobject_descendants(summary: dict[str, Any], root_id: str) -> set[str]:
    result = {root_id}
    changed = True
    while changed:
        changed = False
        for item in summary.get("subobjects", []):
            if item.get("parent_id") in result and item.get("id") not in result:
                result.add(item["id"])
                changed = True
    return result


def _summary_group_members(summary: dict[str, Any], kind: str, scene_id: str) -> tuple[set[str], set[str], list[list[float]]]:
    """Return the block and its rigidly moved descendants, including port tags."""
    subobjects: set[str] = set()
    elements: set[str] = set()
    boxes: list[list[float]] = []
    if kind == "subobject":
        subobjects = _subobject_descendants(summary, scene_id)
        boxes.extend(item["bbox_norm"] for item in summary.get("subobjects", [])
                     if item.get("id") in subobjects)
        elements = {item["id"] for item in summary.get("elements", [])
                    if item.get("subobject_id") in subobjects}
    else:
        elements = {scene_id}
    for item in summary.get("elements", []):
        if item.get("id") not in elements:
            continue
        boxes.append(item["frame_bbox_norm"])
        boxes.extend(_summary_interface_bbox_norm(item, port)
                     for port in item.get("interfaces", []))
    return subobjects, elements, boxes


def _shift_summary_group(summary: dict[str, Any], subobject_ids: set[str],
                         element_ids: set[str], dx_norm: float, dy_norm: float) -> None:
    for item in summary.get("subobjects", []):
        if item.get("id") not in subobject_ids:
            continue
        for key in ("bbox_norm", "title_bbox_norm"):
            if isinstance(item.get(key), list):
                item[key] = _translated_box(item[key], dx_norm, dy_norm)
    for item in summary.get("elements", []):
        if item.get("id") not in element_ids:
            continue
        for key in ("frame_bbox_norm", "icon_bbox_norm", "label_bbox_norm"):
            if isinstance(item.get(key), list):
                item[key] = _translated_box(item[key], dx_norm, dy_norm)
        for port in item.get("interfaces", []):
            if isinstance(port.get("bbox_norm"), list):
                port["bbox_norm"] = _translated_box(port["bbox_norm"], dx_norm, dy_norm)
    if abs(dx_norm) > 1e-12 or abs(dy_norm) > 1e-12:
        moved_interfaces = {str(port["id"]) for item in summary.get("elements", [])
                            if str(item.get("id")) in element_ids
                            for port in item.get("interfaces", [])}
        for link in summary.get("links", []):
            if link.get("from") in moved_interfaces or link.get("to") in moved_interfaces:
                link.pop("route_points_norm", None)


def _summary_ancestor_ids(summary: dict[str, Any], owner_id: str) -> set[str]:
    parents = {item["id"]: item.get("parent_id") for item in summary.get("subobjects", [])}
    parents.update({item["id"]: None for item in summary.get("objects", [])})
    result: set[str] = set()
    current = parents.get(owner_id)
    while current and current not in result:
        result.add(current)
        current = parents.get(current)
    return result


def _subobject_downward_limit(summary: dict[str, Any], owner: dict[str, Any],
                              margin_x: float, margin_y: float) -> float:
    """Return the lowest safe bottom for a subobject before its parent/sibling blocks."""
    parent_id = str(owner.get("parent_id", ""))
    parent = next((item for item in summary.get("objects", []) + summary.get("subobjects", [])
                   if str(item.get("id")) == parent_id), None)
    if parent is None:
        return owner["bbox_norm"][3]
    limit = parent["bbox_norm"][3] - margin_y
    owner_box = owner["bbox_norm"]
    for sibling in summary.get("subobjects", []):
        if sibling.get("id") == owner.get("id") or str(sibling.get("parent_id")) != parent_id:
            continue
        box_value = sibling["bbox_norm"]
        if (min(owner_box[2], box_value[2]) - max(owner_box[0], box_value[0]) > 0 and
                box_value[1] >= owner_box[1]):
            limit = min(limit, box_value[1] - margin_y)
    for element in summary.get("elements", []):
        if str(element.get("object_id", "")) != parent_id or element.get("subobject_id"):
            continue
        box_value = element["frame_bbox_norm"]
        if (min(owner_box[2], box_value[2]) - max(owner_box[0], box_value[0]) > 0 and
                box_value[1] >= owner_box[1]):
            limit = min(limit, box_value[1] - margin_y)
    return limit


def _expand_subobject_for_group(summary: dict[str, Any], owner: dict[str, Any],
                                moved_boxes: list[list[float]], margin_x: float,
                                margin_y: float) -> dict[str, Any] | None:
    if not moved_boxes:
        return None
    old_box = list(owner["bbox_norm"])
    new_box = [
        min(old_box[0], min(item[0] for item in moved_boxes) - margin_x),
        min(old_box[1], min(item[1] for item in moved_boxes) - margin_y),
        max(old_box[2], max(item[2] for item in moved_boxes) + margin_x),
        max(old_box[3], max(item[3] for item in moved_boxes) + margin_y),
    ]
    if all(abs(a - b) <= 1e-9 for a, b in zip(old_box, new_box)):
        return None
    parent_id = str(owner.get("parent_id", ""))
    parent = next((item for item in summary.get("objects", []) + summary.get("subobjects", [])
                   if str(item.get("id")) == parent_id), None)
    parent_box = parent.get("bbox_norm") if parent else None
    if (parent_box is None or new_box[0] < parent_box[0] + margin_x - 1e-9 or
            new_box[1] < parent_box[1] + margin_y - 1e-9 or
            new_box[2] > parent_box[2] - margin_x + 1e-9 or
            new_box[3] > parent_box[3] - margin_y + 1e-9):
        raise ValueError(f"Cannot expand subobject {owner['id']!r} without leaving its parent.")
    for sibling in summary.get("subobjects", []):
        if sibling.get("id") == owner.get("id") or str(sibling.get("parent_id")) != parent_id:
            continue
        box_value = sibling["bbox_norm"]
        if _boxes_overlap_xy(new_box, box_value,
                             LAYOUT_OBSTACLE_CLEARANCE_IN / float(summary["canvas_size_in"][0]),
                             LAYOUT_OBSTACLE_CLEARANCE_IN / float(summary["canvas_size_in"][1])):
            raise ValueError(
                f"Cannot expand subobject {owner['id']!r}: sibling {sibling['id']!r} blocks its frame."
            )
    for element in summary.get("elements", []):
        direct_child = (str(element.get("subobject_id", "")) == parent_id or
                        (str(element.get("object_id", "")) == parent_id and
                         not element.get("subobject_id")))
        if not direct_child:
            continue
        sibling_boxes = [element["frame_bbox_norm"],
                         *(port["bbox_norm"] for port in element.get("interfaces", []))]
        clearance_x = LAYOUT_OBSTACLE_CLEARANCE_IN / float(summary["canvas_size_in"][0])
        clearance_y = LAYOUT_OBSTACLE_CLEARANCE_IN / float(summary["canvas_size_in"][1])
        if any(_boxes_overlap_xy(new_box, box_value, clearance_x, clearance_y)
               for box_value in sibling_boxes):
            raise ValueError(
                f"Cannot expand subobject {owner['id']!r}: sibling element {element['id']!r} blocks its frame."
            )
    owner["bbox_norm"] = new_box
    return {
        "kind": "subobject_frame_expansion",
        "subobject_id": owner["id"],
        "delta_x_in": round((new_box[2] - old_box[2]) * float(summary["canvas_size_in"][0]), 5),
        "delta_y_in": round((new_box[3] - old_box[3]) * float(summary["canvas_size_in"][1]), 5),
        "new_bbox_norm": new_box,
    }


def _preexpand_interfaces_and_owner_frames(summary: dict[str, Any]) -> list[dict[str, Any]]:
    """Apply one-line port widths and contain their full tags before title layout."""
    page_width, page_height = map(float, summary["canvas_size_in"])
    corrections: list[dict[str, Any]] = []
    expanded_ports: set[str] = set()
    for element in summary.get("elements", []):
        for port in element.get("interfaces", []):
            box = port.get("bbox_norm")
            if not isinstance(box, list) or len(box) != 4:
                continue
            side = str(port.get("side", "right"))
            text = " ".join(str(port.get("text", "")).replace("\r", " ").replace("\n", " ").split())
            font_size = float(port.get("font_size_pt") or 4.2)
            required_span = (len(text) * font_size * 0.70 + 7.2) / 72.0
            old_box = list(box)
            if side in ("left", "right"):
                old_span = (box[2] - box[0]) * page_width
                delta_norm = max(0.0, required_span - old_span) / page_width
                if side == "left":
                    box[0] -= delta_norm
                else:
                    box[2] += delta_norm
            elif side in ("top", "bottom"):
                old_span = (box[3] - box[1]) * page_height
                delta_norm = max(0.0, required_span - old_span) / page_height
                if side == "bottom":
                    box[1] -= delta_norm
                else:
                    box[3] += delta_norm
            else:
                raise ValueError(f"Interface {port.get('id')!r} has invalid side {side!r}.")
            if delta_norm > 1e-9:
                expanded_ports.add(str(port.get("id", "")))
                corrections.append({
                    "kind": "interface_tag_expand_for_one_line",
                    "interface_id": port.get("id"),
                    "before_bbox_norm": old_box,
                    "after_bbox_norm": list(box),
                    "old_span_in": round(old_span, 5),
                    "new_span_in": round(required_span, 5),
                })

    for link in summary.get("links", []):
        if str(link.get("from", "")) in expanded_ports or str(link.get("to", "")) in expanded_ports:
            if link.pop("route_points_norm", None) is not None:
                corrections.append({"kind": "wire_route_rebuild_after_interface_growth",
                                    "wire_id": link.get("id"),
                                    "reason": "interface tag width changed"})

    blocks = {str(item["id"]): item
              for item in summary.get("objects", []) + summary.get("subobjects", [])}
    parent_of = {str(item["id"]): str(item.get("parent_id", ""))
                 for item in summary.get("subobjects", [])}
    parent_of.update({str(item["id"]): "" for item in summary.get("objects", [])})
    margin_x = 0.02 / page_width
    margin_y = 0.02 / page_height
    for element in summary.get("elements", []):
        boxes = [element[key] for key in ("frame_bbox_norm", "icon_bbox_norm", "label_bbox_norm")
                 if isinstance(element.get(key), list) and len(element[key]) == 4]
        boxes.extend(_summary_interface_bbox_norm(element, port)
                     for port in element.get("interfaces", [])
                     if isinstance(port.get("bbox_norm"), list) and len(port["bbox_norm"]) == 4)
        if not boxes:
            continue
        child_box = [min(box[0] for box in boxes) - margin_x,
                     min(box[1] for box in boxes) - margin_y,
                     max(box[2] for box in boxes) + margin_x,
                     max(box[3] for box in boxes) + margin_y]
        owner_id = str(element.get("subobject_id") or element.get("object_id") or "")
        seen: set[str] = set()
        while owner_id and owner_id not in seen:
            seen.add(owner_id)
            owner = blocks.get(owner_id)
            if owner is None:
                raise ValueError(f"Element {element['id']!r} refers to missing owner {owner_id!r}.")
            old_box = list(owner["bbox_norm"])
            new_box = [min(old_box[0], child_box[0]), min(old_box[1], child_box[1]),
                       max(old_box[2], child_box[2]), max(old_box[3], child_box[3])]
            growth_in = [max(0.0, old_box[0] - new_box[0]) * page_width,
                         max(0.0, old_box[1] - new_box[1]) * page_height,
                         max(0.0, new_box[2] - old_box[2]) * page_width,
                         max(0.0, new_box[3] - old_box[3]) * page_height]
            if max(growth_in, default=0.0) > 0.60 + 1e-8:
                raise ValueError(f"Owner frame {owner_id!r} needs more than 0.60 in of growth to contain "
                                 f"element {element['id']!r}; move the element or its interfaces in the summary.")
            if any(abs(a - b) > 1e-9 for a, b in zip(old_box, new_box)):
                owner["bbox_norm"] = new_box
                corrections.append({
                    "kind": "owner_frame_expand_for_interface_containment",
                    "owner_id": owner_id,
                    "element_id": element["id"],
                    "before_bbox_norm": old_box,
                    "after_bbox_norm": new_box,
                    "growth_in": [round(value, 5) for value in growth_in],
                })
            child_box = new_box
            owner_id = parent_of.get(owner_id, "")
    return corrections


def _top_aligned_owner_title_box(summary: dict[str, Any], owner: dict[str, Any],
                                 direct_groups: list[tuple[str, str]], moving_group_id: str,
                                 title_box: list[float], clearance_x: float,
                                 clearance_y: float, owner_margin_x: float,
                                 owner_margin_y: float, minimum_font_pt: float = 4.0,
                                 reserve_leader_approaches: bool = False
                                 ) -> list[float] | None:
    """Find a collision-free title placement in its owner's top header band."""
    owner_box = owner["bbox_norm"]
    page_width, page_height = map(float, summary["canvas_size_in"])
    target_y = owner_box[1] + owner_margin_y
    text = str(owner.get("title", ""))
    title_height = title_box[3] - title_box[1]
    title_width = title_box[2] - title_box[0]

    min_width = 0.25 / page_width
    min_chars_per_line = max(1, int(0.25 * 72.0 / (minimum_font_pt * 0.55)))
    min_lines = sum(max(1, math.ceil(len(line) / min_chars_per_line))
                    for line in text.splitlines() or [""])
    title_height = min(title_height,
                       (min_lines * minimum_font_pt * 1.2 / 72.0 + 0.035) / page_height)
    if target_y + title_height > owner_box[3] - owner_margin_y:
        return None
    left = owner_box[0] + owner_margin_x
    right = owner_box[2] - owner_margin_x
    if right - left < min_width:
        return None

    layout_clearance_x = LAYOUT_OBSTACLE_CLEARANCE_IN / page_width
    layout_clearance_y = LAYOUT_OBSTACLE_CLEARANCE_IN / page_height
    blockers: list[tuple[list[float], float, float]] = []
    for kind, group_id in direct_groups:
        if group_id == moving_group_id:
            continue
        _, _, boxes = _summary_group_members(summary, kind, group_id)
        blockers.extend((box_value, clearance_x + layout_clearance_x,
                         clearance_y + layout_clearance_y) for box_value in boxes)
    blockers.extend((annotation["bbox_norm"], layout_clearance_x, layout_clearance_y)
                    for annotation in summary.get("annotations", [])
                    if annotation.get("kind") == "text" and
                    isinstance(annotation.get("bbox_norm"), list))

    blocked_boxes: list[list[float]] = []
    for box_value, margin_x, margin_y in blockers:
        if (min(target_y + title_height, box_value[3]) - max(target_y, box_value[1]) <= -margin_y):
            continue
        blocked_left = max(left, box_value[0] - margin_x)
        blocked_right = min(right, box_value[2] + margin_x)
        if blocked_right > blocked_left:
            blocked_boxes.append([blocked_left, target_y, blocked_right, target_y + title_height])
    # Keep only obstacles projected into this header band and merge their x ranges.
    blocked_ranges = sorted((max(left, item[0]), min(right, item[2])) for item in blocked_boxes
                            if min(target_y + title_height, item[3]) - max(target_y, item[1]) > -clearance_y
                            and min(right, item[2]) > max(left, item[0]))
    merged: list[list[float]] = []
    for start, end in blocked_ranges:
        if merged and start <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    gaps: list[tuple[float, float]] = []
    cursor = left
    for start, end in merged:
        if start - cursor >= min_width:
            gaps.append((cursor, start))
        cursor = max(cursor, end)
    if right - cursor >= min_width:
        gaps.append((cursor, right))
    if not gaps:
        return None

    original_center = (title_box[0] + title_box[2]) / 2
    gap_left, gap_right = max(
        gaps,
        key=lambda gap: (gap[1] - gap[0], -abs((gap[0] + gap[1]) / 2 - original_center)),
    )
    width = min(title_width, gap_right - gap_left)
    center = min(max(original_center, gap_left + width / 2), gap_right - width / 2)
    title_left, title_right = center - width / 2, center + width / 2
    title_bottom_limit = owner_box[3] - owner_margin_y
    if reserve_leader_approaches:
        leader_targets = {str(item.get("target_text_id", ""))
                          for item in summary.get("annotations", [])
                          if item.get("kind") == "line" and item.get("target_text_id")}
        for annotation in summary.get("annotations", []):
            annotation_id = str(annotation.get("id", ""))
            text_box = annotation.get("bbox_norm")
            if (annotation.get("kind") != "text" or annotation_id not in leader_targets or
                    not isinstance(text_box, list) or
                    min(title_right, text_box[2]) - max(title_left, text_box[0]) <= -layout_clearance_x):
                continue
            leader = next(item for item in summary.get("annotations", [])
                          if item.get("kind") == "line" and
                          str(item.get("target_text_id", "")) == annotation_id)
            approach_in = max(0.12, float(leader.get("route_clearance_in", 0.04)) + 0.08) + 0.05
            title_bottom_limit = min(title_bottom_limit,
                                     text_box[1] - approach_in / page_height - owner_margin_y)
        title_height = min(title_height, title_bottom_limit - target_y)
    if title_height <= 0:
        return None
    # Verify that the editable title can still fit at the builder's minimum 4 pt size.
    chars_per_line = max(1, int(width * page_width * 72.0 / (4.0 * 0.55)))
    required_lines = sum(max(1, math.ceil(len(line) / chars_per_line))
                         for line in text.splitlines() or [""])
    minimum_height = required_lines * 4.0 * 1.2 / 72.0 + 0.035
    if title_height * page_height < minimum_height - 1e-6:
        return None
    title_height = min(title_height, minimum_height / page_height)
    return [title_left, target_y, title_right, target_y + title_height]


def _try_reposition_blocking_text_annotations(
        summary: dict[str, Any], owner_kind: str, owner: dict[str, Any],
        moved_boxes: list[list[float]], title_box: list[float], moved_subobjects: set[str],
        moved_elements: set[str], title_clearance_x: float, title_clearance_y: float,
        layout_margin_x: float, layout_margin_y: float) -> tuple[dict[str, Any], list[dict[str, Any]]] | None:
    """Shift blocking text labels sideways into clear space without changing their text."""
    blockers: list[dict[str, Any]] = []
    for annotation in summary.get("annotations", []):
        bbox = annotation.get("bbox_norm")
        if (annotation.get("kind") != "text" or str(annotation.get("id", "")).startswith("zone_") or
                not isinstance(bbox, list)):
            continue
        if (_boxes_overlap_xy(bbox, title_box, title_clearance_x, title_clearance_y) or
                any(_boxes_overlap_xy(bbox, moved_box, layout_margin_x, layout_margin_y)
                    for moved_box in moved_boxes)):
            blockers.append(annotation)
    if not blockers:
        return None

    if owner_kind == "subobject":
        parent_id = str(owner.get("parent_id", ""))
        parent = next((item for item in summary.get("objects", []) + summary.get("subobjects", [])
                       if str(item.get("id")) == parent_id), None)
        parent_box = parent.get("bbox_norm") if parent else None
        excluded_owners = _summary_ancestor_ids(summary, str(owner["id"])) | {str(owner["id"])}
    else:
        parent_box = owner.get("bbox_norm")
        excluded_owners = {str(owner["id"])}
    if not isinstance(parent_box, list):
        parent_box = [0.0, 0.0, 1.0, 1.0]

    trial = copy.deepcopy(summary)
    moved_ids = {str(item["id"]) for item in blockers}
    obstacles = _summary_obstacles(trial, moved_subobjects, moved_elements, excluded_owners)
    obstacles = [box_value for box_value in obstacles
                 if box_value not in [item.get("bbox_norm") for item in trial.get("annotations", [])
                                      if str(item.get("id")) in moved_ids]]
    obstacles.extend(moved_boxes)
    extra_margin_x = LAYOUT_OBSTACLE_CLEARANCE_IN / float(trial["canvas_size_in"][0])
    extra_margin_y = LAYOUT_OBSTACLE_CLEARANCE_IN / float(trial["canvas_size_in"][1])
    safe_margin_x = layout_margin_x + extra_margin_x
    safe_margin_y = layout_margin_y + extra_margin_y
    notes: list[dict[str, Any]] = []
    for annotation_id in sorted(moved_ids):
        annotation = next(item for item in trial.get("annotations", [])
                          if str(item.get("id")) == annotation_id)
        old_box = list(annotation["bbox_norm"])
        width = old_box[2] - old_box[0]
        text = str(annotation.get("text", ""))
        font_pt = float(annotation.get("font_size_pt", 4.0))
        minimum_width = max(0.35, len(text) * font_pt * 0.9 / 72.0 + 0.12) / float(
            trial["canvas_size_in"][0])
        left = parent_box[0] + layout_margin_x
        right = parent_box[2] - layout_margin_x
        if minimum_width > right - left:
            return None
        blocked_ranges: list[tuple[float, float]] = []
        for obstacle in obstacles:
            if min(old_box[3], obstacle[3]) - max(old_box[1], obstacle[1]) <= -safe_margin_y:
                continue
            start = max(left, obstacle[0] - safe_margin_x)
            end = min(right, obstacle[2] + safe_margin_x)
            if end > start:
                blocked_ranges.append((start, end))
        if min(old_box[3], title_box[3]) - max(old_box[1], title_box[1]) > -title_clearance_y:
            start = max(left, title_box[0] - title_clearance_x)
            end = min(right, title_box[2] + title_clearance_x)
            if end > start:
                blocked_ranges.append((start, end))
        blocked_ranges.sort()
        merged: list[list[float]] = []
        for start, end in blocked_ranges:
            if merged and start <= merged[-1][1]:
                merged[-1][1] = max(merged[-1][1], end)
            else:
                merged.append([start, end])
        gaps: list[tuple[float, float]] = []
        cursor = left
        for start, end in merged:
            if start - cursor >= minimum_width:
                gaps.append((cursor, start))
            cursor = max(cursor, end)
        if right - cursor >= minimum_width:
            gaps.append((cursor, right))
        if not gaps:
            return None
        old_center = (old_box[0] + old_box[2]) / 2
        gap_left, gap_right = min(
            gaps,
            key=lambda gap: (max(gap[0] - old_center + min(width, gap[1] - gap[0]) / 2,
                                 old_center - gap[1] + min(width, gap[1] - gap[0]) / 2, 0.0),
                             abs((gap[0] + gap[1]) / 2 - old_center)),
        )
        width = min(width, gap_right - gap_left)
        center = min(max(old_center, gap_left + width / 2), gap_right - width / 2)
        new_box = [center - width / 2, old_box[1], center + width / 2, old_box[3]]
        annotation["bbox_norm"] = new_box
        obstacles.append(new_box)
        notes.append({
            "kind": "text_annotation_reposition",
            "annotation_id": annotation_id,
            "text": annotation.get("text", ""),
            "before_bbox_norm": old_box,
            "after_bbox_norm": new_box,
            "reason": "clear a title and its auto-positioned child group",
        })
    return trial, notes


def _summary_obstacles(summary: dict[str, Any], moved_subobjects: set[str],
                       moved_elements: set[str], excluded_owner_ids: set[str]) -> list[list[float]]:
    result: list[list[float]] = []
    for item in summary.get("objects", []):
        if item.get("id") not in excluded_owner_ids:
            result.append(item["bbox_norm"])
    for item in summary.get("subobjects", []):
        if item.get("id") not in moved_subobjects and item.get("id") not in excluded_owner_ids:
            result.append(item["bbox_norm"])
    for item in summary.get("elements", []):
        if item.get("id") in moved_elements:
            continue
        result.append(item["frame_bbox_norm"])
        result.extend(port["bbox_norm"] for port in item.get("interfaces", []))
    for item in summary.get("annotations", []):
        if item.get("kind") == "text" and isinstance(item.get("bbox_norm"), list):
            result.append(item["bbox_norm"])
    return result


def _shift_owned_object(summary: dict[str, Any], object_id: str, dy_norm: float) -> dict[str, Any]:
    """Shift a downstream site with its children and invalidate affected wire routes."""
    obj = next(item for item in summary.get("objects", []) if item.get("id") == object_id)
    original_bbox = list(obj["bbox_norm"])
    descendants = _subobject_descendants(summary, object_id)
    element_ids = {item["id"] for item in summary.get("elements", [])
                   if item.get("object_id") == object_id or item.get("subobject_id") in descendants}
    interface_ids = {port["id"] for item in summary.get("elements", []) if item.get("id") in element_ids
                     for port in item.get("interfaces", [])}
    obj["bbox_norm"] = _translated_box(obj["bbox_norm"], 0.0, dy_norm)
    if isinstance(obj.get("title_bbox_norm"), list):
        obj["title_bbox_norm"] = _translated_box(obj["title_bbox_norm"], 0.0, dy_norm)
    _shift_summary_group(summary, descendants, element_ids, 0.0, dy_norm)

    moved_text_ids: set[str] = set()
    for annotation in summary.get("annotations", []):
        bbox = annotation.get("bbox_norm")
        if annotation.get("kind") == "text" and isinstance(bbox, list):
            center_x = (bbox[0] + bbox[2]) / 2
            center_y = (bbox[1] + bbox[3]) / 2
            if (original_bbox[0] <= center_x <= original_bbox[2] and
                    original_bbox[1] <= center_y <= original_bbox[3]):
                annotation["bbox_norm"] = _translated_box(bbox, 0.0, dy_norm)
                moved_text_ids.add(str(annotation["id"]))
    for annotation in summary.get("annotations", []):
        if annotation.get("kind") != "line":
            continue
        points = annotation.get("points_norm", [])
        related = annotation.get("target_text_id") in moved_text_ids
        lower_zone_line = str(annotation.get("id", "")).startswith("zone_spmes_lower")
        if related or lower_zone_line:
            annotation["points_norm"] = [[x, y + dy_norm] for x, y in points]

    for link in summary.get("links", []):
        if link.get("from") in interface_ids or link.get("to") in interface_ids:
            link.pop("route_points_norm", None)

    return {
        "kind": "downstream_object_group",
        "object_id": object_id,
        "delta_y_in": round(dy_norm * float(summary["canvas_size_in"][1]), 5),
        "moved_subobject_ids": sorted(descendants),
        "moved_element_ids": sorted(element_ids),
        "moved_annotation_ids": sorted(moved_text_ids),
        "affected_wire_routes_rebuilt": True,
    }


def _try_reflow_zone_boundary(summary: dict[str, Any], owner: dict[str, Any],
                              moving_boxes: list[list[float]], dy_norm: float,
                              moved_subobjects: set[str], moved_elements: set[str],
                              margin_x: float, margin_y: float) -> tuple[dict[str, Any], list[dict[str, Any]]] | None:
    """Move a zone label/line pair and its immediately downstream site as one layout repair."""
    moved_boxes = [_translated_box(box_value, 0.0, dy_norm) for box_value in moving_boxes]
    owner_id = str(owner["id"])
    owner_box = owner["bbox_norm"]
    blocked_labels: list[dict[str, Any]] = []
    for annotation in summary.get("annotations", []):
        bbox = annotation.get("bbox_norm")
        ident = str(annotation.get("id", ""))
        if (annotation.get("kind") != "text" or not ident.startswith("zone_") or
                not isinstance(bbox, list)):
            continue
        if any(min(a[2], bbox[2]) - max(a[0], bbox[0]) > -margin_x and
               min(a[3], bbox[3]) - max(a[1], bbox[1]) > -margin_y for a in moved_boxes):
            blocked_labels.append(annotation)
    if not blocked_labels:
        return None

    # Only move labels with a matching horizontal zone boundary. Other text stays fixed
    # and makes this candidate fail safely.
    label_centers = [(a["bbox_norm"][1] + a["bbox_norm"][3]) / 2 for a in blocked_labels]
    matching_lines: list[dict[str, Any]] = []
    for annotation in summary.get("annotations", []):
        if annotation.get("kind") != "line" or not str(annotation.get("id", "")).startswith("zone_"):
            continue
        points = annotation.get("points_norm", [])
        if len(points) < 2 or max(point[1] for point in points) - min(point[1] for point in points) > 0.01:
            continue
        center_y = sum(point[1] for point in points) / len(points)
        if any(abs(center_y - center) <= 0.04 for center in label_centers):
            matching_lines.append(annotation)
    if not matching_lines:
        return None

    page_height = float(summary["canvas_size_in"][1])
    delta = max(max(0.0, max(box[3] for box in moved_boxes) + margin_y - a["bbox_norm"][1])
                for a in blocked_labels)
    line_y_values = [sum(point[1] for point in a["points_norm"]) / len(a["points_norm"])
                     for a in matching_lines]
    delta = max(delta, max(owner_box[3] + margin_y - y for y in line_y_values))
    if delta <= 1e-9:
        return None

    trial = copy.deepcopy(summary)
    corrections: list[dict[str, Any]] = []
    shifted_labels: list[str] = []
    for annotation in trial.get("annotations", []):
        bbox = annotation.get("bbox_norm")
        ident = str(annotation.get("id", ""))
        if annotation.get("kind") == "text" and ident.startswith("zone_") and isinstance(bbox, list):
            center_y = (bbox[1] + bbox[3]) / 2
            if any(abs(center_y - center) <= 0.02 for center in label_centers):
                annotation["bbox_norm"] = _translated_box(bbox, 0.0, delta)
                shifted_labels.append(ident)
    shifted_lines: list[str] = []
    for annotation in trial.get("annotations", []):
        if annotation.get("kind") != "line" or not str(annotation.get("id", "")).startswith("zone_"):
            continue
        points = annotation.get("points_norm", [])
        if len(points) >= 2 and max(point[1] for point in points) - min(point[1] for point in points) <= 0.01:
            center_y = sum(point[1] for point in points) / len(points)
            if any(abs(center_y - center) <= 0.04 for center in label_centers):
                annotation["points_norm"] = [[x, y + delta] for x, y in points]
                shifted_lines.append(str(annotation["id"]))
    corrections.append({
        "kind": "zone_boundary_reflow",
        "owner_id": owner_id,
        "delta_y_in": round(delta * page_height, 5),
        "moved_annotation_ids": sorted(shifted_labels + shifted_lines),
    })

    # If the shifted boundary now touches a site immediately below it, move that whole
    # site group by the smallest amount that restores the owner's frame clearance.
    moved_downstream_ids: set[str] = set()
    for line in (item for item in trial.get("annotations", []) if item.get("id") in shifted_lines):
        points = line.get("points_norm", [])
        line_y = sum(point[1] for point in points) / len(points)
        line_left = min(point[0] for point in points)
        line_right = max(point[0] for point in points)
        for downstream in trial.get("objects", []):
            downstream_id = str(downstream["id"])
            if (downstream_id == owner_id or downstream_id in moved_downstream_ids or
                    downstream_id in _summary_ancestor_ids(trial, owner_id)):
                continue
            box_value = downstream["bbox_norm"]
            if (box_value[1] < owner_box[3] - margin_y or box_value[1] > line_y + margin_y or
                    min(line_right, box_value[2]) - max(line_left, box_value[0]) <= 0):
                continue
            shift_y = line_y + margin_y - box_value[1]
            if shift_y <= 1e-9:
                continue
            if max(b[3] for b in [box_value]) + shift_y > 1.0 + 1e-9:
                return None
            corrections.append(_shift_owned_object(trial, downstream_id, shift_y))
            moved_downstream_ids.add(downstream_id)
            # A label can run across several objects; process each downstream object once.
    # Validate that the planned zone reflow itself created a clear candidate path.
    obstacles = _summary_obstacles(trial, moved_subobjects, moved_elements,
                                   _summary_ancestor_ids(trial, owner_id) | {owner_id})
    if any(min(a[2], b[2]) - max(a[0], b[0]) > -margin_x and
           min(a[3], b[3]) - max(a[1], b[1]) > -margin_y
           for a in moved_boxes for b in obstacles):
        return None
    return trial, corrections


def repair_embedded_title_collisions(summary: dict[str, Any]) -> list[dict[str, Any]]:
    """Move a colliding child block as a rigid group away from its owner's title.

    The correction is deliberately local and preserves device order, frames, labels,
    icons, and interface positions relative to each other. Wire paths are regenerated
    by the Visio builder from the moved connection points.
    """
    corrections: list[dict[str, Any]] = _preexpand_interfaces_and_owner_frames(summary)
    page_width, page_height = map(float, summary["canvas_size_in"])
    clearance_x = EMBEDDED_TITLE_CLEARANCE_IN / page_width
    clearance_y = EMBEDDED_TITLE_CLEARANCE_IN / page_height
    owner_margin_x = EMBEDDED_TITLE_OWNER_MARGIN_IN / page_width
    owner_margin_y = EMBEDDED_TITLE_OWNER_MARGIN_IN / page_height
    step_x = 0.03 / page_width
    step_y = 0.03 / page_height
    max_dx = EMBEDDED_TITLE_MAX_SHIFT_IN / page_width
    max_dy = EMBEDDED_TITLE_MAX_SHIFT_IN / page_height
    owners: list[tuple[str, str]] = [("object", str(x["id"])) for x in summary.get("objects", [])]
    owners.extend(("subobject", str(x["id"])) for x in summary.get("subobjects", []))
    for owner_kind, owner_id in owners:
        owner_rows = summary.get("objects", []) if owner_kind == "object" else summary.get("subobjects", [])
        owner = next((item for item in owner_rows if str(item.get("id")) == owner_id), None)
        if owner is None:
            continue
        title_box = owner.get("title_bbox_norm")
        owner_box = owner.get("bbox_norm")
        if not isinstance(title_box, list) or not isinstance(owner_box, list):
            continue
        direct_groups: list[tuple[str, str]] = [
            ("subobject", str(item["id"])) for item in summary.get("subobjects", [])
            if item.get("parent_id") == owner_id
        ]
        direct_groups.extend(("element", str(item["id"])) for item in summary.get("elements", [])
                             if (item.get("subobject_id") == owner_id or
                                 (owner_kind == "object" and item.get("object_id") == owner_id and
                                  not item.get("subobject_id"))))
        for group_kind, group_id in direct_groups:
            group_rows = summary.get("subobjects", []) if group_kind == "subobject" else summary.get("elements", [])
            group = next((item for item in group_rows if str(item.get("id")) == group_id), None)
            if group is None:
                continue
            root_box = group.get("bbox_norm") if group_kind == "subobject" else group.get("frame_bbox_norm")
            if not isinstance(root_box, list) or not _boxes_overlap(title_box, root_box):
                continue
            moved_subobjects, moved_elements, moving_boxes = _summary_group_members(
                summary, group_kind, str(group["id"]))
            if not moving_boxes:
                continue
            working_summary = summary
            title_reposition: dict[str, Any] | None = None
            if owner_kind == "subobject" and group_kind == "element":
                target_top = owner_box[1] + owner_margin_y
                if title_box[1] > target_top + LAYOUT_OBSTACLE_CLEARANCE_IN / page_height:
                    title_only_candidate = _top_aligned_owner_title_box(
                        summary, owner, direct_groups, "", title_box,
                        clearance_x, clearance_y, owner_margin_x, owner_margin_y, 4.0)
                    if title_only_candidate and not any(
                            _boxes_overlap_xy(moving_box, title_only_candidate,
                                              clearance_x, clearance_y)
                            for moving_box in moving_boxes):
                        working_summary = copy.deepcopy(summary)
                        working_owner = next(item for item in working_summary["subobjects"]
                                             if str(item["id"]) == owner_id)
                        working_owner["title_bbox_norm"] = title_only_candidate
                        summary.clear()
                        summary.update(working_summary)
                        corrections.append({
                            "kind": "subobject_title_reposition",
                            "subobject_id": owner_id,
                            "before_bbox_norm": list(title_box),
                            "after_bbox_norm": title_only_candidate,
                            "reason": "move title to a clear position in the frame header",
                        })
                        continue
                    adjusted_title = _top_aligned_owner_title_box(
                        summary, owner, direct_groups, group_id, title_box,
                        clearance_x, clearance_y, owner_margin_x, owner_margin_y, 4.0)
                    if adjusted_title:
                        working_summary = copy.deepcopy(summary)
                        working_owner = next(item for item in working_summary["subobjects"]
                                             if str(item["id"]) == owner_id)
                        working_owner["title_bbox_norm"] = adjusted_title
                        title_reposition = {
                            "kind": "subobject_title_reposition",
                            "subobject_id": owner_id,
                            "before_bbox_norm": list(title_box),
                            "after_bbox_norm": adjusted_title,
                            "reason": "move title to a clear position in the frame header",
                        }
                        owner = working_owner
                        title_box = adjusted_title
                        if not any(_boxes_overlap_xy(moving_box, title_box,
                                                     clearance_x, clearance_y)
                                   for moving_box in moving_boxes):
                            summary.clear()
                            summary.update(working_summary)
                            corrections.append(title_reposition)
                            continue
            min_x = min(b[0] for b in moving_boxes)
            min_y = min(b[1] for b in moving_boxes)
            max_x = max(b[2] for b in moving_boxes)
            max_y = max(b[3] for b in moving_boxes)
            required = [
                ("down", 0.0, max(0.0, title_box[3] + clearance_y - root_box[1])),
                ("up", 0.0, min(0.0, title_box[1] - clearance_y - root_box[3])),
                ("right", max(0.0, title_box[2] + clearance_x - root_box[0]), 0.0),
                ("left", min(0.0, title_box[0] - clearance_x - root_box[2]), 0.0),
            ]
            directions: list[tuple[float, int, str, float, float, float]] = []
            for priority, (direction, dx, dy) in enumerate(required):
                if direction == "down":
                    dx = 0.0
                    dy = max(0.0, title_box[3] + clearance_y - root_box[1])
                    if owner_kind == "subobject" and group_kind == "element":
                        lower_limit = _subobject_downward_limit(
                            working_summary, owner, owner_margin_x, owner_margin_y)
                        allowed = min(max_dy, lower_limit - max_y)
                    else:
                        allowed = min(max_dy, owner_box[3] - owner_margin_y - max_y)
                elif direction == "up":
                    dx = 0.0
                    dy = min(0.0, title_box[1] - clearance_y - root_box[3])
                    allowed = min(max_dy, min_y - (owner_box[1] + owner_margin_y))
                elif direction == "right":
                    dx = max(0.0, title_box[2] + clearance_x - root_box[0])
                    dy = 0.0
                    allowed = min(max_dx, owner_box[2] - owner_margin_x - max_x)
                else:
                    dx = min(0.0, title_box[0] - clearance_x - root_box[2])
                    dy = 0.0
                    allowed = min(max_dx, min_x - (owner_box[0] + owner_margin_x))
                amount = abs(dx or dy)
                if amount <= 1e-9 or amount > allowed + 1e-9:
                    continue
                directions.append((amount, priority, direction, dx, dy, allowed))
            directions.sort(key=lambda row: (row[0], row[1]))
            ancestors = _summary_ancestor_ids(working_summary, owner_id) | {owner_id}
            obstacles = _summary_obstacles(working_summary, moved_subobjects, moved_elements, ancestors)
            chosen: tuple[str, float, float] | None = None
            chosen_trial: dict[str, Any] | None = None
            chosen_support: list[dict[str, Any]] = []
            title_only_repaired = False
            for amount, _, direction, dx, dy, allowed in directions:
                step = step_x if direction in {"left", "right"} else step_y
                candidate_amount = amount
                while candidate_amount <= allowed + 1e-9:
                    candidate_dx = math.copysign(candidate_amount, dx) if dx else 0.0
                    candidate_dy = math.copysign(candidate_amount, dy) if dy else 0.0
                    moved = [_translated_box(b, candidate_dx, candidate_dy) for b in moving_boxes]
                    collides = (any(_boxes_overlap_xy(a, b, owner_margin_x, owner_margin_y)
                                    for a in moved for b in obstacles) or
                                any(_boxes_overlap_xy(a, title_box, clearance_x, clearance_y)
                                    for a in moved))
                    if not collides:
                        chosen = (direction, candidate_dx, candidate_dy)
                        break
                    if direction == "down" and owner_kind == "object" and group_kind == "subobject":
                        zone_text_blocked = any(
                            annotation.get("kind") == "text" and
                            str(annotation.get("id", "")).startswith("zone_") and
                            isinstance(annotation.get("bbox_norm"), list) and
                            any(_boxes_overlap_xy(moved_box, annotation["bbox_norm"],
                                                  owner_margin_x, owner_margin_y)
                                for moved_box in moved)
                            for annotation in working_summary.get("annotations", []))
                        if zone_text_blocked:
                            adjusted_title = _top_aligned_owner_title_box(
                                working_summary, owner, direct_groups, "", title_box,
                                clearance_x, clearance_y, owner_margin_x, owner_margin_y,
                                reserve_leader_approaches=True)
                            if adjusted_title and not any(
                                    _boxes_overlap_xy(moving_box, adjusted_title,
                                                      clearance_x, clearance_y)
                                    for moving_box in moving_boxes):
                                owner["title_bbox_norm"] = adjusted_title
                                corrections.append({
                                    "kind": "object_title_reposition",
                                    "object_id": owner_id,
                                    "before_bbox_norm": list(title_box),
                                    "after_bbox_norm": adjusted_title,
                                    "reason": "use clear header space instead of moving a child across a zone boundary",
                                })
                                title_only_repaired = True
                                break
                    note_reflow = _try_reposition_blocking_text_annotations(
                        working_summary, owner_kind, owner, moved, title_box,
                        moved_subobjects, moved_elements, clearance_x, clearance_y,
                        owner_margin_x, owner_margin_y)
                    if note_reflow:
                        trial, note_fixes = note_reflow
                        trial_obstacles = _summary_obstacles(
                            trial, moved_subobjects, moved_elements, ancestors)
                        if (not any(_boxes_overlap_xy(a, b, owner_margin_x, owner_margin_y)
                                    for a in moved for b in trial_obstacles) and
                                not any(_boxes_overlap_xy(a, title_box, clearance_x, clearance_y)
                                        for a in moved)):
                            chosen = (direction, candidate_dx, candidate_dy)
                            chosen_trial = trial
                            chosen_support = note_fixes
                            break
                    if direction == "down":
                        reflow = _try_reflow_zone_boundary(
                            working_summary, owner, moving_boxes, candidate_dy,
                            moved_subobjects, moved_elements, owner_margin_x, owner_margin_y)
                        if reflow:
                            trial, support = reflow
                            trial_obstacles = _summary_obstacles(
                                trial, moved_subobjects, moved_elements, ancestors)
                            if (not any(_boxes_overlap_xy(a, b, owner_margin_x, owner_margin_y)
                                        for a in moved for b in trial_obstacles) and
                                    not any(_boxes_overlap_xy(a, title_box, clearance_x, clearance_y)
                                            for a in moved)):
                                chosen = (direction, candidate_dx, candidate_dy)
                                chosen_trial = trial
                                chosen_support = support
                                break
                    candidate_amount += step
                if chosen:
                    break
            if title_only_repaired:
                continue
            if not chosen:
                raise ValueError(
                    f"Cannot auto-clear title {owner_id!r} from child block {group['id']!r} "
                    f"within its owner and {EMBEDDED_TITLE_MAX_SHIFT_IN:.1f} in search radius."
                )
            if chosen_trial is not None:
                summary.clear()
                summary.update(chosen_trial)
                corrections.extend(chosen_support)
            elif working_summary is not summary:
                summary.clear()
                summary.update(working_summary)
            if title_reposition:
                corrections.append(title_reposition)
            if chosen_trial is not None or working_summary is not summary:
                owner_rows = summary.get("objects", []) if owner_kind == "object" else summary.get("subobjects", [])
                owner = next(item for item in owner_rows if str(item.get("id")) == owner_id)
                group_rows = summary.get("subobjects", []) if group_kind == "subobject" else summary.get("elements", [])
                group = next(item for item in group_rows if str(item.get("id")) == group_id)
                root_box = group.get("bbox_norm") if group_kind == "subobject" else group.get("frame_bbox_norm")
            direction, dx_norm, dy_norm = chosen
            before = list(root_box)
            _shift_summary_group(summary, moved_subobjects, moved_elements, dx_norm, dy_norm)
            after = group.get("bbox_norm") if group_kind == "subobject" else group.get("frame_bbox_norm")
            if owner_kind == "subobject" and group_kind == "element":
                owner = next(item for item in summary["subobjects"] if str(item["id"]) == owner_id)
                _, _, shifted_boxes = _summary_group_members(summary, group_kind, group_id)
                expansion = _expand_subobject_for_group(
                    summary, owner, shifted_boxes, owner_margin_x, owner_margin_y)
                if expansion:
                    corrections.append(expansion)
            corrections.append({
                "owner_id": owner_id,
                "owner_kind": owner_kind,
                "title_text": owner.get("title", ""),
                "moved_group_id": group["id"],
                "moved_group_kind": group_kind,
                "direction": direction,
                "delta_x_in": round(dx_norm * page_width, 5),
                "delta_y_in": round(dy_norm * page_height, 5),
                "from_bbox_norm": before,
                "to_bbox_norm": list(after),
                "moved_subobject_ids": sorted(moved_subobjects),
                "moved_element_ids": sorted(moved_elements),
                "wire_paths_rebuilt": True,
            })
    return corrections


def validate_json_schema(summary: dict[str, Any]) -> None:
    try:
        import jsonschema
    except ImportError as exc:
        raise RuntimeError("The selected Visio Python environment must provide jsonschema") from exc
    schema_path = HERE / "scheme_summary.schema.json"
    schema = json.loads(schema_path.read_text(encoding="utf-8"))
    errors = sorted(jsonschema.Draft202012Validator(schema).iter_errors(summary),
                    key=lambda error: list(map(str, error.absolute_path)))
    if errors:
        details = [f"{'.'.join(map(str, error.absolute_path)) or '<root>'}: {error.message}" for error in errors]
        raise ValueError("Summary does not match scheme_summary.schema.json:\n- " + "\n- ".join(details))


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def validate_source_review_status(source: dict[str, Any], *, allow_pending: bool = False) -> str:
    status = str(source.get("review_status", "pending")).strip().casefold()
    accepted = {"manual_checked", "synthetic_fixture"} | ({"pending"} if allow_pending else set())
    require(status in accepted,
            "source.review_status must be 'manual_checked' after verifying every source object, label, interface, and wire against the PDF; use 'pending' only with --allow-unreviewed for draft builds, and 'synthetic_fixture' only for generated tests")
    return status


def source_review_item_ids(summary: dict[str, Any]) -> list[str]:
    """Return every independently reviewable source entity in a page summary."""
    item_ids: list[str] = []
    for group in ("objects", "subobjects", "elements", "links", "annotations"):
        for item in summary.get(group, []):
            if isinstance(item, dict) and item.get("id") is not None:
                item_ids.append(str(item["id"]).strip())
    for element in summary.get("elements", []):
        if isinstance(element, dict):
            for interface in element.get("interfaces", []):
                if isinstance(interface, dict) and interface.get("id") is not None:
                    item_ids.append(str(interface["id"]).strip())
    return sorted(item_ids)


def validate_source_review_inventory(source: dict[str, Any], summary: dict[str, Any],
                                     status: str | None = None, *,
                                     allow_pending: bool = False) -> list[str]:
    """Require a manual review receipt for each page entity before accepting a real source."""
    status = status or validate_source_review_status(source, allow_pending=allow_pending)
    if status == "synthetic_fixture":
        return []
    expected = source_review_item_ids(summary)
    reviewed = source.get("reviewed_ids")
    if status == "pending" and reviewed is None:
        return []
    require(isinstance(reviewed, list),
            "source.reviewed_ids must enumerate reviewed object, subobject, element, interface, link, and annotation IDs")
    normalized = [str(value).strip() for value in reviewed]
    require(all(normalized), "source.reviewed_ids cannot contain empty IDs")
    require(len(normalized) == len(set(normalized)), "source.reviewed_ids contains duplicate IDs")
    expected_set, reviewed_set = set(expected), set(normalized)
    extra = sorted(reviewed_set - expected_set)
    missing = sorted(expected_set - reviewed_set) if status == "manual_checked" else []
    if missing or extra:
        details = []
        if missing:
            details.append(f"missing {len(missing)}: {', '.join(missing[:8])}")
        if extra:
            details.append(f"unexpected {len(extra)}: {', '.join(extra[:8])}")
        requirement = "exactly match all page summary IDs" if status == "manual_checked" else "contain only IDs from the page summary"
        require(False, "source.reviewed_ids must " + requirement + " (" + "; ".join(details) + ")")
    return expected if status == "manual_checked" else sorted(reviewed_set)


def box(value: Any, name: str) -> list[float]:
    require(isinstance(value, list) and len(value) == 4, f"{name}: expected [left, top, right, bottom]")
    values = [float(v) for v in value]
    l, t, r, b = values
    require(all(math.isfinite(v) and 0 <= v <= 1 for v in values), f"{name}: coordinates must be finite and in 0..1")
    require(l < r and t < b, f"{name}: rectangle has zero/negative size")
    return values


def point(value: Any, name: str) -> list[float]:
    require(isinstance(value, list) and len(value) == 2, f"{name}: expected [x, y]")
    values = [float(v) for v in value]
    require(all(math.isfinite(v) and 0 <= v <= 1 for v in values), f"{name}: coordinates must be finite and in 0..1")
    return values


def to_page_box(value: Any, name: str, width: float, height: float) -> list[float]:
    left, top, right, bottom = box(value, name)
    return [left * width, (1 - bottom) * height, right * width, (1 - top) * height]


def to_page_point(value: Any, name: str, width: float, height: float) -> list[float]:
    x, y = point(value, name)
    return [x * width, (1 - y) * height]


def validate(summary: dict[str, Any], *, allow_pending: bool = False) -> tuple[Path, Path, Path, float, float]:
    require(summary.get("format_version") == 1, "format_version must equal 1")
    for key in ("source", "template_vsdx", "output_vsdx", "page_name", "canvas_size_in", "objects", "subobjects", "elements", "links", "annotations"):
        require(key in summary, f"Missing summary field: {key}")
    src = summary["source"]
    require(isinstance(src, dict), "source must be an object")
    source_review_status = validate_source_review_status(src, allow_pending=allow_pending)
    pdf = Path(str(src.get("pdf", ""))).expanduser().resolve(strict=True)
    template = Path(str(summary["template_vsdx"])).expanduser().resolve(strict=True)
    output = Path(str(summary["output_vsdx"])).expanduser().resolve()
    require(pdf.suffix.lower() == ".pdf", "source.pdf must name a PDF")
    require(template.suffix.lower() == ".vsdx", "template_vsdx must name a VSDX")
    require(output.suffix.lower() == ".vsdx", "output_vsdx must name a VSDX")
    require(not output.exists(), f"Refusing to overwrite existing VSDX: {output}")
    require(output != template and output != pdf, "Output must be a new file separate from both inputs")
    for label, path in (("source PDF", pdf), ("template VSDX", template), ("output VSDX", output)):
        require(path == ALLOWED_ROOT or ALLOWED_ROOT in path.parents,
                f"{label} must remain in the local workspace {ALLOWED_ROOT}")
    require(isinstance(src.get("page"), int) and src["page"] > 0, "source.page must be a positive integer")
    size = src.get("page_size_pt")
    require(isinstance(size, list) and len(size) == 2, "source.page_size_pt must be [width, height]")
    page_w_pt, page_h_pt = float(size[0]), float(size[1])
    require(page_w_pt > 0 and page_h_pt > 0, "PDF page dimensions must be positive")
    canvas = summary.get("canvas_size_in")
    require(isinstance(canvas, list) and len(canvas) == 2, "canvas_size_in must be [width, height] in inches")
    page_w, page_h = float(canvas[0]), float(canvas[1])
    require(page_w > 0 and page_h > 0, "canvas_size_in dimensions must be positive")
    if src.get("sha256"):
        actual = sha256_file(pdf)
        require(actual.lower() == str(src["sha256"]).lower(), f"Source PDF SHA-256 mismatch: expected {src['sha256']}, got {actual}")
    for key in ("objects", "subobjects", "elements", "links", "annotations"):
        require(isinstance(summary[key], list), f"{key} must be an array")
    require(summary["elements"], "At least one physical network element is required")
    validate_source_review_inventory(src, summary, source_review_status, allow_pending=allow_pending)

    ids: set[str] = set()
    interface_ids: set[str] = set()
    for group in ("objects", "subobjects", "elements", "links", "annotations"):
        for item in summary[group]:
            require(isinstance(item, dict), f"Every entry in {group} must be an object")
            ident = str(item.get("id", "")).strip()
            require(ident and ident not in ids, f"Missing or duplicate scene id: {ident!r}")
            ids.add(ident)
    object_ids = {str(item["id"]) for item in summary["objects"]}
    sub_ids = {str(item["id"]) for item in summary["subobjects"]}
    element_ids = {str(item["id"]) for item in summary["elements"]}
    for item in summary["objects"]:
        box(item.get("bbox_norm"), f"object {item['id']} bbox_norm")
        require(isinstance(item.get("title"), str), f"object {item['id']} needs a title")
        if item.get("title_bbox_norm"):
            box(item["title_bbox_norm"], f"object {item['id']} title_bbox_norm")
    for item in summary["subobjects"]:
        box(item.get("bbox_norm"), f"subobject {item['id']} bbox_norm")
        require(str(item.get("parent_id")) in object_ids | sub_ids, f"Subobject {item['id']} has unknown parent {item.get('parent_id')}")
        if item.get("title_bbox_norm"):
            box(item["title_bbox_norm"], f"subobject {item['id']} title_bbox_norm")
    for item in summary["elements"]:
        require(bool(item.get("label")), f"Element {item['id']} must keep its source label")
        require(bool(item.get("master_name")) ^ bool(item.get("symbol_type")), f"Element {item['id']} needs exactly one of master_name or symbol_type")
        owner = item.get("subobject_id") or item.get("object_id")
        require(not owner or str(owner) in (sub_ids if item.get("subobject_id") else object_ids), f"Element {item['id']} has an unknown owner")
        require((bool(owner) and not item.get("standalone", False)) or
                (not owner and item.get("standalone") is True),
                f"Element {item['id']} must name an object/subobject or set standalone=true")
        for key in ("frame_bbox_norm", "icon_bbox_norm", "label_bbox_norm"):
            box(item.get(key), f"element {item['id']} {key}")
        for interface in item.get("interfaces", []):
            iid = str(interface.get("id", ""))
            require(iid and iid not in ids and iid not in interface_ids, f"Missing or duplicate interface id {iid!r}")
            interface_ids.add(iid)
            require(interface.get("side") in ("left", "right", "top", "bottom"), f"Interface {iid} has invalid side")
            require(bool(interface.get("text")), f"Interface {iid} has empty text; use x/x if illegible")
            box(interface.get("bbox_norm"), f"interface {iid} bbox_norm")
    for item in summary["links"]:
        require(str(item.get("from")) in interface_ids and str(item.get("to")) in interface_ids, f"Link {item['id']} references an unknown interface")
        require(item["from"] != item["to"], f"Link {item['id']} connects an interface to itself")
        if item.get("route_points_norm"):
            for i, p in enumerate(item["route_points_norm"]):
                point(p, f"link {item['id']} route point {i}")
    for item in summary["annotations"]:
        kind = item.get("kind")
        require(kind in ("text", "line", "rectangle", "table"), f"Annotation {item['id']} has unsupported kind")
        if kind == "line":
            require(len(item.get("points_norm", [])) >= 2, f"Line annotation {item['id']} needs at least two points")
        else:
            box(item.get("bbox_norm"), f"annotation {item['id']} bbox_norm")
        if item.get("target_text_id"):
            require(str(item["target_text_id"]) in {str(a["id"]) for a in summary["annotations"]}, f"Annotation {item['id']} has unknown target text")
    return pdf, template, output, page_w, page_h


def compile_payload(summary: dict[str, Any], pdf: Path, template: Path, output: Path,
                    page_w: float, page_h: float) -> dict[str, Any]:
    objects: list[dict[str, Any]] = []
    for item in summary["objects"]:
        row = {"scene_id": item["id"], "title": item["title"],
               "bbox_page_in": to_page_box(item["bbox_norm"], item["id"], page_w, page_h),
               "line_rgb": item.get("line_rgb", [70, 70, 70]),
               "fill_rgb": item.get("fill_rgb", DEFAULT_OBJECT_FILL),
               "line_width_pt": item.get("line_width_pt", 1.0)}
        if item.get("title_bbox_norm"):
            row["title_bbox_page_in"] = to_page_box(item["title_bbox_norm"], item["id"] + " title", page_w, page_h)
        objects.append(row)
    subobjects: list[dict[str, Any]] = []
    for item in summary["subobjects"]:
        row = {"scene_id": item["id"], "parent_id": item["parent_id"], "title": item["title"],
               "bbox_page_in": to_page_box(item["bbox_norm"], item["id"], page_w, page_h),
               "line_rgb": item.get("line_rgb", [65, 65, 65]), "line_pattern": item.get("line_pattern", 2),
               "line_width_pt": item.get("line_width_pt", 1.0)}
        if item.get("title_bbox_norm"):
            row["title_bbox_page_in"] = to_page_box(item["title_bbox_norm"], item["id"] + " title", page_w, page_h)
        subobjects.append(row)
    elements: list[dict[str, Any]] = []
    interface_owners: dict[str, dict[str, Any]] = {}
    for item in summary["elements"]:
        frame = to_page_box(item["frame_bbox_norm"], item["id"] + " frame", page_w, page_h)
        entry: dict[str, Any] = {"scene_id": item["id"], "label": item["label"],
            "element_frame_bbox_page_in": frame,
            "icon_bbox_page_in": to_page_box(item["icon_bbox_norm"], item["id"] + " icon", page_w, page_h),
            "label_bbox_page_in": to_page_box(item["label_bbox_norm"], item["id"] + " label", page_w, page_h),
            "label_font_size_pt": item.get("font_size_pt", 5.0),
            "frame_line_rgb": item.get("frame_rgb", DEFAULT_NETWORK_GREEN)}
        if item.get("master_name"):
            entry["master_name"] = item["master_name"]
        else:
            entry["symbol_type"] = item["symbol_type"]
            entry["icon_line_rgb"] = item.get("icon_line_rgb", [35, 55, 70])
        if item.get("object_id"):
            entry["object_id"] = item["object_id"]
        if item.get("subobject_id"):
            entry["subobject_id"] = item["subobject_id"]
        if item.get("standalone") is True:
            entry["standalone"] = True
        ports = []
        for port in item.get("interfaces", []):
            side = port["side"]
            pbox = to_page_box(port["bbox_norm"], port["id"], page_w, page_h)
            x1, y1, x2, y2 = pbox
            if side in ("left", "right"):
                span, thickness = x2 - x1, y2 - y1
                offset = (y1 + y2 - frame[1] - frame[3]) / 2
            else:
                span, thickness = y2 - y1, x2 - x1
                offset = (x1 + x2 - frame[0] - frame[2]) / 2
            p = {"scene_id": port["id"], "side": side, "text": " ".join(port["text"].split()),
                 "offset_in": offset, "width_in": span, "height_in": thickness,
                 "font_size_pt": port.get("font_size_pt", 4.2), "line_rgb": port.get("line_rgb", [51, 51, 51])}
            ports.append(p)
            interface_owners[port["id"]] = {"element_id": item["id"], "side": side}
        entry["interfaces"] = ports
        elements.append(entry)
    links: list[dict[str, Any]] = []
    for item in summary["links"]:
        row = {"scene_id": item["id"], "source_interface_id": item["from"], "target_interface_id": item["to"],
               "line_rgb": item.get("line_rgb", [217, 75, 75]),
               "route_clearance_in": item.get("route_clearance_in", 0.08)}
        if item.get("wire_master_name"):
            row["wire_master_name"] = item["wire_master_name"]
        if item.get("route_points_norm"):
            row["route_points_page_in"] = [to_page_point(p, item["id"], page_w, page_h) for p in item["route_points_norm"]]
        links.append(row)
    annotations: list[dict[str, Any]] = []
    for item in summary["annotations"]:
        row = {k: v for k, v in item.items() if k in ("text", "font_size_pt", "bold", "align", "valign", "line_rgb", "fill_rgb", "line_width_pt", "fill_opacity", "dash", "begin_arrow", "end_arrow", "avoid_frames", "flexible_end", "route_clearance_in", "target_text_id", "source_element_id", "source_interface_id", "source_interface_side", "allowed_obstacle_ids", "cells", "header_row", "text_align")}
        row["scene_id"] = item["id"]
        row["kind"] = item["kind"]
        if item["kind"] == "line":
            row["points_page_in"] = [to_page_point(p, item["id"], page_w, page_h) for p in item["points_norm"]]
        else:
            row["bbox_page_in"] = to_page_box(item["bbox_norm"], item["id"], page_w, page_h)
        if item.get("column_widths_ratio"):
            width = row["bbox_page_in"][2] - row["bbox_page_in"][0]
            row["column_widths_in"] = [float(v) * width for v in item["column_widths_ratio"]]
        if item.get("row_heights_ratio"):
            height = row["bbox_page_in"][3] - row["bbox_page_in"][1]
            row["row_heights_in"] = [float(v) * height for v in item["row_heights_ratio"]]
        annotations.append(row)
    return {"input_vsdx": str(template), "output_vsdx": str(output), "page_name": summary["page_name"],
            "source_pdf": str(pdf), "source_page": summary["source"]["page"], "local_ai_used": False,
            "objects": objects, "subobjects": subobjects, "elements": elements,
            "links": links, "annotations": annotations}


def run(command: list[str], *, timeout: int, label: str) -> subprocess.CompletedProcess[str]:
    started = time.monotonic()
    proc = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
    log = {"label": label, "command": command, "exit_code": proc.returncode,
           "elapsed_seconds": round(time.monotonic() - started, 2),
           "stdout": proc.stdout, "stderr": proc.stderr}
    print(json.dumps({k: log[k] for k in ("label", "exit_code", "elapsed_seconds")}, ensure_ascii=False))
    return proc


def main() -> int:
    parser = argparse.ArgumentParser(description="Build one editable Visio sheet from a manually inspected PDF summary.")
    parser.add_argument("summary", type=Path)
    parser.add_argument("--python", type=Path, default=DEFAULT_PYTHON)
    parser.add_argument("--build-timeout", type=int, default=1800)
    parser.add_argument("--skip-render", action="store_true", help="Build and run structural QA without PNG rendering")
    parser.add_argument("--all-pages-qa", action="store_true", help="Audit the entire template; default checks only the page described by this summary")
    parser.add_argument("--allow-unreviewed", action="store_true",
                        help="Build a draft from a pending source summary without marking source content as verified")
    args = parser.parse_args()
    summary_path = args.summary.expanduser().resolve(strict=True)
    raw_summary = read_json(summary_path)
    summary, text_normalizations = normalize_summary_text(raw_summary)
    validate_json_schema(summary)
    validate(summary, allow_pending=args.allow_unreviewed)
    layout_corrections = repair_embedded_title_collisions(summary)
    validate_json_schema(summary)
    pdf, template, output, page_w, page_h = validate(summary, allow_pending=args.allow_unreviewed)
    source_review_status = str(summary["source"]["review_status"]).strip().casefold()
    source_reviewed_ids = (list(summary["source"].get("reviewed_ids", []))
                           if source_review_status in {"manual_checked", "pending"} else [])
    source_item_ids = source_review_item_ids(summary)
    python_exe = args.python.resolve(strict=True) if args.python.exists() else Path(sys.executable).resolve()
    run_dir = output.parent / (output.stem + "_qa")
    run_dir.mkdir(parents=True, exist_ok=True)
    cleaned_template = run_dir / "clean_target_page.vsdx"
    template_cleanup = prepare_clean_vsdx(template, cleaned_template, [summary["page_name"]])
    payload_path = run_dir / "builder_payload.json"
    report_path = run_dir / "pipeline_report.json"
    normalized_summary_path = run_dir / "normalized_summary.json"
    normalized_summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    payload = compile_payload(summary, pdf, cleaned_template, output, page_w, page_h)
    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    report: dict[str, Any] = {"summary": str(summary_path), "source_pdf": str(pdf), "source_sha256": sha256_file(pdf),
        "source_page": summary["source"]["page"], "template_vsdx": str(template),
        "cleaned_template_vsdx": str(cleaned_template), "template_cleanup": template_cleanup, "output_vsdx": str(output),
        "canvas_size_in": [page_w, page_h], "source_page_size_pt": summary["source"]["page_size_pt"],
        "local_ai_used": False, "source_review_status": source_review_status,
        "source_item_count": len(source_item_ids), "source_reviewed_item_count": len(source_reviewed_ids),
        "source_reviewed_ids": source_reviewed_ids,
        "payload": str(payload_path),
        "normalized_summary": str(normalized_summary_path),
        "text_normalizations": text_normalizations,
        "layout_corrections": layout_corrections,
        "qa_scope": "all_pages" if args.all_pages_qa else summary["page_name"],
        "steps": {}}
    build = run([str(python_exe), str(RUNNER), str(payload_path)], timeout=args.build_timeout, label="Visio MCP build")
    report["steps"]["build"] = {"exit_code": build.returncode, "stdout": build.stdout, "stderr": build.stderr}
    if build.returncode != 0 or not output.is_file():
        report["status"] = "build_failed"
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"Build failed; report: {report_path}", file=sys.stderr)
        return 3
    try:
        report["steps"]["build"]["mcp_result"] = json.loads(build.stdout)
    except json.JSONDecodeError:
        pass
    preview_dir = run_dir / "previews"
    if not args.skip_render:
        render_input = run_dir / "render_input"
        render_input.mkdir(exist_ok=True)
        shutil.copy2(output, render_input / output.name)
        rendered = run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(RENDER),
                        "-InputDirectory", str(render_input), "-OutputDirectory", str(preview_dir), "-Overwrite"],
                       timeout=300, label="Visio PNG render")
        report["steps"]["render"] = {"exit_code": rendered.returncode, "stdout": rendered.stdout, "stderr": rendered.stderr}
    inventory_path = run_dir / "inventory.json"
    inventory = {output.name: {"source_review_status": source_review_status, "pages": {summary["page_name"]: {
        "source_item_count": len(source_item_ids), "source_reviewed_item_count": len(source_reviewed_ids),
        "source_reviewed_ids": source_reviewed_ids,
        "device_count": len(summary["elements"]), "devices": [str(x["label"]) for x in summary["elements"]]}}}}
    inventory_path.write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    qa_dir = run_dir / "structural_qa"
    qa_args = [str(python_exe), str(QA), "--input", str(output), "--output", str(qa_dir),
               "--sources", str(pdf.parent), "--inventory", str(inventory_path)]
    if not args.all_pages_qa:
        qa_args.extend(["--page", str(summary["page_name"])])
    if preview_dir.is_dir() and any(preview_dir.glob("*.png")):
        qa_args.extend(["--previews", str(preview_dir)])
    qa = run(qa_args, timeout=300, label="Structural QA")
    report["steps"]["qa"] = {"exit_code": qa.returncode, "stdout": qa.stdout, "stderr": qa.stderr,
                               "report_json": str(qa_dir / "qa_report.json"), "report_markdown": str(qa_dir / "qa_report.md")}
    if (qa_dir / "qa_report.json").is_file():
        report["steps"]["qa"]["summary"] = json.loads((qa_dir / "qa_report.json").read_text(encoding="utf-8"))
    qa_summary = report["steps"]["qa"].get("summary", {})
    errors = int((qa_summary.get("severity_counts") or {}).get("error", 0))
    warnings = int((qa_summary.get("severity_counts") or {}).get("warning", 0))
    if errors:
        report["status"] = "built_with_qa_errors"
    elif warnings:
        report["status"] = "page_built_with_qa_warnings" if not args.all_pages_qa else "built_with_qa_warnings"
    elif source_review_status == "pending":
        report["status"] = "page_built_pending_source_review"
    else:
        report["status"] = "page_complete_template_pages_pending" if not args.all_pages_qa else "complete"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Pipeline status: {report['status']}; report: {report_path}")
    return 0 if qa.returncode == 0 else 4


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"Pipeline error: {type(exc).__name__}: {exc}", file=sys.stderr)
        raise SystemExit(2)
