"""Convert an existing local builder payload to the normalized summary format.

This is a migration/round-trip helper for existing work. It does not inspect a
PDF or claim that payload content was manually checked against its source.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
from typing import Any


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("payload", type=Path)
    parser.add_argument("--source-pdf", type=Path, required=True)
    parser.add_argument("--source-size-pt", type=float, nargs=2, required=True, metavar=("WIDTH", "HEIGHT"))
    parser.add_argument("--output-vsdx", type=Path, required=True)
    parser.add_argument("--summary-output", type=Path, required=True)
    args = parser.parse_args()
    payload = json.loads(args.payload.read_text(encoding="utf-8-sig"))
    source = args.source_pdf.resolve(strict=True)
    out_vsdx = args.output_vsdx.resolve()
    all_boxes: list[list[float]] = []
    all_points: list[list[float]] = []

    def add_box(value: Any) -> None:
        if isinstance(value, (list, tuple)) and len(value) == 4:
            all_boxes.append([float(v) for v in value])

    for item in [*payload.get("objects", []), *payload.get("subobjects", [])]:
        add_box(item.get("bbox_page_in"))
        add_box(item.get("title_bbox_page_in"))
    for item in payload.get("elements", []):
        for key in ("element_frame_bbox_page_in", "icon_bbox_page_in", "label_bbox_page_in"):
            add_box(item.get(key))
        left, bottom, right, top = [float(v) for v in item["element_frame_bbox_page_in"]]
        for port in item.get("interfaces", []):
            side, span = port.get("side", "right"), float(port.get("width_in", 0))
            thick, offset = float(port.get("height_in", 0)), float(port.get("offset_in", 0))
            if side == "left":
                cx, cy = left - span / 2, (bottom + top) / 2 + offset
                add_box([cx - span / 2, cy - thick / 2, cx + span / 2, cy + thick / 2])
            elif side == "right":
                cx, cy = right + span / 2, (bottom + top) / 2 + offset
                add_box([cx - span / 2, cy - thick / 2, cx + span / 2, cy + thick / 2])
            elif side == "top":
                cx, cy = (left + right) / 2 + offset, top + span / 2
                add_box([cx - thick / 2, cy - span / 2, cx + thick / 2, cy + span / 2])
            else:
                cx, cy = (left + right) / 2 + offset, bottom - span / 2
                add_box([cx - thick / 2, cy - span / 2, cx + thick / 2, cy + span / 2])
    for item in payload.get("annotations", []):
        add_box(item.get("bbox_page_in"))
        for p in item.get("points_page_in", []):
            if len(p) == 2:
                all_points.append([float(p[0]), float(p[1])])
    for item in payload.get("links", []):
        for p in item.get("route_points_page_in", []):
            if len(p) == 2:
                all_points.append([float(p[0]), float(p[1])])
    if not all_boxes and not all_points:
        raise ValueError("Payload contains no geometry to convert")
    xs = [p[0] for b in all_boxes for p in ((b[0], b[1]), (b[2], b[3]))] + [p[0] for p in all_points]
    ys = [p[1] for b in all_boxes for p in ((b[0], b[1]), (b[2], b[3]))] + [p[1] for p in all_points]
    min_x, max_x, min_y, max_y = min(xs), max(xs), min(ys), max(ys)
    width, height = max_x - min_x, max_y - min_y
    if width <= 0 or height <= 0:
        raise ValueError("Payload has degenerate page bounds")

    def norm_box(b: list[float]) -> list[float]:
        l, btm, r, top = map(float, b)
        return [(l - min_x) / width, 1 - (top - min_y) / height,
                (r - min_x) / width, 1 - (btm - min_y) / height]

    def norm_point(p: list[float]) -> list[float]:
        return [(float(p[0]) - min_x) / width, 1 - (float(p[1]) - min_y) / height]

    summary: dict[str, Any] = {"format_version": 1,
        "source": {"pdf": str(source), "page": int(payload.get("source_page", 1)),
                   "page_size_pt": args.source_size_pt,
                   "sha256": hashlib.sha256(source.read_bytes()).hexdigest(),
                   "notes": "Imported from a previous builder payload for pipeline round-trip only; verify every item against the PDF."},
        "template_vsdx": str(Path(payload["input_vsdx"]).resolve(strict=True)),
        "output_vsdx": str(out_vsdx), "page_name": str(payload["page_name"]),
        "canvas_size_in": [width, height], "objects": [], "subobjects": [],
        "elements": [], "links": [], "annotations": []}
    for item in payload.get("objects", []):
        row = {"id": item["scene_id"], "title": item.get("title", ""),
               "bbox_norm": norm_box(item["bbox_page_in"])}
        if item.get("title_bbox_page_in"):
            row["title_bbox_norm"] = norm_box(item["title_bbox_page_in"])
        for key in ("line_rgb", "fill_rgb", "line_width_pt"):
            if key in item:
                row[key] = item[key]
        summary["objects"].append(row)
    for item in payload.get("subobjects", []):
        row = {"id": item["scene_id"], "parent_id": item["parent_id"], "title": item.get("title", ""),
               "bbox_norm": norm_box(item["bbox_page_in"])}
        if item.get("title_bbox_page_in"):
            row["title_bbox_norm"] = norm_box(item["title_bbox_page_in"])
        for key in ("line_rgb", "line_width_pt", "line_pattern"):
            if key in item:
                row[key] = item[key]
        summary["subobjects"].append(row)
    for item in payload.get("elements", []):
        row = {"id": item["scene_id"], "label": item["label"],
               "frame_bbox_norm": norm_box(item["element_frame_bbox_page_in"]),
               "icon_bbox_norm": norm_box(item["icon_bbox_page_in"]),
               "label_bbox_norm": norm_box(item["label_bbox_page_in"]), "interfaces": []}
        for key, new_key in (("object_id", "object_id"), ("subobject_id", "subobject_id"),
                             ("master_name", "master_name"), ("symbol_type", "symbol_type"),
                             ("frame_line_rgb", "frame_rgb"), ("icon_line_rgb", "icon_line_rgb"),
                             ("label_font_size_pt", "font_size_pt")):
            if key in item:
                row[new_key] = item[key]
        left, bottom, right, top = map(float, item["element_frame_bbox_page_in"])
        for port in item.get("interfaces", []):
            side, span = port.get("side", "right"), float(port.get("width_in", 0))
            thick, offset = float(port.get("height_in", 0)), float(port.get("offset_in", 0))
            if side == "left":
                cx, cy = left - span / 2, (bottom + top) / 2 + offset
                pb = [cx - span / 2, cy - thick / 2, cx + span / 2, cy + thick / 2]
            elif side == "right":
                cx, cy = right + span / 2, (bottom + top) / 2 + offset
                pb = [cx - span / 2, cy - thick / 2, cx + span / 2, cy + thick / 2]
            elif side == "top":
                cx, cy = (left + right) / 2 + offset, top + span / 2
                pb = [cx - thick / 2, cy - span / 2, cx + thick / 2, cy + span / 2]
            else:
                cx, cy = (left + right) / 2 + offset, bottom - span / 2
                pb = [cx - thick / 2, cy - span / 2, cx + thick / 2, cy + span / 2]
            pr = {"id": port["scene_id"], "side": side, "text": port.get("text", ""), "bbox_norm": norm_box(pb)}
            for key in ("line_rgb", "font_size_pt"):
                if key in port:
                    pr[key] = port[key]
            row["interfaces"].append(pr)
        summary["elements"].append(row)
    for item in payload.get("links", []):
        row = {"id": item["scene_id"], "from": item["source_interface_id"],
               "to": item["target_interface_id"], "line_rgb": item.get("line_rgb", [217, 75, 75]),
               "route_clearance_in": item.get("route_clearance_in", 0.08)}
        if item.get("wire_master_name"):
            row["wire_master_name"] = item["wire_master_name"]
        if item.get("route_points_page_in"):
            row["route_points_norm"] = [norm_point(p) for p in item["route_points_page_in"]]
        summary["links"].append(row)
    passthrough = ("text", "font_size_pt", "bold", "align", "valign", "line_rgb", "fill_rgb",
                   "line_width_pt", "fill_opacity", "dash", "begin_arrow", "end_arrow", "avoid_frames",
                   "flexible_end", "route_clearance_in", "target_text_id", "source_element_id", "source_interface_id",
                   "source_interface_side", "allowed_obstacle_ids", "cells", "header_row", "text_align")
    for item in payload.get("annotations", []):
        kind = str(item.get("kind", "text"))
        row = {"id": item["scene_id"], "kind": kind}
        for key in passthrough:
            if key in item:
                row[key] = item[key]
        if kind == "line":
            row["points_norm"] = [norm_point(p) for p in item.get("points_page_in", [])]
        else:
            row["bbox_norm"] = norm_box(item["bbox_page_in"])
        for src_key, dst_key in (("column_widths_in", "column_widths_ratio"), ("row_heights_in", "row_heights_ratio")):
            values = item.get(src_key)
            if values:
                total = sum(float(v) for v in values)
                row[dst_key] = [float(v) / total for v in values]
        summary["annotations"].append(row)
    args.summary_output.parent.mkdir(parents=True, exist_ok=True)
    args.summary_output.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote migration summary: {args.summary_output}")
    print("Note: this adapter preserves existing payload geometry; it does not verify content against the PDF.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
