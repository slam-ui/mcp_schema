from __future__ import annotations

import argparse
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


def validate(summary: dict[str, Any]) -> tuple[Path, Path, Path, float, float]:
    require(summary.get("format_version") == 1, "format_version must equal 1")
    for key in ("source", "template_vsdx", "output_vsdx", "page_name", "canvas_size_in", "objects", "subobjects", "elements", "links", "annotations"):
        require(key in summary, f"Missing summary field: {key}")
    src = summary["source"]
    require(isinstance(src, dict), "source must be an object")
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
    args = parser.parse_args()
    summary_path = args.summary.expanduser().resolve(strict=True)
    raw_summary = read_json(summary_path)
    summary, text_normalizations = normalize_summary_text(raw_summary)
    validate_json_schema(summary)
    pdf, template, output, page_w, page_h = validate(summary)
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
        "local_ai_used": False, "payload": str(payload_path),
        "normalized_summary": str(normalized_summary_path),
        "text_normalizations": text_normalizations,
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
    inventory = {output.name: {"pages": {summary["page_name"]: {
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
