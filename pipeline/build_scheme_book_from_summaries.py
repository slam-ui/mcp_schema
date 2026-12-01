#!/usr/bin/env python3
"""Build and validate one editable Visio book from manually reviewed page summaries."""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from build_scheme_from_summary import (
    DEFAULT_PYTHON,
    PROJECT,
    QA,
    RENDER,
    RUNNER,
    compile_payload,
    normalize_summary_text,
    read_json,
    run,
    sha256_file,
    source_review_item_ids,
    validate,
    validate_json_schema,
)
from prepare_vsdx_template import prepare_clean_vsdx


VISIO_NS = "{http://schemas.microsoft.com/office/visio/2012/main}"


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def classify_book_status(source_review_statuses: list[str], error_count: int,
                         warning_count: int, render_failed: bool) -> str:
    if error_count:
        return "built_with_qa_errors"
    if warning_count:
        return "built_with_qa_warnings"
    if render_failed:
        return "render_failed"
    if source_review_statuses and all(status == "synthetic_fixture" for status in source_review_statuses):
        return "synthetic_test_complete"
    if source_review_statuses and all(status == "manual_checked" for status in source_review_statuses):
        return "built_pending_visual_review"
    return "source_review_status_mismatch"


def pdf_page_count(pdf: Path, python_exe: Path) -> int:
    result = subprocess.run(["pdfinfo", str(pdf)], capture_output=True,
                            text=True, encoding="utf-8", errors="replace", timeout=60)
    if result.returncode:
        raise RuntimeError(f"Не удалось определить число страниц исходного PDF через Poppler: {result.stderr.strip()}")
    match = re.search(r"^Pages:\s*(\d+)\s*$", result.stdout, re.M)
    if not match:
        raise RuntimeError(f"pdfinfo не сообщил число страниц: {result.stdout!r}")
    return int(match.group(1))


def reorder_vsdx_pages(path: Path) -> list[str]:
    """Place L2 pages in source order and L3 last without changing page contents."""
    temp = path.with_name(path.stem + "_page_order.tmp.vsdx")
    require(not temp.exists(), f"Refusing to overwrite order temp file: {temp}")
    with zipfile.ZipFile(path, "r") as source:
        pages_xml = "visio/pages/pages.xml"
        root = ET.fromstring(source.read(pages_xml))
        page_nodes = [node for node in root if node.tag == VISIO_NS + "Page"]
        names = [node.get("NameU") or node.get("Name") or "" for node in page_nodes]
        l2 = [name for name in names if name.casefold().startswith("l2 ")]
        l3 = [name for name in names if name.strip().upper() == "L3"]
        require(len(l3) == 1, f"В готовой книге ожидается одна страница L3; найдено {len(l3)}")
        require(len(l2) + len(l3) == len(page_nodes), f"В книге есть страницы с неожиданными именами: {names}")
        expected = sorted(l2, key=lambda name: int(name.strip().split()[-1])) + l3
        by_name = {node.get("NameU") or node.get("Name") or "": node for node in page_nodes}
        page_positions = [index for index, node in enumerate(list(root)) if node.tag == VISIO_NS + "Page"]
        for node in page_nodes:
            root.remove(node)
        for position, name in zip(page_positions, expected):
            root.insert(position, by_name[name])
        changed = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(temp, "w") as target:
            target.comment = source.comment
            for info in source.infolist():
                target.writestr(info, changed if info.filename == pages_xml else source.read(info.filename))
    with zipfile.ZipFile(temp, "r") as check:
        bad = check.testzip()
        if bad:
            temp.unlink(missing_ok=True)
            raise RuntimeError(f"Поврежден VSDX после упорядочивания страниц: {bad}")
    temp.replace(path)
    return expected


def validate_book_inputs(summary_paths: list[Path], python_exe: Path,
                          final_output: Path, run_dir: Path) -> tuple[list[dict[str, Any]], Path, Path, int]:
    rows: list[dict[str, Any]] = []
    for path in summary_paths:
        raw = read_json(path)
        summary, changes = normalize_summary_text(raw)
        validate_json_schema(summary)
        rows.append({"path": path.resolve(strict=True), "summary": summary, "normalizations": changes})
    require(rows, "Нужна хотя бы одна сводка страницы")
    pdf_paths = {Path(row["summary"]["source"]["pdf"]).expanduser().resolve(strict=True) for row in rows}
    template_paths = {Path(row["summary"]["template_vsdx"]).expanduser().resolve(strict=True) for row in rows}
    require(len(pdf_paths) == 1, "Все сводки книги должны относиться к одному PDF")
    require(len(template_paths) == 1, "Все сводки книги должны использовать один исходный шаблон VSDX")
    pdf, template = next(iter(pdf_paths)), next(iter(template_paths))
    count = pdf_page_count(pdf, python_exe)
    review_statuses = {str(row["summary"]["source"].get("review_status", "pending")).casefold()
                       for row in rows}
    require(len(review_statuses) == 1,
            "Все сводки книги должны иметь один статус проверки источника: manual_checked или synthetic_fixture")
    require(len(rows) == count, f"Для полной книги нужна сводка на каждую страницу PDF: страниц {count}, сводок {len(rows)}")
    source_sha = sha256_file(pdf)
    page_numbers = [row["summary"]["source"]["page"] for row in rows]
    require(sorted(page_numbers) == list(range(1, count + 1)),
            f"Нужны ровно страницы PDF 1..{count}; получены {sorted(page_numbers)}")
    rows.sort(key=lambda row: row["summary"]["source"]["page"])
    names: set[str] = set()
    for index, row in enumerate(rows, start=1):
        summary = row["summary"]
        require(Path(summary["source"]["pdf"]).resolve() == pdf, "PDF в сводках должны совпадать")
        if summary["source"].get("sha256"):
            require(summary["source"]["sha256"].casefold() == source_sha.casefold(),
                    f"SHA-256 не совпадает в сводке страницы {index}")
        expected = "L3" if index == count else f"L2 лист {index}"
        require(summary["page_name"].strip().casefold() == expected.casefold(),
                f"Страница PDF {index} должна называться {expected!r}, получено {summary['page_name']!r}")
        require(summary["page_name"] not in names, f"Имя страницы повторяется: {summary['page_name']}")
        names.add(summary["page_name"])
    require(final_output.suffix.lower() == ".vsdx", "Выходной файл книги должен иметь расширение .vsdx")
    require(not final_output.exists(), f"Refusing to overwrite existing VSDX: {final_output}")
    require(final_output != template and final_output != pdf, "Output must differ from both inputs")
    require(not run_dir.exists(), f"Build log directory already exists: {run_dir}")
    # Validate geometry, ownership and every referenced ID for all sheets before
    # changing any VSDX, so a bad later summary cannot leave a half-built book.
    for index, row in enumerate(rows, start=1):
        probe = json.loads(json.dumps(row["summary"], ensure_ascii=False))
        probe["template_vsdx"] = str(template)
        probe["output_vsdx"] = str(final_output if index == count else run_dir / "steps" / f"page_{index:02d}" / f"stage_{index:02d}.vsdx")
        validate(probe)
    return rows, pdf, template, count


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("summaries", nargs="+", type=Path, help="Manual JSON summary for every PDF page")
    parser.add_argument("--output", type=Path, required=True, help="New final VSDX book path")
    parser.add_argument("--python", type=Path, default=DEFAULT_PYTHON)
    parser.add_argument("--build-timeout", type=int, default=1800)
    parser.add_argument("--skip-render", action="store_true", help="Skip final PNG rendering; structural QA still runs")
    args = parser.parse_args()
    started = time.monotonic()
    output = args.output.expanduser().resolve()
    python_exe = args.python.resolve(strict=True) if args.python.exists() else Path(sys.executable).resolve()
    summary_paths = [p.expanduser().resolve(strict=True) for p in args.summaries]
    run_dir = output.parent / (output.stem + "_build")
    rows, pdf, initial_template, pdf_count = validate_book_inputs(summary_paths, python_exe, output, run_dir)
    review_statuses = {str(row["summary"]["source"]["review_status"]).casefold()
                       for row in rows}
    run_dir.mkdir(parents=True)
    steps_dir = run_dir / "steps"
    steps_dir.mkdir()
    report: dict[str, Any] = {
        "status": "building", "source_pdf": str(pdf), "source_sha256": sha256_file(pdf),
        "source_review_statuses": sorted({str(row["summary"]["source"]["review_status"]).casefold()
                                           for row in rows}),
        "source_topology_status": "manually_checked_source_summary" if all(
            row["summary"]["source"]["review_status"] == "manual_checked" for row in rows)
            else "synthetic_fixture_not_source_verified",
        "visual_status": "manual_review_required",
        "source_page_count": pdf_count, "initial_template_vsdx": str(initial_template),
        "output_vsdx": str(output), "local_ai_used": False,
        "summaries": [str(row["path"]) for row in rows], "page_builds": [], "steps": {},
        "source_review_inventory": [{
            "source_page": row["summary"]["source"]["page"],
            "page_name": row["summary"]["page_name"],
            "source_item_count": len(source_review_item_ids(row["summary"])),
            "reviewed_ids": list(row["summary"]["source"].get("reviewed_ids", [])),
        } for row in rows],
    }
    clean_template = run_dir / "clean_start.vsdx"
    template_cleanup = prepare_clean_vsdx(initial_template, clean_template,
                                          [row["summary"]["page_name"] for row in rows])
    report["clean_template_vsdx"] = str(clean_template)
    report["steps"]["clean_template"] = template_cleanup
    previous_vsdx = clean_template
    inventory_pages: dict[str, Any] = {}
    for index, row in enumerate(rows, start=1):
        summary = json.loads(json.dumps(row["summary"], ensure_ascii=False))
        step_dir = steps_dir / f"page_{index:02d}"
        step_dir.mkdir()
        step_output = output if index == pdf_count else step_dir / f"stage_{index:02d}.vsdx"
        summary["template_vsdx"] = str(previous_vsdx)
        summary["output_vsdx"] = str(step_output)
        prepared = step_dir / "normalized_summary.json"
        prepared.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
        payload_path = step_dir / "builder_payload.json"
        page_width, page_height = map(float, summary["canvas_size_in"])
        payload = compile_payload(summary, pdf, previous_vsdx, step_output, page_width, page_height)
        payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        command = [str(python_exe), str(RUNNER), str(payload_path)]
        proc = subprocess.run(command, cwd=str(PROJECT), capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=args.build_timeout)
        step_record = {
            "source_page": summary["source"]["page"], "page_name": summary["page_name"],
            "input_vsdx": str(previous_vsdx), "output_vsdx": str(step_output),
            "normalizations": row["normalizations"], "exit_code": proc.returncode,
            "stdout": proc.stdout, "stderr": proc.stderr,
        }
        try:
            step_record["mcp_result"] = json.loads(proc.stdout)
        except json.JSONDecodeError:
            pass
        if proc.returncode == 0 and step_output.is_file():
            page_inventory_path = step_dir / "inventory.json"
            reviewed_ids = list(summary["source"].get("reviewed_ids", []))
            source_item_ids = source_review_item_ids(summary)
            page_inventory_path.write_text(json.dumps({step_output.name: {
                "source_review_status": summary["source"]["review_status"], "pages": {
                summary["page_name"]: {"source_item_count": len(source_item_ids),
                                       "source_reviewed_item_count": len(reviewed_ids),
                                       "source_reviewed_ids": reviewed_ids,
                                       "device_count": len(summary["elements"]),
                                       "devices": [str(item["label"]) for item in summary["elements"]]}}}},
                ensure_ascii=False, indent=2), encoding="utf-8")
            page_qa_dir = step_dir / "page_qa"
            page_qa = run([str(python_exe), str(QA), "--input", str(step_output), "--output", str(page_qa_dir),
                           "--sources", str(pdf.parent), "--inventory", str(page_inventory_path),
                           "--page", summary["page_name"]], timeout=300, label=f"QA {summary['page_name']}")
            step_record["page_qa"] = {"exit_code": page_qa.returncode, "stdout": page_qa.stdout,
                                      "stderr": page_qa.stderr,
                                      "report_json": str(page_qa_dir / "qa_report.json")}
            if (page_qa_dir / "qa_report.json").is_file():
                step_record["page_qa"]["summary"] = json.loads((page_qa_dir / "qa_report.json").read_text(encoding="utf-8"))
        report["page_builds"].append(step_record)
        if proc.returncode or not step_output.is_file() or step_record.get("page_qa", {}).get("exit_code", 0):
            report["status"] = "page_build_failed"
            report["failed_page"] = summary["page_name"]
            report["elapsed_seconds"] = round(time.monotonic() - started, 2)
            (run_dir / "pipeline_book_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"Сборка остановлена на {summary['page_name']}; отчет: {run_dir / 'pipeline_book_report.json'}", file=sys.stderr)
            return 3
        inventory_pages[summary["page_name"]] = {
            "source_item_count": len(source_review_item_ids(summary)),
            "source_reviewed_item_count": len(summary["source"].get("reviewed_ids", [])),
            "source_reviewed_ids": list(summary["source"].get("reviewed_ids", [])),
            "device_count": len(summary["elements"]),
            "devices": [str(item["label"]) for item in summary["elements"]],
        }
        previous_vsdx = step_output

    report["steps"]["page_order"] = reorder_vsdx_pages(output)
    preview_dir = run_dir / "previews"
    if not args.skip_render:
        render_input = run_dir / "render_input"
        render_input.mkdir()
        shutil.copy2(output, render_input / output.name)
        rendered = run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(RENDER),
                        "-InputDirectory", str(render_input), "-OutputDirectory", str(preview_dir), "-Overwrite"],
                       timeout=600, label="Final Visio PNG render")
        report["steps"]["render"] = {"exit_code": rendered.returncode, "stdout": rendered.stdout, "stderr": rendered.stderr}
        if rendered.returncode:
            report["status"] = "render_failed"
    inventory_path = run_dir / "inventory.json"
    inventory_path.write_text(json.dumps({output.name: {
        "source_review_status": next(iter(review_statuses)), "pages": inventory_pages}},
        ensure_ascii=False, indent=2), encoding="utf-8")
    qa_dir = run_dir / "full_qa"
    qa_args = [str(python_exe), str(QA), "--input", str(output), "--output", str(qa_dir),
               "--sources", str(pdf.parent), "--inventory", str(inventory_path)]
    if preview_dir.is_dir() and any(preview_dir.glob("*.png")):
        qa_args.extend(["--previews", str(preview_dir)])
    qa = run(qa_args, timeout=600, label="Full book structural QA")
    report["steps"]["qa"] = {"exit_code": qa.returncode, "stdout": qa.stdout, "stderr": qa.stderr,
                              "report_json": str(qa_dir / "qa_report.json"),
                              "report_markdown": str(qa_dir / "qa_report.md")}
    if (qa_dir / "qa_report.json").is_file():
        report["steps"]["qa"]["summary"] = json.loads((qa_dir / "qa_report.json").read_text(encoding="utf-8"))
    counts = report["steps"]["qa"].get("summary", {}).get("severity_counts", {})
    report["source_topology_status"] = report["steps"]["qa"].get("summary", {}).get(
        "source_topology_status", report["source_topology_status"])
    report["visual_status"] = report["steps"]["qa"].get("summary", {}).get(
        "visual_status", "manual_review_required")
    report["status"] = classify_book_status(
        [str(row["summary"]["source"]["review_status"]).casefold() for row in rows],
        counts.get("error", 0) + (1 if qa.returncode else 0),
        counts.get("warning", 0), report.get("status") == "render_failed")
    report["elapsed_seconds"] = round(time.monotonic() - started, 2)
    report_path = run_dir / "pipeline_book_report.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Pipeline status: {report['status']}; output: {output}; report: {report_path}")
    return 0 if report["status"] in {"complete", "built_pending_visual_review", "synthetic_test_complete"} else 4


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(json.dumps({"status": "input_validation_failed", "error": type(exc).__name__,
                          "message": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        raise SystemExit(2)
