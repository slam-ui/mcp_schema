# Visio Scheme Style MCP

A local MCP server and build pipeline for editable L2/L3 Visio schemes. The pipeline accepts one manually reviewed JSON summary per PDF page, builds the pages in order, and runs structural QA plus Visio PNG rendering.

## Local requirements

- Windows with Microsoft Visio installed.
- A Python environment that can run the local MCP server and `jsonschema`.
- Poppler `pdfinfo` on `PATH` for full-book page-count validation.
- Local master files at `assets/scheme_style.vssx` and `assets/CiscoNetworkShapes_M.vssx`. These user supplied libraries are intentionally excluded from Git.

Set `VISIO_SCHEME_PYTHON` to the Python executable for the Visio MCP environment if the current interpreter is not suitable. `VISIO_SCHEME_ALLOWED_ROOT` sets the local file boundary; it defaults to `%USERPROFILE%\Desktop\работа`. `VISIO_SCHEME_MCP_SERVER` can override the default `server.py` path.

## Build a complete book

Prepare one reviewed summary for every PDF page. Set `source.review_status` to `manual_checked` only after visually checking every object, label, interface, and wire against that PDF page, then list every object's, subobject's, device's, interface's, link's, and annotation's scene ID exactly once in `source.reviewed_ids`. The builder rejects missing, duplicate, or unexpected IDs. Use `synthetic_fixture` only for generated tests. L2 summaries use `L2 лист N` with the original PDF page number. The last PDF page uses `L3`.

```powershell
python pipeline\build_scheme_book_from_summaries.py `
  .\summaries\page_1.json .\summaries\page_2.json .\summaries\page_3.json `
  --output .\output\scheme.vsdx
```

The builder rejects missing pages, duplicate page numbers, mismatched source PDFs, unreviewed summaries, and invalid geometry before writing a VSDX. It makes a local clean copy of the input template, preserving embedded Visio masters, then builds and QA-checks each page in order. The final book is ordered L2 pages first and L3 last. A real-source build reports `built_pending_visual_review` until the rendered sheets have been visually checked; generated tests report `synthetic_test_complete`. Automatic device placement is limited to a 1.5 in local search, and cable routes keep at least 0.04 in clearance. Auxiliary lines are rerouted around blocked geometry, and their endpoint or text approach corrections are recorded in the build report. If no safe route exists, the builder reports the blockers instead of moving a device across the page or squeezing wires together. Existing files are never overwritten.

For one-page iteration, run `pipeline\build_scheme_from_summary.py summary.json`. It clears only the page described by that summary, checks that page, and reports that other template pages are still pending.

During source review, use `--allow-unreviewed` to build a visual draft from a summary whose `source.review_status` is `pending`. The report remains `page_built_pending_source_review`; any partial `source.reviewed_ids` list is retained as progress and cannot be used to claim completion. Final book builds still require exact, complete review ID lists.

## QA

```powershell
python pipeline\qa_visio_rules.py --input .\output\scheme.vsdx --output .\output\qa
```

Use `--page "L2 лист 1"` for scoped QA during one-page iteration. A scoped check does not claim the rest of the book is complete. Full QA checks page order and names, editability, ownership and containment, frame styles, interface text width, wire crossings and collisions, auxiliary-line collisions with wires, missing connections, keyboard-safe text, Calibri, content bounds, and a supplied inventory. Source topology and visual correspondence remain separately marked for manual review against the PDF.

## Locality and source fidelity

The server and scripts operate on local files. They do not use OCR, cloud APIs, or local AI to infer a network. The assistant prepares each summary by inspecting its source PDF. Unreadable source text is entered as `x/x`; the pipeline only applies documented keyboard-safe character substitutions and records them. Physical devices remain separate shapes with editable frames, labels, interfaces and connected wire masters.

See [SCHEME_STYLE_RULES.md](SCHEME_STYLE_RULES.md) for the full running list of diagram rules.
