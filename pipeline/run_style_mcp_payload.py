"""Run the local Visio style builder through its MCP stdio transport.

This runner is useful when Codex's configured style-MCP transport is unavailable.
It starts the same local server as a child MCP process; it does not import server internals.
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
import sys
from pathlib import Path
from typing import Any

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client


HERE = Path(__file__).resolve().parent
DEFAULT_SERVER = Path(os.environ.get("VISIO_SCHEME_MCP_SERVER", str(HERE.parent / "server.py"))).expanduser()


def _arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("payload", type=Path, help="JSON payload for build_network_page")
    parser.add_argument("--server", type=Path, default=DEFAULT_SERVER,
                        help="local Visio-Scheme-Style-MCP server.py")
    parser.add_argument("--output-vsdx", type=Path,
                        help="optional output override; existing files are not overwritten")
    parser.add_argument("--timeout", type=float, default=900,
                        help="maximum tool-call duration in seconds")
    parser.add_argument("--keep-failed-temp", action="store_true",
                        help="retain the temporary local VSDX when the builder fails")
    parser.add_argument("--dump-route-plan", type=Path,
                        help="write the local page-space routing plan to JSON")
    return parser.parse_args()


def _read_payload(path: Path) -> dict[str, Any]:
    payload_path = path.resolve(strict=True)
    payload = json.loads(payload_path.read_text(encoding="utf-8-sig"))
    required = ("input_vsdx", "output_vsdx", "page_name", "elements")
    missing = [key for key in required if key not in payload]
    if missing:
        raise ValueError(f"Payload is missing: {', '.join(missing)}")
    if not isinstance(payload["elements"], list):
        raise ValueError("Payload field 'elements' must be a list.")
    return payload


async def _run(args: argparse.Namespace) -> int:
    payload = _read_payload(args.payload)
    output_path = args.output_vsdx.resolve() if args.output_vsdx else Path(payload["output_vsdx"])
    if output_path.exists():
        raise FileExistsError(f"Refusing to overwrite an existing VSDX: {output_path}")
    server_path = args.server.resolve(strict=True)
    child_env = os.environ.copy()
    if args.keep_failed_temp:
        child_env["VISIO_SCHEME_KEEP_FAILED_TEMP"] = "1"
    if args.dump_route_plan:
        child_env["VISIO_SCHEME_ROUTE_PLAN_DUMP"] = str(args.dump_route_plan.resolve())
    parameters = StdioServerParameters(
        command=sys.executable,
        args=[str(server_path)],
        env=child_env,
        cwd=str(server_path.parent),
    )
    tool_arguments = {
        "input_vsdx": str(Path(payload["input_vsdx"]).resolve(strict=True)),
        "output_vsdx": str(output_path),
        "page_name": str(payload["page_name"]),
        "elements": payload["elements"],
        "objects": payload.get("objects", []),
        "subobjects": payload.get("subobjects", []),
        "links": payload.get("links", []),
        "annotations": payload.get("annotations", []),
        "overwrite": False,
    }
    async with stdio_client(parameters) as (read_stream, write_stream):
        async with ClientSession(read_stream, write_stream) as session:
            await session.initialize()
            result = await asyncio.wait_for(
                session.call_tool("build_network_page", arguments=tool_arguments),
                timeout=args.timeout,
            )
    content = []
    for item in getattr(result, "content", []):
        if getattr(item, "type", "") == "text":
            content.append(item.text)
    tool_failed = bool(getattr(result, "isError", False))
    record = {"isError": tool_failed, "content": content}
    for item in content:
        try:
            parsed = json.loads(item)
        except (TypeError, json.JSONDecodeError):
            continue
        record["result"] = parsed
        # build_network_page reports some domain failures as a normal MCP
        # result with success=false. Propagate those failures to the CLI exit
        # code so an automated pipeline cannot mistake a failed drawing for a
        # successful build.
        if isinstance(parsed, dict) and parsed.get("success") is False:
            tool_failed = True
        break
    record["isError"] = tool_failed
    print(json.dumps(record, ensure_ascii=False, indent=2))
    return 1 if tool_failed else 0


def main() -> int:
    args = _arguments()
    try:
        return asyncio.run(_run(args))
    except Exception as exc:
        print(json.dumps({"isError": True, "error": type(exc).__name__,
                          "message": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
