"""Zero-dependency Model Context Protocol (MCP) stdio server for arabic-docx-healer.

Exposes Arabic DOCX RTL auditing, ECMA-376 OpenXML layout healing, safe Eastern
Arabic-Indic digit localization, and progressive A4 geometry compaction over
JSON-RPC 2.0 stdio.

Run directly:
    arabic-docx-healer-mcp
    python -m arabic_docx_healer.mcp_server
"""

from __future__ import annotations

import json
import sys
from typing import Any, TextIO

from . import __version__
from .budget import shrink_docx_geometry
from .digits import is_protected_technical_value, to_eastern_digits, to_western_digits
from .healer import HealConfig, heal_docx
from .ooxml import inspect_docx_rtl_issues

MCP_PROTOCOL_VERSION = "2024-11-05"

TOOLS: list[dict[str, Any]] = [
    {
        "name": "inspect_docx_rtl_issues",
        "description": (
            "Audit an Arabic/bilingual DOCX file for ECMA-376 OpenXML defects: missing <w:bidi/>, "
            "out-of-order <w:pPr> children, missing table <w:bidiVisual/>, negative table indents, "
            "overflowing table grids, and crushed exact line spacing."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "docx_path": {"type": "string", "description": "Path to the .docx file to audit."},
            },
            "required": ["docx_path"],
        },
    },
    {
        "name": "heal_arabic_docx",
        "description": (
            "Repair an Arabic/bilingual DOCX file in-place or to an output path: enforce <w:bidi/>, "
            "sort <w:pPr> strictly per ECMA-376, repair RTL tables and grid widths, fix crushed line "
            "spacing, and optionally localize digits safely."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_path": {"type": "string", "description": "Input .docx path."},
                "output_path": {"type": "string", "description": "Optional output .docx path."},
                "font_name": {"type": "string", "description": "Optional Arabic font name to enforce."},
                "convert_eastern_digits": {"type": "boolean", "default": False},
                "force_rescale_tables": {"type": "boolean", "default": False},
            },
            "required": ["input_path"],
        },
    },
    {
        "name": "convert_arabic_digits",
        "description": (
            "Convert digits between Western (0-9) and Eastern Arabic-Indic (٠-٩) while protecting "
            "URLs, emails, UUIDs, IPv4 addresses, file paths, and filenames."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "text": {"type": "string"},
                "direction": {
                    "type": "string",
                    "enum": ["to_eastern", "to_western"],
                    "default": "to_eastern",
                },
                "protect_technical": {"type": "boolean", "default": True},
            },
            "required": ["text"],
        },
    },
    {
        "name": "shrink_docx_for_page_budget",
        "description": (
            "Apply progressive A4 geometry compaction (pass_level 1..4) to fit overflowing Arabic "
            "DOCX documents onto fewer pages while keeping lineRule='atLeast' to prevent glyph overlap."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "docx_path": {"type": "string", "description": "Input .docx path."},
                "output_path": {"type": "string", "description": "Optional output .docx path."},
                "pass_level": {"type": "integer", "minimum": 1, "maximum": 4, "default": 1},
            },
            "required": ["docx_path"],
        },
    },
]


def _call_tool(name: str, arguments: dict[str, Any]) -> dict[str, Any]:
    if name == "inspect_docx_rtl_issues":
        audit = inspect_docx_rtl_issues(str(arguments["docx_path"]))
        return audit.to_dict()

    if name == "heal_arabic_docx":
        cfg = HealConfig(
            font_name=arguments.get("font_name") or None,
            convert_eastern_digits=bool(arguments.get("convert_eastern_digits", False)),
            force_rescale_tables=bool(arguments.get("force_rescale_tables", False)),
        )
        report = heal_docx(
            str(arguments["input_path"]),
            arguments.get("output_path") or None,
            config=cfg,
        )
        return report.to_dict()

    if name == "convert_arabic_digits":
        raw = str(arguments["text"])
        direction = str(arguments.get("direction", "to_eastern"))
        protect = bool(arguments.get("protect_technical", True))
        if direction == "to_western":
            converted = to_western_digits(raw)
        else:
            converted = to_eastern_digits(raw, protect_technical=protect)
        return {
            "converted": converted,
            "was_protected_technical": is_protected_technical_value(raw),
        }

    if name == "shrink_docx_for_page_budget":
        out = shrink_docx_geometry(
            str(arguments["docx_path"]),
            pass_level=int(arguments.get("pass_level", 1)),
            output_path=arguments.get("output_path") or None,
        )
        return {
            "output_path": str(out),
            "pass_level": min(max(int(arguments.get("pass_level", 1)), 1), 4),
        }

    raise ValueError(f"Unknown tool: {name!r}")


def handle_jsonrpc_message(message: dict[str, Any]) -> dict[str, Any] | None:
    """Process one MCP JSON-RPC 2.0 request and return a response dict (or None for notifications)."""
    method = message.get("method")
    msg_id = message.get("id")
    params = message.get("params") or {}

    if msg_id is None and isinstance(method, str) and method.startswith("notifications/"):
        return None

    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": msg_id,
            "result": {
                "protocolVersion": MCP_PROTOCOL_VERSION,
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "arabic-docx-healer", "version": __version__},
            },
        }

    if method == "ping":
        return {"jsonrpc": "2.0", "id": msg_id, "result": {}}

    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": msg_id, "result": {"tools": TOOLS}}

    if method == "tools/call":
        tool_name = str(params.get("name", ""))
        arguments = params.get("arguments") or {}
        try:
            payload = _call_tool(tool_name, arguments)
            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps(payload, ensure_ascii=False)}],
                    "isError": False,
                },
            }
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": msg_id,
                "result": {
                    "content": [{"type": "text", "text": f"Error: {exc}"}],
                    "isError": True,
                },
            }

    return {
        "jsonrpc": "2.0",
        "id": msg_id,
        "error": {"code": -32601, "message": f"Method not found: {method!r}"},
    }


def serve_stdio(stdin: TextIO = sys.stdin, stdout: TextIO = sys.stdout) -> None:
    """Run the line-delimited JSON-RPC 2.0 MCP server loop over stdio."""
    for raw_line in stdin:
        line = raw_line.lstrip("\ufeff").strip()
        if not line:
            continue
        try:
            request = json.loads(line)
        except json.JSONDecodeError as exc:
            error_resp = {
                "jsonrpc": "2.0",
                "id": None,
                "error": {"code": -32700, "message": f"Parse error: {exc}"},
            }
            stdout.write(json.dumps(error_resp, ensure_ascii=False) + "\n")
            stdout.flush()
            continue

        if not isinstance(request, dict):
            continue

        response = handle_jsonrpc_message(request)
        if response is not None:
            stdout.write(json.dumps(response, ensure_ascii=False) + "\n")
            stdout.flush()


def main() -> None:
    """Console script entrypoint for ``arabic-docx-healer-mcp``."""
    serve_stdio()


if __name__ == "__main__":
    main()
