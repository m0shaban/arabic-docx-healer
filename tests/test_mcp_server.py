"""Tests for the zero-dependency JSON-RPC 2.0 MCP stdio server."""

from __future__ import annotations

import io
import json
from pathlib import Path

import docx

from arabic_docx_healer.mcp_server import handle_jsonrpc_message, serve_stdio


def test_mcp_initialize_and_tools_list() -> None:
    init = handle_jsonrpc_message({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
    assert init is not None
    assert init["result"]["serverInfo"]["name"] == "arabic-docx-healer"

    listed = handle_jsonrpc_message({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    assert listed is not None
    names = {t["name"] for t in listed["result"]["tools"]}
    assert names == {
        "inspect_docx_rtl_issues",
        "heal_arabic_docx",
        "convert_arabic_digits",
        "shrink_docx_for_page_budget",
    }


def test_mcp_tools_call_and_stdio_loop(tmp_path: Path) -> None:
    sample = tmp_path / "sample.docx"
    healed = tmp_path / "sample_healed.docx"
    doc = docx.Document()
    doc.add_paragraph("اختبار رقم 2026")
    doc.add_table(rows=1, cols=2)
    doc.save(str(sample))

    requests = [
        {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {"name": "convert_arabic_digits", "arguments": {"text": "العدد 42 على https://nisronix.com/42"}}},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": "inspect_docx_rtl_issues", "arguments": {"docx_path": str(sample)}}},
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "heal_arabic_docx", "arguments": {"input_path": str(sample), "output_path": str(healed), "convert_eastern_digits": True}}},
        {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "shrink_docx_for_page_budget", "arguments": {"docx_path": str(healed), "pass_level": 2}}},
    ]

    stdin = io.StringIO("\n".join(json.dumps(r) for r in requests) + "\n")
    stdout = io.StringIO()
    serve_stdio(stdin=stdin, stdout=stdout)

    responses = [json.loads(line) for line in stdout.getvalue().splitlines() if line.strip()]
    assert len(responses) == 4
    assert all(not r["result"]["isError"] for r in responses)

    digits_payload = json.loads(responses[0]["result"]["content"][0]["text"])
    assert "٤٢" in digits_payload["converted"]
    assert "https://nisronix.com/42" in digits_payload["converted"]

    audit_payload = json.loads(responses[1]["result"]["content"][0]["text"])
    assert audit_payload["total_issues"] >= 2

    heal_payload = json.loads(responses[2]["result"]["content"][0]["text"])
    assert heal_payload["after"]["total_issues"] == 0
