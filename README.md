# arabic-docx-healer

[![CI](https://github.com/m0shaban/arabic-docx-healer/actions/workflows/ci.yml/badge.svg)](https://github.com/m0shaban/arabic-docx-healer/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![MCP Ready](https://img.shields.io/badge/MCP-stdio%20JSON--RPC%202.0-purple.svg)](#mcp-server)
[![m0shaban/arabic-docx-healer MCP server](https://glama.ai/mcp/servers/m0shaban/arabic-docx-healer/badges/score.svg)](https://glama.ai/mcp/servers/m0shaban/arabic-docx-healer)

Production **ECMA-376 OpenXML RTL layout healer** for Arabic and bilingual `.docx` files built with `python-docx` — plus a zero-dependency **Model Context Protocol (MCP)** stdio server.

## Why This Exists

Programmatically generated Arabic Word documents (from `python-docx`, HTML/Markdown converters, or LLM report pipelines) routinely break in Microsoft Word and LibreOffice because of subtle OpenXML defects:

1. **Corrupt `<w:pPr>` XML child ordering** — appending `<w:bidi/>` or `<w:spacing/>` after `<w:rPr>` violates ECMA-376 `CT_PPr` schema order and triggers Word's *"unreadable content"* repair warning.
2. **Reversed tables & negative indents** — tables without `<w:bidiVisual/>` render column 0 on the left instead of the right, and negative `<w:tblInd>` offsets push tables outside page margins.
3. **Merged cell corruption** — iterating `row.cells` blindly double-mutates `gridSpan` / `vMerge` cells.
4. **Clipped serial columns** — leftover `<w:numPr>` and hanging `<w:ind>` inside narrow serial columns (`م`, `#`) cause `1. ١` double numbering.
5. **Crushed Arabic diacritics** — tight `w:lineRule="exact"` (`< 280` dxa) clips Arabic ascenders/descenders vertically.
6. **Broken URLs & UUIDs on digit localization** — naive `0-9 -> ٠-٩` replacement corrupts `https://...`, IPv4 addresses, emails, file paths, and UUIDs.

`arabic-docx-healer` fixes all of these deterministically at the OpenXML layer.

## Installation

```bash
pip install arabic-docx-healer
```

Or from source:

```bash
git clone https://github.com/m0shaban/arabic-docx-healer.git
cd arabic-docx-healer
pip install -e ".[dev]"
```

## Quick Start (Python API)

```python
from arabic_docx_healer import HealConfig, heal_docx, inspect_docx_rtl_issues

# 1. Audit an Arabic DOCX before modifying it
audit = inspect_docx_rtl_issues("report_raw.docx")
print(audit.to_dict())

# 2. Heal RTL direction, ECMA-376 <w:pPr> order, table geometry, and crushed spacing
report = heal_docx(
    "report_raw.docx",
    "report_healed.docx",
    config=HealConfig(
        font_name="Arial",
        convert_eastern_digits=True,   # Protects URLs, emails, UUIDs, IPs, file paths
        force_rescale_tables=True,
    ),
)
print("Issues before:", report.before.total_issues)
print("Issues after :", report.after.total_issues)
```

### Safe Arabic-Indic Digit Localization

```python
from arabic_docx_healer import to_eastern_digits, localize_value

text = "تقرير 2026 على https://nisronix.com/v2 و 192.168.1.10"
print(to_eastern_digits(text))
# تقرير ٢٠٢٦ على https://nisronix.com/v2 و 192.168.1.10

print(localize_value("approved", label_map={"approved": "معتمد (2026)"}))
# معتمد (٢٠٢٦)
```

### Progressive A4 Page-Budget Compaction

```python
from pathlib import Path
from arabic_docx_healer import enforce_page_budget, shrink_docx_geometry

# Direct compaction pass (1..4) — always keeps lineRule="atLeast" (zero glyph overlap)
shrink_docx_geometry("overflow.docx", pass_level=2, output_path="compact.docx")

# Or closed-loop control with your own LibreOffice / Gotenberg / Word PDF renderer:
result = enforce_page_budget(
    "overflow.docx",
    render_pdf_fn=lambda docx_p, pdf_p: my_libreoffice_convert(docx_p, pdf_p),
    max_pages=1,
)
print(result.to_dict())
```

## CLI Usage

```bash
# Audit only (JSON output)
arabic-docx-healer report.docx --audit-only

# Heal into a new file with safe Eastern digits and Arabic font enforcement
arabic-docx-healer report.docx -o report_fixed.docx --eastern-digits --font Arial
```

## MCP Server

Runs a zero-dependency `stdio` JSON-RPC 2.0 MCP server exposing 4 tools:
- `inspect_docx_rtl_issues`
- `heal_arabic_docx`
- `convert_arabic_digits`
- `shrink_docx_for_page_budget`

Add to Claude Desktop, Cursor, or any MCP client:

```json
{
  "mcpServers": {
    "arabic-docx-healer": {
      "command": "arabic-docx-healer-mcp"
    }
  }
}
```

## Enterprise & Commercial Support

Built by **Mohamed Shaban** at [Nisronix](https://nisronix.com).  
Need air-gapped Arabic document intelligence, custom Word/PDF reporting pipelines, or enterprise AI deployment? Contact `m.shaban@nisronix.com`.
