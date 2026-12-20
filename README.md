# arabic-docx-healer

[![CI](https://github.com/m0shaban/arabic-docx-healer/actions/workflows/ci.yml/badge.svg)](https://github.com/m0shaban/arabic-docx-healer/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/arabic-docx-healer.svg)](https://pypi.org/project/arabic-docx-healer/)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![m0shaban/arabic-docx-healer MCP server](https://glama.ai/mcp/servers/m0shaban/arabic-docx-healer/badges/score.svg)](https://glama.ai/mcp/servers/m0shaban/arabic-docx-healer)

ECMA-376 OpenXML RTL layout healer for Arabic and bilingual `.docx` files built with `python-docx`. Ships with a CLI and a zero-dependency MCP stdio server.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="./assets/rtl-before-after-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="./assets/rtl-before-after-light.svg">
  <img alt="arabic-docx-healer before and after OpenXML RTL repair comparison" src="./assets/rtl-before-after-light.svg" width="100%">
</picture>

## Why generated Arabic Word files break

Most Arabic `.docx` files produced by `python-docx`, Markdown converters, or LLM pipelines fail in Microsoft Word and LibreOffice for six predictable OpenXML reasons:

1. **Invalid `<w:pPr>` / `<w:rPr>` child order:** appending `<w:bidi/>` or `<w:spacing/>` after `<w:rPr>` violates ECMA-376 schema order and triggers Word's unreadable-content repair dialog.
2. **Reversed tables and negative indents:** tables missing `<w:bidiVisual/>` place column 0 on the left instead of the right, and negative `<w:tblInd>` values shove tables past page margins.
3. **Corrupted merged cells:** iterating `row.cells` naively mutates `gridSpan` and `vMerge` cells multiple times.
4. **Clipped serial columns:** leftover `<w:numPr>` and hanging indents inside narrow `#` / `م` columns cause double numbering (`1. ١`).
5. **Crushed Arabic diacritics:** tight `w:lineRule="exact"` below `280` dxa clips ascenders and descenders vertically.
6. **Damaged technical tokens during digit conversion:** naive `0-9 -> ٠-٩` replacement breaks URLs, IPv4 addresses, emails, file paths, and UUIDs.

`arabic-docx-healer` fixes these at the XML layer, handles `w:val="0"` toggle attributes properly, and converts both Eastern Arabic-Indic (`٠-٩`) and Persian (`۰-۹`) digits safely.

## Installation

```bash
pip install arabic-docx-healer
```

From source:

```bash
git clone https://github.com/m0shaban/arabic-docx-healer.git
cd arabic-docx-healer
pip install -e ".[dev]"
```

## Quick start

```python
from arabic_docx_healer import HealConfig, heal_docx, inspect_docx_rtl_issues

audit = inspect_docx_rtl_issues("report_raw.docx")
print(audit.to_dict())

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

### Safe Arabic-Indic digit localization

```python
from arabic_docx_healer import localize_value, to_eastern_digits

text = "تقرير 2026 على https://nisronix.com/v2 و 192.168.1.10"
print(to_eastern_digits(text))
# تقرير ٢٠٢٦ على https://nisronix.com/v2 و 192.168.1.10

print(localize_value("approved", label_map={"approved": "معتمد (2026)"}))
# معتمد (٢٠٢٦)
```

### Progressive A4 page-budget compaction

```python
from arabic_docx_healer import enforce_page_budget, shrink_docx_geometry

# Direct pass (1..4), keeps lineRule="atLeast" to avoid glyph clipping
shrink_docx_geometry("overflow.docx", pass_level=2, output_path="compact.docx")

# Closed-loop control using your own LibreOffice / Gotenberg / Word renderer
result = enforce_page_budget(
    "overflow.docx",
    render_pdf_fn=lambda docx_p, pdf_p: my_libreoffice_convert(docx_p, pdf_p),
    max_pages=1,
)
print(result.to_dict())
```

## CLI

```bash
# Audit only (JSON)
arabic-docx-healer report.docx --audit-only

# Heal into a new file with safe Eastern digits and explicit font
arabic-docx-healer report.docx -o report_fixed.docx --eastern-digits --font Arial
```

## MCP server

Exposes 4 tools over zero-dependency JSON-RPC 2.0 `stdio`: `inspect_docx_rtl_issues`, `heal_arabic_docx`, `convert_arabic_digits`, and `shrink_docx_for_page_budget`.

```json
{
  "mcpServers": {
    "arabic-docx-healer": {
      "command": "uvx",
      "args": ["--from", "arabic-docx-healer", "arabic-docx-healer-mcp"]
    }
  }
}
```

## Author and support

Built by **Mohamed Shaban** at [Nisronix](https://nisronix.com). For offline Arabic document pipelines or custom Word/PDF reporting automation, contact `m.shaban@nisronix.com`.
