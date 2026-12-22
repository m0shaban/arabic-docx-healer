"""High-level Arabic DOCX healing pipeline and CLI entrypoint."""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .digits import convert_runs_to_eastern_digits
from .ooxml import (
    DocxRtlAudit,
    inspect_docx_rtl_issues,
    sort_ppr_children,
    style_run_arabic,
    unique_row_cells,
)
from .tables import fix_crushed_line_spacing, heal_table_rtl_and_widths


@dataclass(frozen=True)
class HealConfig:
    """Configuration options for ``heal_docx``."""

    enforce_paragraph_rtl: bool = True
    enforce_run_rtl: bool = True
    font_name: str | None = None
    convert_eastern_digits: bool = False
    protect_technical_tokens: bool = True
    fix_line_spacing: bool = True
    heal_tables: bool = True
    force_rescale_tables: bool = False
    center_tables: bool = True


@dataclass(frozen=True)
class HealReport:
    """Summary returned by ``heal_docx`` comparing before/after audit state."""

    input_path: str
    output_path: str
    before: DocxRtlAudit
    after: DocxRtlAudit
    paragraphs_rtl_fixed: int
    ppr_reordered: int
    runs_rtl_fixed: int
    line_spacing_fixed: int
    table_stats: dict[str, int]

    def to_dict(self) -> dict[str, Any]:
        return {
            "input_path": self.input_path,
            "output_path": self.output_path,
            "before": self.before.to_dict(),
            "after": self.after.to_dict(),
            "paragraphs_rtl_fixed": self.paragraphs_rtl_fixed,
            "ppr_reordered": self.ppr_reordered,
            "runs_rtl_fixed": self.runs_rtl_fixed,
            "line_spacing_fixed": self.line_spacing_fixed,
            "table_stats": dict(self.table_stats),
        }


def _heal_paragraph(
    paragraph: Any,
    config: HealConfig,
) -> tuple[int, int, int]:
    """Heal a single paragraph and its runs; returns (rtl_fixed, ppr_reordered, runs_fixed)."""
    rtl_fixed = 0
    reordered = 0
    runs_fixed = 0

    text = (paragraph.text or "").strip()
    p_pr = paragraph._p.get_or_add_pPr()

    if config.enforce_paragraph_rtl and text and p_pr.find(qn("w:bidi")) is None:
        p_pr.append(OxmlElement("w:bidi"))
        rtl_fixed += 1

    if sort_ppr_children(p_pr):
        reordered += 1

    runs = list(paragraph.runs)
    drawing_flags = [bool(run._r.xpath(".//w:drawing | .//w:pict")) for run in runs]

    if config.convert_eastern_digits and runs:
        # Build paragraph-level run sequence, inserting a None boundary if a drawing/pict
        # or hyperlink sits between runs so technical tokens split across formatting runs
        # (e.g. "https://example.com/v" + bold "2") stay intact while unrelated segments stay separate.
        hyperlink_tag = qn("w:hyperlink")
        run_tag = qn("w:r")
        run_map = {run._r: idx for idx, run in enumerate(runs)}
        tokens: list[str | None] = []
        token_to_run_idx: list[int | None] = []

        for child in paragraph._p:
            if child.tag == run_tag and child in run_map:
                idx = run_map[child]
                if drawing_flags[idx]:
                    tokens.append(None)
                    token_to_run_idx.append(None)
                else:
                    tokens.append(runs[idx].text or "")
                    token_to_run_idx.append(idx)
            elif child.tag == hyperlink_tag:
                tokens.append(None)
                token_to_run_idx.append(None)

        converted = convert_runs_to_eastern_digits(
            tokens,
            protect_technical=config.protect_technical_tokens,
        )
        for run_idx, new_text in zip(token_to_run_idx, converted, strict=True):
            if run_idx is not None and new_text is not None:
                run = runs[run_idx]
                if run.text and new_text != run.text:
                    run.text = new_text

    for run, has_drawing in zip(runs, drawing_flags, strict=True):
        if has_drawing:
            continue
        if config.enforce_run_rtl and run.text:
            r_pr = run._r.get_or_add_rPr()
            had_rtl = r_pr.find(qn("w:rtl")) is not None
            if config.font_name:
                style_run_arabic(run, font_name=config.font_name)
                runs_fixed += 1
            elif not had_rtl:
                r_pr.append(OxmlElement("w:rtl"))
                runs_fixed += 1

    return rtl_fixed, reordered, runs_fixed


def heal_docx(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    config: HealConfig | None = None,
) -> HealReport:
    """Repair OpenXML RTL structure, table geometry, and spacing of an Arabic DOCX file."""
    cfg = config or HealConfig()
    src = Path(input_path)
    dst = Path(output_path) if output_path is not None else src

    doc = docx.Document(str(src))
    before = inspect_docx_rtl_issues(doc)

    paragraphs_rtl_fixed = 0
    ppr_reordered = 0
    runs_rtl_fixed = 0

    for paragraph in doc.paragraphs:
        a, b, c = _heal_paragraph(paragraph, cfg)
        paragraphs_rtl_fixed += a
        ppr_reordered += b
        runs_rtl_fixed += c

    for table in doc.tables:
        for row in table.rows:
            for cell in unique_row_cells(row):
                for paragraph in cell.paragraphs:
                    a, b, c = _heal_paragraph(paragraph, cfg)
                    paragraphs_rtl_fixed += a
                    ppr_reordered += b
                    runs_rtl_fixed += c

    line_spacing_fixed = fix_crushed_line_spacing(doc) if cfg.fix_line_spacing else 0

    table_stats: dict[str, int] = {}
    if cfg.heal_tables:
        table_stats = heal_table_rtl_and_widths(
            doc,
            center_tables=cfg.center_tables,
            force_rescale=cfg.force_rescale_tables,
        )

    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))

    after = inspect_docx_rtl_issues(dst)
    return HealReport(
        input_path=str(src),
        output_path=str(dst),
        before=before,
        after=after,
        paragraphs_rtl_fixed=paragraphs_rtl_fixed,
        ppr_reordered=ppr_reordered,
        runs_rtl_fixed=runs_rtl_fixed,
        line_spacing_fixed=line_spacing_fixed,
        table_stats=table_stats,
    )


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint for ``arabic-docx-healer``."""
    parser = argparse.ArgumentParser(
        prog="arabic-docx-healer",
        description="Repair ECMA-376 OpenXML RTL layout, table geometry, and spacing in Arabic DOCX files.",
    )
    parser.add_argument("input", help="Input .docx file path")
    parser.add_argument("-o", "--output", default=None, help="Output .docx path (default: overwrite input)")
    parser.add_argument("--audit-only", action="store_true", help="Inspect issues without modifying the file")
    parser.add_argument("--eastern-digits", action="store_true", help="Convert digits to Eastern Arabic-Indic safely")
    parser.add_argument("--font", default=None, help="Optional Arabic font name to enforce on all runs")
    parser.add_argument("--force-rescale-tables", action="store_true", help="Always scale table widths to page width")
    args = parser.parse_args(argv)

    if args.audit_only:
        audit = inspect_docx_rtl_issues(args.input)
        print(json.dumps(asdict(audit) | {"total_issues": audit.total_issues}, ensure_ascii=False, indent=2))
        return 0

    report = heal_docx(
        args.input,
        args.output,
        config=HealConfig(
            font_name=args.font,
            convert_eastern_digits=bool(args.eastern_digits),
            force_rescale_tables=bool(args.force_rescale_tables),
        ),
    )
    print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
