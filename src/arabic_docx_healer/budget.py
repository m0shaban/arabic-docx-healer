"""Progressive OpenXML A4 page-budget compaction without Arabic glyph overlap."""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from .ooxml import sort_ppr_children, unique_row_cells

# (line_dxa, after_dxa, body_half_pt, table_half_pt, top_mm, bottom_mm, side_mm)
_COMPACTION_PROFILES: dict[int, tuple[str, str, str, str, float, float, float]] = {
    1: ("300", "45", "24", "22", 20.0, 12.0, 14.0),  # 12.0pt body, 11.0pt table
    2: ("280", "30", "23", "21", 17.0, 10.0, 12.0),  # 11.5pt body, 10.5pt table
    3: ("268", "20", "22", "20", 14.0, 8.5, 11.0),   # 11.0pt body, 10.0pt table
    4: ("256", "15", "20", "19", 12.0, 7.0, 10.0),   # 10.0pt body, 9.5pt table
}

_PDF_PAGE_TYPE_RE = re.compile(rb"/Type\s*/Page\b(?!s)")


@dataclass(frozen=True)
class PageBudgetResult:
    """Result of enforcing a target page budget on a DOCX file."""

    success: bool
    page_count: int
    max_pages: int
    passes_applied: int
    docx_path: str
    pdf_path: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def count_pdf_pages(pdf_path: str | Path) -> int:
    """Count pages in a PDF file using pypdf when installed, or a zero-dependency binary fallback."""
    path = Path(pdf_path)
    if not path.is_file():
        raise FileNotFoundError(f"PDF file not found: {path}")

    try:
        from pypdf import PdfReader  # type: ignore[import-not-found]

        return len(PdfReader(str(path)).pages)
    except Exception:
        data = path.read_bytes()
        matches = _PDF_PAGE_TYPE_RE.findall(data)
        return max(1, len(matches))


def shrink_docx_geometry(
    docx_path: str | Path,
    *,
    pass_level: int = 1,
    output_path: str | Path | None = None,
    enforce_a4: bool = True,
) -> Path:
    """Apply progressive OOXML margin, font, and spacing compaction (level 1..4).

    Always uses ``w:lineRule="atLeast"`` proportional to font size so Arabic diacritics
    and descenders never collide vertically.
    """
    src = Path(docx_path)
    dst = Path(output_path) if output_path is not None else src
    level = min(max(int(pass_level), 1), 4)
    line_dxa, after_dxa, body_val, table_val, top_mm, bottom_mm, side_mm = _COMPACTION_PROFILES[level]

    doc = docx.Document(str(src))

    def _set_run_sizes(paragraph: Any, target_half_pt: str) -> None:
        for run in paragraph.runs:
            if run._r.xpath(".//w:drawing | .//w:pict"):
                continue
            r_pr = run._r.get_or_add_rPr()
            for tag in ("w:sz", "w:szCs"):
                el = r_pr.find(qn(tag))
                if el is None:
                    el = OxmlElement(tag)
                    r_pr.append(el)
                el.set(qn("w:val"), target_half_pt)

    def _compact_paragraph(paragraph: Any, *, in_table: bool) -> None:
        if paragraph._p.xpath(".//w:drawing | .//w:pict"):
            return
        p_pr = paragraph._p.get_or_add_pPr()
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            p_pr.append(spacing)

        if not (paragraph.text or "").strip():
            spacing.set(qn("w:line"), "40")
            spacing.set(qn("w:lineRule"), "atLeast")
            spacing.set(qn("w:before"), "0")
            spacing.set(qn("w:after"), "0")
            sort_ppr_children(p_pr)
            return

        spacing.set(qn("w:line"), line_dxa)
        spacing.set(qn("w:lineRule"), "atLeast")
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), after_dxa)
        if p_pr.find(qn("w:bidi")) is None:
            p_pr.append(OxmlElement("w:bidi"))
        sort_ppr_children(p_pr)
        _set_run_sizes(paragraph, table_val if in_table else body_val)

    for paragraph in doc.paragraphs:
        _compact_paragraph(paragraph, in_table=False)

    for table in doc.tables:
        for row in table.rows:
            for cell in unique_row_cells(row):
                for paragraph in cell.paragraphs:
                    _compact_paragraph(paragraph, in_table=True)

    for section in doc.sections:
        if enforce_a4:
            section.page_width = Mm(210)
            section.page_height = Mm(297)
        section.top_margin = Mm(top_mm)
        section.bottom_margin = Mm(bottom_mm)
        section.left_margin = Mm(side_mm)
        section.right_margin = Mm(side_mm)
        section.header_distance = Mm(5.5 if level <= 2 else 4.5)
        section.footer_distance = Mm(4.5 if level <= 2 else 3.5)

    dst.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst))
    return dst


def enforce_page_budget(
    docx_path: str | Path,
    render_pdf_fn: Callable[[Path, Path], Path | str],
    *,
    max_pages: int = 1,
    pdf_path: str | Path | None = None,
    max_passes: int = 4,
    page_counter: Callable[[Path], int] | None = None,
) -> PageBudgetResult:
    """Closed-loop page-budget controller using an injectable DOCX-to-PDF converter.

    Renders the document via ``render_pdf_fn(docx_path, pdf_path)``, counts pages, and
    progressively applies ``shrink_docx_geometry`` (passes 1..max_passes) until
    ``page_count <= max_pages`` or passes are exhausted.
    """
    src = Path(docx_path)
    target_pdf = Path(pdf_path) if pdf_path is not None else src.with_suffix(".pdf")
    counter = page_counter or count_pdf_pages

    rendered = Path(render_pdf_fn(src, target_pdf))
    current_pages = counter(rendered)
    if current_pages <= max_pages:
        return PageBudgetResult(
            success=True,
            page_count=current_pages,
            max_pages=max_pages,
            passes_applied=0,
            docx_path=str(src),
            pdf_path=str(rendered),
        )

    applied = 0
    for pass_num in range(1, min(max(max_passes, 1), 4) + 1):
        applied = pass_num
        shrink_docx_geometry(src, pass_level=pass_num)
        rendered = Path(render_pdf_fn(src, target_pdf))
        current_pages = counter(rendered)
        if current_pages <= max_pages:
            return PageBudgetResult(
                success=True,
                page_count=current_pages,
                max_pages=max_pages,
                passes_applied=applied,
                docx_path=str(src),
                pdf_path=str(rendered),
            )

    return PageBudgetResult(
        success=current_pages <= max_pages,
        page_count=current_pages,
        max_pages=max_pages,
        passes_applied=applied,
        docx_path=str(src),
        pdf_path=str(rendered),
    )
