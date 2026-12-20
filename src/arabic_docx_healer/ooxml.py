"""ECMA-376 OpenXML RTL primitives for Word (.docx) paragraphs, runs, and cells."""

from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from .digits import to_eastern_digits

# Strict ECMA-376 CT_PPr child element order.
# Inserting elements out of order causes Word to warn about unreadable XML.
_PPR_CHILD_ORDER: tuple[str, ...] = (
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
)

_RPR_CHILD_ORDER: tuple[str, ...] = (
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
)

_PPR_RANK: dict[str, int] = {qn(f"w:{name}"): idx for idx, name in enumerate(_PPR_CHILD_ORDER)}
_RPR_RANK: dict[str, int] = {qn(f"w:{name}"): idx for idx, name in enumerate(_RPR_CHILD_ORDER)}
_FALSE_XML_VALS: frozenset[str] = frozenset({"0", "false", "off"})


def _is_toggle_enabled(parent: Any, tag: str) -> bool:
    """Return True iff OOXML toggle element ``tag`` exists and is not explicitly disabled."""
    if parent is None:
        return False
    el = parent.find(qn(tag))
    if el is None:
        return False
    val = el.get(qn("w:val"))
    return val is None or val.strip().lower() not in _FALSE_XML_VALS


def _ensure_toggle_enabled(parent: Any, tag: str) -> None:
    el = parent.find(qn(tag))
    if el is None:
        parent.append(OxmlElement(tag))
    else:
        val = el.get(qn("w:val"))
        if val is not None and val.strip().lower() in _FALSE_XML_VALS:
            del el.attrib[qn("w:val")]


def sort_rpr_children(r_pr: Any) -> bool:
    """Reorder ``<w:rPr>`` children to strictly match ECMA-376 CT_RPr order."""
    if r_pr is None:
        return False
    children = list(r_pr)
    ranks = [_RPR_RANK.get(el.tag, 999) for el in children]
    if ranks == sorted(ranks):
        return False
    for child in children:
        r_pr.remove(child)
    children.sort(key=lambda el: _RPR_RANK.get(el.tag, 999))
    for child in children:
        r_pr.append(child)
    return True


@dataclass(frozen=True)
class DocxRtlAudit:
    """Structured audit report of OpenXML RTL/layout defects in a DOCX file."""

    paragraphs_total: int
    paragraphs_missing_bidi: int
    paragraphs_out_of_order_ppr: int
    crushed_line_spacing_count: int
    tables_total: int
    tables_missing_bidi_visual: int
    tables_negative_indent: int
    tables_overflowing_page: int

    @property
    def total_issues(self) -> int:
        return (
            self.paragraphs_missing_bidi
            + self.paragraphs_out_of_order_ppr
            + self.crushed_line_spacing_count
            + self.tables_missing_bidi_visual
            + self.tables_negative_indent
            + self.tables_overflowing_page
        )

    def to_dict(self) -> dict[str, int]:
        data = asdict(self)
        data["total_issues"] = self.total_issues
        return data


def is_ppr_order_valid(p_pr: Any) -> bool:
    """Return True if ``<w:pPr>`` child tags follow ECMA-376 CT_PPr schema order."""
    if p_pr is None:
        return True
    ranks = [_PPR_RANK.get(child.tag, 999) for child in list(p_pr)]
    return ranks == sorted(ranks)


def sort_ppr_children(p_pr: Any) -> bool:
    """Reorder ``<w:pPr>`` children to strictly match ECMA-376 CT_PPr order.

    Returns True if any child element was reordered.
    """
    if p_pr is None:
        return False
    children = list(p_pr)
    ranks = [_PPR_RANK.get(el.tag, 999) for el in children]
    if ranks == sorted(ranks):
        return False
    for child in children:
        p_pr.remove(child)
    children.sort(key=lambda el: _PPR_RANK.get(el.tag, 999))
    for child in children:
        p_pr.append(child)
    return True


def style_run_arabic(
    run: Any,
    *,
    font_name: str = "Arial",
    size_pt: float | None = None,
    bold: bool | None = None,
    color_hex: str | None = None,
    underline: bool | None = None,
) -> None:
    """Apply complete Complex-Script (CS) + RTL OpenXML styling to a run."""
    if bold is not None:
        run.bold = bold
    if underline is not None:
        run.underline = underline
    if font_name:
        run.font.name = font_name
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if color_hex is not None:
        run.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))

    r_pr = run._r.get_or_add_rPr()

    if font_name:
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        for attr in ("ascii", "hAnsi", "cs"):
            r_fonts.set(qn(f"w:{attr}"), font_name)

    if size_pt is not None:
        half_pt = str(int(round(size_pt * 2)))
        sz_cs = r_pr.find(qn("w:szCs"))
        if sz_cs is None:
            sz_cs = OxmlElement("w:szCs")
            r_pr.append(sz_cs)
        sz_cs.set(qn("w:val"), half_pt)

    if bold is True:
        _ensure_toggle_enabled(r_pr, "w:bCs")
    elif bold is False:
        for old_bcs in r_pr.findall(qn("w:bCs")):
            r_pr.remove(old_bcs)

    _ensure_toggle_enabled(r_pr, "w:rtl")
    sort_rpr_children(r_pr)


def set_paragraph_rtl(
    paragraph: Any,
    *,
    align: str | None = None,
    line_pt: float | None = None,
    before_pt: float | None = None,
    after_pt: float | None = None,
) -> None:
    """Enforce ``<w:bidi/>``, optional alignment/spacing, and valid CT_PPr ordering.

    Note: Under ECMA-376 when ``<w:bidi/>`` is active, logical start (right edge)
    maps to ``left`` or ``lowKashida``; passing ``align="right"`` is normalized
    automatically to ``left`` unless ``center`` or ``both`` is requested.
    """
    p_pr = paragraph._p.get_or_add_pPr()
    _ensure_toggle_enabled(p_pr, "w:bidi")

    if align is not None:
        for old_jc in p_pr.findall(qn("w:jc")):
            p_pr.remove(old_jc)
        jc = OxmlElement("w:jc")
        if align == "right":
            jc_val = "left"  # Under <w:bidi/>, ECMA-376 logical start (visual right) is 'left'
        elif align == "left":
            jc_val = "right"  # Under <w:bidi/>, visual left (logical end) is 'right'
        else:
            jc_val = align
        jc.set(qn("w:val"), jc_val)
        p_pr.append(jc)

    if line_pt is not None or before_pt is not None or after_pt is not None:
        sp = p_pr.find(qn("w:spacing"))
        if sp is None:
            sp = OxmlElement("w:spacing")
            p_pr.append(sp)
        if before_pt is not None:
            sp.set(qn("w:before"), str(int(round(before_pt * 20))))
        if after_pt is not None:
            sp.set(qn("w:after"), str(int(round(after_pt * 20))))
        if line_pt is not None:
            sp.set(qn("w:line"), str(int(round(line_pt * 20))))
            sp.set(qn("w:lineRule"), "atLeast")

    sort_ppr_children(p_pr)


def unique_row_cells(row: Any) -> list[Any]:
    """Return unique physical ``_tc`` cells in a table row (safe for merged gridSpan/vMerge cells)."""
    seen: set[int] = set()
    unique: list[Any] = []
    for cell in row.cells:
        tc_id = id(cell._tc)
        if tc_id not in seen:
            seen.add(tc_id)
            unique.append(cell)
    return unique


def unique_row_cells_indexed(row: Any) -> list[tuple[int, Any]]:
    """Return ``(column_index, cell)`` pairs for unique physical ``_tc`` cells in a row."""
    seen: set[int] = set()
    unique: list[tuple[int, Any]] = []
    for idx, cell in enumerate(row.cells):
        tc_id = id(cell._tc)
        if tc_id not in seen:
            seen.add(tc_id)
            unique.append((idx, cell))
    return unique


def strip_cell_numbering(cell: Any) -> int:
    """Remove ``<w:numPr>``, ``<w:pStyle>``, and hanging ``<w:ind>`` from narrow serial cells.

    Prevents Word from rendering doubled or clipped numbers (e.g. ``1. ١``) in serial columns.
    Returns the number of XML elements removed.
    """
    removed = 0
    for paragraph in cell.paragraphs:
        p_pr = paragraph._p.find(qn("w:pPr"))
        if p_pr is None:
            continue
        for tag in ("w:numPr", "w:pStyle", "w:ind"):
            for el in p_pr.findall(qn(tag)):
                p_pr.remove(el)
                removed += 1
        sort_ppr_children(p_pr)
    return removed


def set_cell_text_rtl(
    cell: Any,
    text: str,
    *,
    font_name: str | None = None,
    size_pt: float | None = None,
    bold: bool | None = None,
    align: str | None = "center",
    eastern_digits: bool = True,
) -> None:
    """Replace a table cell's text with cleanly styled RTL Arabic text."""
    for extra in list(cell.paragraphs[1:]):
        el = extra._p
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)

    paragraph = cell.paragraphs[0]
    resolved_font = font_name
    resolved_size = size_pt
    resolved_bold = bold

    if paragraph.runs:
        first_run = paragraph.runs[0]
        if resolved_size is None and first_run.font.size is not None:
            resolved_size = float(first_run.font.size.pt)
        if resolved_bold is None:
            resolved_bold = bool(first_run.bold)
        if resolved_font is None and first_run.font.name:
            resolved_font = str(first_run.font.name)

    if resolved_font is None:
        resolved_font = "Arial"

    if resolved_size is None:
        resolved_size = 10.0
    if resolved_bold is None:
        resolved_bold = False

    paragraph.text = ""
    set_paragraph_rtl(paragraph, align=align, before_pt=1.0, after_pt=1.0)
    final_text = to_eastern_digits(text) if eastern_digits else text
    run = paragraph.add_run(final_text)
    style_run_arabic(
        run,
        font_name=resolved_font,
        size_pt=resolved_size,
        bold=resolved_bold,
    )
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def _printable_width_twips(doc: Any) -> int:
    """Compute printable width of section 0 in twips (1 inch = 1440 twips)."""
    if not doc.sections:
        return 9921  # ~175 mm fallback
    sec = doc.sections[0]
    page_w = int(round(sec.page_width.twips)) if sec.page_width else 11906
    left_m = int(round(sec.left_margin.twips)) if sec.left_margin else 1134
    right_m = int(round(sec.right_margin.twips)) if sec.right_margin else 1134
    return max(2000, page_w - left_m - right_m)


def inspect_docx_rtl_issues(
    docx_source: str | Path | Any,
    *,
    min_exact_line_dxa: int = 280,
) -> DocxRtlAudit:
    """Inspect a DOCX path or ``python-docx`` Document for RTL and OpenXML layout issues."""
    doc = docx.Document(str(docx_source)) if isinstance(docx_source, (str, Path)) else docx_source

    paragraphs_total = 0
    missing_bidi = 0
    out_of_order = 0
    crushed_spacing = 0

    def _audit_paragraph(p: Any) -> None:
        nonlocal paragraphs_total, missing_bidi, out_of_order, crushed_spacing
        paragraphs_total += 1
        p_pr = p._p.find(qn("w:pPr"))
        text = (p.text or "").strip()
        if text and not _is_toggle_enabled(p_pr, "w:bidi"):
            missing_bidi += 1
        if p_pr is not None:
            if not is_ppr_order_valid(p_pr):
                out_of_order += 1
            sp = p_pr.find(qn("w:spacing"))
            if sp is not None and sp.get(qn("w:lineRule")) == "exact":
                raw_line = sp.get(qn("w:line"))
                if raw_line and raw_line.isdigit() and int(raw_line) < min_exact_line_dxa:
                    crushed_spacing += 1

    for p in doc.paragraphs:
        _audit_paragraph(p)

    avail_twips = _printable_width_twips(doc)
    tables_total = len(doc.tables)
    missing_bidi_visual = 0
    negative_indent = 0
    overflowing_tables = 0

    for tbl in doc.tables:
        tbl_pr = tbl._tbl.tblPr
        if not _is_toggle_enabled(tbl_pr, "w:bidiVisual"):
            missing_bidi_visual += 1
        if tbl_pr is not None:
            for ind in tbl_pr.findall(qn("w:tblInd")):
                w_val = ind.get(qn("w:w"))
                if w_val is not None:
                    try:
                        if int(w_val) < 0:
                            negative_indent += 1
                            break
                    except ValueError:
                        pass
        tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
        if tbl_grid is not None:
            col_ws = []
            for gc in tbl_grid.findall(qn("w:gridCol")):
                w_attr = gc.get(qn("w:w"))
                if w_attr and w_attr.isdigit():
                    col_ws.append(int(w_attr))
            if col_ws and sum(col_ws) > avail_twips + 400:
                overflowing_tables += 1

        seen_table_tcs: set[int] = set()
        for row in tbl.rows:
            for cell in unique_row_cells(row):
                tc_id = id(cell._tc)
                if tc_id in seen_table_tcs:
                    continue
                seen_table_tcs.add(tc_id)
                for p in cell.paragraphs:
                    _audit_paragraph(p)

    return DocxRtlAudit(
        paragraphs_total=paragraphs_total,
        paragraphs_missing_bidi=missing_bidi,
        paragraphs_out_of_order_ppr=out_of_order,
        crushed_line_spacing_count=crushed_spacing,
        tables_total=tables_total,
        tables_missing_bidi_visual=missing_bidi_visual,
        tables_negative_indent=negative_indent,
        tables_overflowing_page=overflowing_tables,
    )
