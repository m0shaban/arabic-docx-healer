"""OpenXML table geometry healing and crushed line-spacing repair for Arabic DOCX files."""

from __future__ import annotations

from typing import Any

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .ooxml import (
    _printable_width_twips,
    sort_ppr_children,
    strip_cell_numbering,
    unique_row_cells,
)

_SERIAL_HEADER_TOKENS: frozenset[str] = frozenset({"م", "م.", "#", "no", "no.", "مسلسل"})


def fix_crushed_line_spacing(
    doc: Any,
    *,
    min_exact_line_dxa: int = 280,
    safe_auto_line_dxa: int = 276,
    skip_dense_tables_min_cols: int = 6,
) -> int:
    """Repair crushed ``w:lineRule="exact"`` spacing that causes vertical Arabic glyph overlap.

    Inspects document styles, body paragraphs, and table cells. Any paragraph with
    ``lineRule="exact"`` and ``w:line < min_exact_line_dxa`` is upgraded to
    ``lineRule="auto"`` with ``w:line=safe_auto_line_dxa``, and ``<w:pPr>`` children
    are re-sorted into strict ECMA-376 order.

    Returns the number of spacing nodes repaired.
    """
    repaired = 0

    def _fix_ppr(p_pr: Any, *, skip_spacing: bool = False) -> None:
        nonlocal repaired
        if p_pr is None:
            return
        if not skip_spacing:
            sp = p_pr.find(qn("w:spacing"))
            if sp is not None and sp.get(qn("w:lineRule")) == "exact":
                raw_line = sp.get(qn("w:line"))
                if raw_line and raw_line.isdigit() and int(raw_line) < min_exact_line_dxa:
                    sp.set(qn("w:lineRule"), "auto")
                    sp.set(qn("w:line"), str(safe_auto_line_dxa))
                    repaired += 1
        sort_ppr_children(p_pr)

    for style in doc.styles:
        el = getattr(style, "_element", None)
        if el is not None:
            _fix_ppr(el.find(qn("w:pPr")), skip_spacing=False)

    for paragraph in doc.paragraphs:
        _fix_ppr(paragraph._p.find(qn("w:pPr")), skip_spacing=False)

    for table in doc.tables:
        dense = len(table.columns) >= skip_dense_tables_min_cols
        for row in table.rows:
            for cell in unique_row_cells(row):
                for paragraph in cell.paragraphs:
                    _fix_ppr(paragraph._p.find(qn("w:pPr")), skip_spacing=dense)

    return repaired


def heal_table_rtl_and_widths(
    doc: Any,
    *,
    center_tables: bool = True,
    strip_negative_indent: bool = True,
    repeat_header_row: bool = True,
    prevent_row_split: bool = True,
    unclip_serial_columns: bool = True,
    force_rescale: bool = False,
    min_col_twips: int = 340,
) -> dict[str, int]:
    """Repair RTL direction, indentation, pagination flags, and column widths on all tables.

    Specifically:
    - Adds ``<w:bidiVisual/>`` so column 0 renders on the right in Word and LibreOffice.
    - Strips negative ``<w:tblInd>`` offsets that push Arabic tables outside page margins.
    - Adds ``<w:tblHeader/>`` on row 0 (for 3+ column tables) and ``<w:cantSplit/>`` per row.
    - Strips ``<w:numPr>`` / hanging indents on narrow serial columns (``م``, ``#``, ``مسلسل``).
    - Auto-scales ``w:tblGrid/w:gridCol``, ``w:tblW``, and cell ``w:tcW`` to fit inside the
      printable page width when overflowing (or always when ``force_rescale=True``).
    """
    avail_twips = _printable_width_twips(doc)
    stats = {
        "tables_processed": 0,
        "bidi_visual_added": 0,
        "negative_indents_removed": 0,
        "tables_rescaled": 0,
        "serial_cells_cleaned": 0,
    }

    for tbl in doc.tables:
        tbl_pr = tbl._tbl.tblPr
        if tbl_pr is None:
            continue
        stats["tables_processed"] += 1

        if tbl_pr.find(qn("w:bidiVisual")) is None:
            tbl_pr.append(OxmlElement("w:bidiVisual"))
            stats["bidi_visual_added"] += 1

        if strip_negative_indent:
            for old_ind in tbl_pr.findall(qn("w:tblInd")):
                w_val = old_ind.get(qn("w:w"))
                is_neg = False
                if w_val is not None:
                    try:
                        is_neg = int(w_val) < 0
                    except ValueError:
                        is_neg = False
                if is_neg:
                    tbl_pr.remove(old_ind)
                    stats["negative_indents_removed"] += 1

        if center_tables:
            for old_jc in tbl_pr.findall(qn("w:jc")):
                tbl_pr.remove(old_jc)
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            tbl_pr.append(jc)

        if len(tbl.columns) >= 3 and tbl.rows:
            if repeat_header_row:
                tr_pr0 = tbl.rows[0]._tr.get_or_add_trPr()
                if tr_pr0.find(qn("w:tblHeader")) is None:
                    tr_pr0.append(OxmlElement("w:tblHeader"))

            if unclip_serial_columns:
                first_hdr = tbl.rows[0].cells[0].text.strip().lower()
                if first_hdr in _SERIAL_HEADER_TOKENS or "مسلسل" in first_hdr:
                    for row in tbl.rows:
                        u_cells = unique_row_cells(row)
                        if len(u_cells) >= 3:
                            stats["serial_cells_cleaned"] += strip_cell_numbering(u_cells[0])

        if prevent_row_split:
            for row in tbl.rows:
                tr_pr = row._tr.get_or_add_trPr()
                if tr_pr.find(qn("w:cantSplit")) is None:
                    tr_pr.append(OxmlElement("w:cantSplit"))

        tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
        if tbl_grid is not None:
            cols = tbl_grid.findall(qn("w:gridCol"))
            col_ws = [int(c.get(qn("w:w")) or 1000) for c in cols]
            total_w = sum(col_ws)
            needs_fit = total_w > 0 and (force_rescale or total_w > avail_twips + 400)
            if needs_fit:
                scale = avail_twips / float(total_w) if force_rescale else min(1.0, avail_twips / float(total_w))
                new_ws = [w if w < 150 else max(min_col_twips, int(round(w * scale))) for w in col_ws]
                for col_el, new_w in zip(cols, new_ws, strict=True):
                    col_el.set(qn("w:w"), str(new_w))

                for old_tw in tbl_pr.findall(qn("w:tblW")):
                    tbl_pr.remove(old_tw)
                tw_el = OxmlElement("w:tblW")
                tw_el.set(qn("w:w"), str(sum(new_ws)))
                tw_el.set(qn("w:type"), "dxa")
                tbl_pr.append(tw_el)

                for row in tbl.rows:
                    u_cells = unique_row_cells(row)
                    if len(u_cells) == len(new_ws):
                        for cell, new_w in zip(u_cells, new_ws, strict=True):
                            tc_pr = cell._tc.get_or_add_tcPr()
                            for old_cw in tc_pr.findall(qn("w:tcW")):
                                tc_pr.remove(old_cw)
                            cw = OxmlElement("w:tcW")
                            cw.set(qn("w:w"), str(new_w))
                            cw.set(qn("w:type"), "dxa")
                            tc_pr.append(cw)
                stats["tables_rescaled"] += 1

    return stats
