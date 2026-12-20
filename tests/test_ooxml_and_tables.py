"""Tests for ECMA-376 OpenXML RTL repair, merged-cell safety, and table geometry."""

from __future__ import annotations

from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from arabic_docx_healer.ooxml import (
    inspect_docx_rtl_issues,
    is_ppr_order_valid,
    set_cell_text_rtl,
    set_paragraph_rtl,
    sort_ppr_children,
    unique_row_cells,
    unique_row_cells_indexed,
)
from arabic_docx_healer.tables import fix_crushed_line_spacing, heal_table_rtl_and_widths


def _make_broken_arabic_docx(path: Path) -> Path:
    doc = docx.Document()

    # 1. Paragraph with missing <w:bidi/>, out-of-order <w:pPr> (<w:rPr> before <w:spacing>),
    #    and crushed exact line spacing (120 dxa = 6pt)
    p1 = doc.add_paragraph("تقرير مالي ربع سنوي لعام 2026")
    p_pr = p1._p.get_or_add_pPr()
    p_pr.append(OxmlElement("w:rPr"))
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), "120")
    sp.set(qn("w:lineRule"), "exact")
    p_pr.append(sp)
    assert not is_ppr_order_valid(p_pr)

    # 2. Table missing <w:bidiVisual/>, with negative <w:tblInd>, overflowing gridCol widths,
    #    merged header cells, and <w:numPr> on a serial column ("م")
    tbl = doc.add_table(rows=3, cols=4)
    tbl_pr = tbl._tbl.tblPr
    neg_ind = OxmlElement("w:tblInd")
    neg_ind.set(qn("w:w"), "-960")
    neg_ind.set(qn("w:type"), "dxa")
    tbl_pr.append(neg_ind)

    # Force overflowing grid widths (4 * 4500 = 18000 twips > ~9360 printable width)
    tbl_grid = tbl._tbl.find(qn("w:tblGrid"))
    assert tbl_grid is not None
    for gc in tbl_grid.findall(qn("w:gridCol")):
        gc.set(qn("w:w"), "4500")

    headers = ["م", "البند", "الكمية", "الملاحظات"]
    for idx, text in enumerate(headers):
        tbl.rows[0].cells[idx].text = text

    tbl.rows[1].cells[0].text = "1"
    # Inject broken numPr + ind into serial cell
    s_ppr = tbl.rows[1].cells[0].paragraphs[0]._p.get_or_add_pPr()
    s_ppr.append(OxmlElement("w:numPr"))
    s_ppr.append(OxmlElement("w:ind"))

    # Merge two cells in row 2 to test unique_row_cells
    tbl.rows[2].cells[1].merge(tbl.rows[2].cells[2])
    tbl.rows[2].cells[0].text = "2"
    tbl.rows[2].cells[1].text = "خلية مدمجة"

    doc.save(str(path))
    return path


def test_sort_ppr_children_restores_ecma376_order() -> None:
    doc = docx.Document()
    p = doc.add_paragraph("اختبار")
    p_pr = p._p.get_or_add_pPr()
    p_pr.append(OxmlElement("w:rPr"))
    p_pr.append(OxmlElement("w:jc"))
    p_pr.append(OxmlElement("w:bidi"))
    assert not is_ppr_order_valid(p_pr)

    changed = sort_ppr_children(p_pr)
    assert changed is True
    assert is_ppr_order_valid(p_pr)
    assert list(p_pr)[-1].tag == qn("w:rPr")


def test_audit_and_heal_tables_and_spacing(tmp_path: Path) -> None:
    src = _make_broken_arabic_docx(tmp_path / "broken.docx")
    before = inspect_docx_rtl_issues(src)
    assert before.paragraphs_missing_bidi >= 1
    assert before.paragraphs_out_of_order_ppr >= 1
    assert before.crushed_line_spacing_count >= 1
    assert before.tables_missing_bidi_visual == 1
    assert before.tables_negative_indent == 1
    assert before.tables_overflowing_page == 1

    doc = docx.Document(str(src))
    assert len(unique_row_cells(doc.tables[0].rows[2])) == 3
    assert [i for i, _ in unique_row_cells_indexed(doc.tables[0].rows[2])] == [0, 1, 3]

    fixed_spacing = fix_crushed_line_spacing(doc)
    assert fixed_spacing >= 1

    stats = heal_table_rtl_and_widths(doc)
    assert stats["bidi_visual_added"] == 1
    assert stats["negative_indents_removed"] == 1
    assert stats["tables_rescaled"] == 1
    assert stats["serial_cells_cleaned"] >= 2

    for p in doc.paragraphs:
        set_paragraph_rtl(p, align="right")
    set_cell_text_rtl(doc.tables[0].rows[1].cells[1], "بند 2026", size_pt=10.5, bold=True)
    assert doc.tables[0].rows[1].cells[1].text == "بند ٢٠٢٦"

    out = tmp_path / "fixed.docx"
    doc.save(str(out))
    after = inspect_docx_rtl_issues(out)
    assert after.paragraphs_out_of_order_ppr == 0
    assert after.crushed_line_spacing_count == 0
    assert after.tables_missing_bidi_visual == 0
    assert after.tables_negative_indent == 0
    assert after.tables_overflowing_page == 0
