"""Tests for high-level heal_docx, CLI, and progressive A4 page-budget compaction."""

from __future__ import annotations

import json
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from arabic_docx_healer.budget import count_pdf_pages, enforce_page_budget, shrink_docx_geometry
from arabic_docx_healer.healer import HealConfig, heal_docx, main


def test_heal_docx_end_to_end_and_cli(tmp_path: Path, capsys: object) -> None:
    src = tmp_path / "raw.docx"
    dst = tmp_path / "healed.docx"

    doc = docx.Document()
    p = doc.add_paragraph("إجمالي 2026 على https://nisronix.com/v2")
    p_pr = p._p.get_or_add_pPr()
    p_pr.append(OxmlElement("w:rPr"))
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), "140")
    sp.set(qn("w:lineRule"), "exact")
    p_pr.append(sp)

    tbl = doc.add_table(rows=2, cols=3)
    tbl.rows[0].cells[0].text = "م"
    tbl.rows[0].cells[1].text = "الوصف"
    tbl.rows[0].cells[2].text = "القيمة"
    tbl.rows[1].cells[0].text = "1"
    tbl.rows[1].cells[1].text = "مشروع 2026"
    tbl.rows[1].cells[2].text = "500"
    doc.save(str(src))

    report = heal_docx(
        src,
        dst,
        config=HealConfig(font_name="Arial", convert_eastern_digits=True),
    )
    assert report.before.total_issues > 0
    assert report.after.total_issues == 0

    reopened = docx.Document(str(dst))
    assert "٢٠٢٦" in reopened.paragraphs[0].text
    assert "https://nisronix.com/v2" in reopened.paragraphs[0].text
    assert reopened.tables[0].rows[1].cells[2].text == "٥٠٠"

    # CLI audit-only smoke test
    cli_out = tmp_path / "cli_healed.docx"
    assert main([str(src), "-o", str(cli_out), "--eastern-digits", "--font", "Arial"]) == 0
    assert cli_out.is_file()
    assert main([str(cli_out), "--audit-only"]) == 0
    captured = capsys.readouterr()  # type: ignore[attr-defined]
    lines = [chunk for chunk in captured.out.strip().split("\n}\n") if chunk.strip()]
    last_json = json.loads(lines[-1] if lines[-1].endswith("}") else lines[-1] + "\n}")
    assert last_json["total_issues"] == 0


def test_shrink_docx_geometry_and_closed_loop_budget(tmp_path: Path) -> None:
    src = tmp_path / "long.docx"
    doc = docx.Document()
    for i in range(6):
        doc.add_paragraph(f"فقرة اختبارية رقم {i + 1} لضبط ميزانية الصفحة الواحدة")
    doc.save(str(src))

    compact = shrink_docx_geometry(src, pass_level=3, output_path=tmp_path / "compact.docx")
    c_doc = docx.Document(str(compact))
    # Verify A4 geometry and lineRule="atLeast" (never crushed exact)
    assert round(c_doc.sections[0].page_width.mm) == 210
    assert round(c_doc.sections[0].page_height.mm) == 297
    sp = c_doc.paragraphs[0]._p.find(qn("w:pPr")).find(qn("w:spacing"))
    assert sp.get(qn("w:lineRule")) == "atLeast"

    # Minimal synthetic PDF generator to test count_pdf_pages and closed-loop controller
    calls = {"count": 0}

    def fake_render(docx_p: Path, pdf_p: Path) -> Path:
        calls["count"] += 1
        pages = 2 if calls["count"] < 3 else 1
        body = b"%PDF-1.4\n" + (b"1 0 obj << /Type /Page >> endobj\n" * pages)
        pdf_p.write_bytes(body)
        return pdf_p

    result = enforce_page_budget(src, render_pdf_fn=fake_render, max_pages=1, max_passes=4)
    assert result.success is True
    assert result.page_count == 1
    assert result.passes_applied == 2
    assert result.pdf_path is not None
    assert count_pdf_pages(result.pdf_path) == 1


def test_heal_docx_protects_url_split_across_formatted_runs(tmp_path: Path) -> None:
    """Regression test: visible URL '/v2' stays ASCII even when only '2' is bold in its own run."""
    src = tmp_path / "split_url.docx"
    dst = tmp_path / "split_url_healed.docx"

    doc = docx.Document()
    p = doc.add_paragraph()
    p.add_run("تقرير عام 2026 على الرابط https://nisronix.com/v")
    bold_digit = p.add_run("2")
    bold_digit.bold = True
    p.add_run(" — المرجع 99")

    tbl = doc.add_table(rows=1, cols=1)
    cell_p = tbl.rows[0].cells[0].paragraphs[0]
    cell_p.add_run("البريد dev")
    bold_cell_digit = cell_p.add_run("7")
    bold_cell_digit.bold = True
    cell_p.add_run("@nisronix.com عدد 12")
    doc.save(str(src))

    heal_docx(
        src,
        dst,
        config=HealConfig(convert_eastern_digits=True, protect_technical_tokens=True),
    )

    reopened = docx.Document(str(dst))
    healed_p = reopened.paragraphs[0]
    assert healed_p.text == "تقرير عام ٢٠٢٦ على الرابط https://nisronix.com/v2 — المرجع ٩٩"
    assert healed_p.runs[1].text == "2"
    assert healed_p.runs[1].bold is True

    healed_cell_p = reopened.tables[0].rows[0].cells[0].paragraphs[0]
    assert healed_cell_p.text == "البريد dev7@nisronix.com عدد ١٢"
    assert healed_cell_p.runs[1].text == "7"
    assert healed_cell_p.runs[1].bold is True
