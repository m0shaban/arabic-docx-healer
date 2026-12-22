"""arabic-docx-healer: Production ECMA-376 OpenXML RTL layout healer for Arabic DOCX files."""

from __future__ import annotations

from .budget import (
    PageBudgetResult,
    count_pdf_pages,
    enforce_page_budget,
    shrink_docx_geometry,
)
from .digits import (
    convert_runs_to_eastern_digits,
    is_protected_technical_value,
    localize_value,
    to_eastern_digits,
    to_western_digits,
)
from .healer import HealConfig, HealReport, heal_docx
from .ooxml import (
    DocxRtlAudit,
    inspect_docx_rtl_issues,
    set_cell_text_rtl,
    set_paragraph_rtl,
    sort_ppr_children,
    strip_cell_numbering,
    style_run_arabic,
    unique_row_cells,
    unique_row_cells_indexed,
)
from .tables import fix_crushed_line_spacing, heal_table_rtl_and_widths

__version__ = "0.1.2"

__all__ = [
    "__version__",
    "DocxRtlAudit",
    "HealConfig",
    "HealReport",
    "PageBudgetResult",
    "convert_runs_to_eastern_digits",
    "count_pdf_pages",
    "enforce_page_budget",
    "fix_crushed_line_spacing",
    "heal_docx",
    "heal_table_rtl_and_widths",
    "inspect_docx_rtl_issues",
    "is_protected_technical_value",
    "localize_value",
    "set_cell_text_rtl",
    "set_paragraph_rtl",
    "shrink_docx_geometry",
    "sort_ppr_children",
    "strip_cell_numbering",
    "style_run_arabic",
    "to_eastern_digits",
    "to_western_digits",
    "unique_row_cells",
    "unique_row_cells_indexed",
]
