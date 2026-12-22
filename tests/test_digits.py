"""Tests for safe Eastern/Western Arabic-Indic digit conversion and localization."""

from __future__ import annotations

from arabic_docx_healer.digits import (
    convert_runs_to_eastern_digits,
    is_protected_technical_value,
    localize_value,
    to_eastern_digits,
    to_western_digits,
)


def test_is_protected_technical_value() -> None:
    assert is_protected_technical_value("https://nisronix.com/v2/report?id=42")
    assert is_protected_technical_value("m.shaban@nisronix.com")
    assert is_protected_technical_value("192.168.1.10:8000")
    assert is_protected_technical_value("550e8400-e29b-41d4-a716-446655440000")
    assert is_protected_technical_value(r"D:\exports\report_2026.docx")
    assert is_protected_technical_value("invoice_2026.pdf")
    assert not is_protected_technical_value("تقرير 2026")
    assert not is_protected_technical_value("")


def test_to_eastern_digits_protects_inline_technical_tokens() -> None:
    raw = (
        "فاتورة رقم 105 بتاريخ 2026/12/20 — "
        "الرابط https://nisronix.com/r/2026 والبريد info2@nisronix.com "
        "والخادم 10.0.0.15 والملف summary_2026.pdf"
    )
    converted = to_eastern_digits(raw)
    assert "١٠٥" in converted
    assert "٢٠٢٦/١٢/٢٠" in converted
    assert "https://nisronix.com/r/2026" in converted
    assert "info2@nisronix.com" in converted
    assert "10.0.0.15" in converted
    assert "summary_2026.pdf" in converted


def test_to_eastern_and_western_roundtrip() -> None:
    assert to_eastern_digits("2026-01-09", protect_technical=False) == "٢٠٢٦-٠١-٠٩"
    assert to_western_digits("٢٠٢٦-٠١-٠٩") == "2026-01-09"
    assert to_eastern_digits(None) == ""
    assert to_western_digits(None) == ""


def test_localize_value_with_custom_map() -> None:
    labels = {"Approved": "معتمد - مستوى 2", "pending": "قيد المراجعة"}
    assert localize_value("approved", label_map=labels) == "معتمد - مستوى ٢"
    assert localize_value("PENDING", label_map=labels, eastern_digits=False) == "قيد المراجعة"
    assert localize_value("https://nisronix.com/2026", label_map=labels) == "https://nisronix.com/2026"


def test_convert_runs_to_eastern_digits_protects_cross_run_tokens() -> None:
    runs = [
        "إجمالي 150 — راجع https://nisronix.com/v",
        "2",
        "/docs والبريد info",
        "42",
        "@nisronix.com والملف report_",
        "2026",
        ".pdf والخادم 192.168.",
        "1",
        ".10 بتاريخ 2026/12/22",
    ]
    converted = convert_runs_to_eastern_digits(runs, protect_technical=True)
    assert converted == [
        "إجمالي ١٥٠ — راجع https://nisronix.com/v",
        "2",
        "/docs والبريد info",
        "42",
        "@nisronix.com والملف report_",
        "2026",
        ".pdf والخادم 192.168.",
        "1",
        ".10 بتاريخ ٢٠٢٦/١٢/٢٢",
    ]


def test_convert_runs_to_eastern_digits_respects_none_barriers_and_disabled_protection() -> None:
    # A None barrier (e.g. inline drawing or hyperlink) stops tokens from merging across breaks
    runs_with_barrier: list[str | None] = ["https://nisronix.com/v", None, "2"]
    assert convert_runs_to_eastern_digits(runs_with_barrier, protect_technical=True) == [
        "https://nisronix.com/v",
        None,
        "٢",
    ]

    # When protect_technical=False, digits convert even across split URLs
    assert convert_runs_to_eastern_digits(
        ["https://nisronix.com/v", "2"],
        protect_technical=False,
    ) == ["https://nisronix.com/v", "٢"]
