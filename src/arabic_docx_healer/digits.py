"""Safe Arabic-Indic digit conversion and technical-value protection.

Converts Western ASCII digits (0-9) to Eastern Arabic-Indic digits (٠-٩) or vice versa
while automatically protecting URLs, email addresses, UUIDs, IPv4 addresses, and file paths.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from typing import Any

_EASTERN_TRANS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
_WESTERN_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

_TECHNICAL_VALUE_RE = re.compile(
    r"(?:"
    r"\.(?:pdf|docx?|xlsx?|xlsm|csv|png|jpe?g|tiff?|gif|txt|zip|json|md|xml|yaml|yml)$"
    r"|^(?:https?://|ftp://|file://|/api/|\\|[A-Za-z]:\\)"
    r"|^\d{1,3}(?:\.\d{1,3}){3}(?::\d+)?$"
    r"|^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
    r"|^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
    r")",
    re.IGNORECASE,
)

# Inline tokens inside a longer Arabic sentence that must remain ASCII digits
_INLINE_PROTECTED_RE = re.compile(
    r"((?:https?|ftp|file)://\S+"
    r"|/api/\S+"
    r"|\\\\[^\s]+"
    r"|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
    r"|[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}"
    r"|\b\d{1,3}(?:\.\d{1,3}){3}(?::\d+)?\b"
    r"|[A-Za-z]:\\[^\s]+"
    r"|\b[\w.-]+\.(?:pdf|docx?|xlsx?|xlsm|csv|json|xml|yaml|yml|txt|md|zip|png|jpe?g|tiff?|gif)\b)",
    re.IGNORECASE,
)


def is_protected_technical_value(text: str) -> bool:
    """Return True if the entire string is a technical identifier (URL, email, UUID, IP, path)."""
    stripped = text.strip()
    if not stripped or any(ch.isspace() for ch in stripped):
        return False
    return bool(_TECHNICAL_VALUE_RE.search(stripped))


def to_eastern_digits(value: Any, *, protect_technical: bool = True) -> str:
    """Convert ASCII digits (0-9) to Eastern Arabic-Indic digits (٠-٩).

    When ``protect_technical=True`` (default), URLs, emails, UUIDs, IPv4 addresses,
    file paths, and filenames are kept intact in ASCII digits even inside mixed text.
    """
    if value is None:
        return ""
    text = str(value)
    if not text:
        return ""
    if not protect_technical:
        return text.translate(_EASTERN_TRANS)
    if is_protected_technical_value(text):
        return text

    parts = _INLINE_PROTECTED_RE.split(text)
    out: list[str] = []
    for idx, part in enumerate(parts):
        if idx % 2 == 1:
            # Matched protected inline token
            out.append(part)
        else:
            out.append(part.translate(_EASTERN_TRANS))
    return "".join(out)


def to_western_digits(value: Any) -> str:
    """Convert Eastern Arabic-Indic digits (٠-٩) back to Western ASCII digits (0-9)."""
    if value is None:
        return ""
    return str(value).translate(_WESTERN_TRANS)


def localize_value(
    value: Any,
    *,
    label_map: Mapping[str, str] | None = None,
    eastern_digits: bool = True,
    protect_technical: bool = True,
) -> str:
    """Localize a tabular or report value using an optional user-supplied label map.

    Lookup is case-insensitive on stripped keys; unmapped values are preserved and
    optionally converted to Eastern Arabic-Indic digits safely.
    """
    if value is None:
        return ""
    text = str(value)
    stripped = text.strip()
    if not stripped:
        return ""
    if protect_technical and is_protected_technical_value(stripped):
        return stripped

    mapped = text
    if label_map:
        lowered = {k.strip().lower(): v for k, v in label_map.items()}
        if stripped.lower() in lowered:
            mapped = lowered[stripped.lower()]

    if eastern_digits:
        return to_eastern_digits(mapped, protect_technical=protect_technical)
    return mapped
