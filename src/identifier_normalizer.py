"""Single exact normalizer for vehicle and accounting identifiers."""

from __future__ import annotations

import math
import re
import unicodedata
from datetime import date, datetime


class IdentifierNormalizationError(ValueError):
    """Raised when an Excel value cannot safely be treated as an identifier."""


_CYRILLIC_TO_LATIN = str.maketrans({
    "А": "A", "В": "B", "С": "C", "Е": "E", "Н": "H", "К": "K",
    "М": "M", "О": "O", "Р": "P", "Т": "T", "Х": "X", "І": "I",
})
_HYPHENS = "‐‑‒–—―−﹘﹣－"
_CLASSIC_PLATE = re.compile(r"^(\d{4})-?([ABCEHKMOPTXY])(\d{1,2})$")


def normalize_identifier(value: object) -> str:
    """Return an exact canonical identifier or raise for unsafe Excel values."""
    if value is None:
        raise IdentifierNormalizationError("empty")
    if isinstance(value, (datetime, date)):
        raise IdentifierNormalizationError("date")
    if isinstance(value, bool):
        raise IdentifierNormalizationError("boolean")
    if isinstance(value, float):
        if not math.isfinite(value):
            raise IdentifierNormalizationError("number")
        text = str(int(value)) if value.is_integer() else format(value, ".15g")
    else:
        text = str(value)
    text = text.strip().upper()
    if not text:
        raise IdentifierNormalizationError("empty")
    if text.startswith("="):
        raise IdentifierNormalizationError("formula")
    text = text.replace("\u00a0", " ").replace("\u202f", " ")
    text = text.translate(str.maketrans({character: "-" for character in _HYPHENS}))
    text = text.translate(_CYRILLIC_TO_LATIN)
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"^№", "", text)
    if not text:
        raise IdentifierNormalizationError("empty")
    match = _CLASSIC_PLATE.fullmatch(text)
    if match:
        text = "".join(match.groups())
    if any(unicodedata.category(character) in {"Cf", "Cc", "Cs"} for character in text):
        raise IdentifierNormalizationError("invisible_unicode")
    return text
