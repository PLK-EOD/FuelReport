"""Excel-safe CSV boundaries for accounting identifiers."""

from __future__ import annotations

import re
from collections.abc import Iterable, Mapping


_CONTROLLED_TEXT_FORMULA = re.compile(r'^="((?:[^"]|"")*)"$')


def excel_safe_identifier(value: object) -> str:
    """Encode an identifier as a controlled constant-text Excel formula."""
    if value is None or value == "":
        return ""
    text = str(value)
    return f'="{text.replace(chr(34), chr(34) * 2)}"'


def decode_excel_safe_identifier(value: object) -> str:
    """Decode only formulas emitted by :func:`excel_safe_identifier`."""
    text = "" if value is None else str(value)
    match = _CONTROLLED_TEXT_FORMULA.fullmatch(text)
    return match.group(1).replace('""', '"') if match else text


def protect_identifier_fields(rows: Iterable[Mapping[str, object]], fields: set[str]) -> list[dict[str, object]]:
    protected = []
    for row in rows:
        exported = dict(row)
        for field in fields:
            if field in exported:
                exported[field] = excel_safe_identifier(exported[field])
        protected.append(exported)
    return protected
