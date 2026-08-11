"""Exact oil nomenclature discovery, aggregation, and guarded cell updates."""

from __future__ import annotations

import re
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from input_workbook import open_input_workbook
from csv_safety import decode_excel_safe_identifier


_VISUAL_CYRILLIC_TO_LATIN = str.maketrans({
    "А": "A", "В": "B", "С": "C", "Е": "E", "Н": "H", "К": "K",
    "М": "M", "О": "O", "Р": "P", "Т": "T", "Х": "X", "І": "I",
})
_OIL_ALIASES = {
    "M8B": "M8B",
    "5W30": "5W30",
    "5W40": "5W40",
    "10W40": "10W40",
    "15W40": "15W40",
}
_OIL_PATTERN = re.compile(r"^(?:\d{1,2}W\d{2}|M\d+[A-Z0-9]*)$")


def normalized_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().casefold()


def canonical_vehicle_header(value: object) -> str:
    """Normalize explicit Latin/Cyrillic homoglyphs in vehicle headers."""
    return normalized_text(value).translate(str.maketrans({
        "a": "а", "b": "в", "c": "с", "e": "е", "h": "н", "k": "к",
        "m": "м", "o": "о", "p": "р", "t": "т", "x": "х",
    }))


def normalize_oil_nomenclature(value: object) -> str | None:
    """Return an explicit canonical oil name; never use approximate matching."""
    if value is None:
        return None
    text = str(value).strip().upper().replace("\u00a0", " ").replace("\u202f", " ")
    text = text.translate(_VISUAL_CYRILLIC_TO_LATIN)
    text = re.sub(r"^SAE\s*", "", text)
    text = re.sub(r"[\s‐‑‒–—―−﹘﹣－-]+", "", text)
    canonical = _OIL_ALIASES.get(text, text)
    return canonical if _OIL_PATTERN.fullmatch(canonical) else None


def find_oil_target_columns(ws, search_rows: int = 15) -> dict[str, object]:
    totals_phrases = {
        "received": "отримано масла",
        "used": "витрачено масла",
        "balance": "залишок масла",
    }
    totals: dict[str, int] = {}
    nomenclatures: dict[str, int] = {}
    for row in ws.iter_rows(min_row=1, max_row=min(search_rows, ws.max_row)):
        for cell in row:
            text = normalized_text(cell.value)
            for key, phrase in totals_phrases.items():
                if phrase in text:
                    totals[key] = cell.column
            oil = normalize_oil_nomenclature(cell.value)
            if oil:
                if oil in nomenclatures and nomenclatures[oil] != cell.column:
                    raise ValueError(f"Неоднозначна колонка масла {oil}")
                nomenclatures[oil] = cell.column
    missing = [key for key in ("received", "used", "balance") if key not in totals]
    if missing:
        raise ValueError(f"Не знайдено заголовки масел: {', '.join(missing)}")
    return {**totals, "nomenclatures": nomenclatures}


def find_source_oil_header(ws) -> tuple[int, int, list[tuple[int, str, str]]] | None:
    vehicle_aliases = {"номер", "номер машини"}
    max_scan_row = min(ws.max_row, 50)
    for first_row in range(1, max_scan_row + 1):
        for height in (1, 2):
            if first_row + height - 1 > max_scan_row:
                continue
            vehicle_columns = []
            oils = []
            for column in range(1, ws.max_column + 1):
                values = [ws.cell(row, column).value for row in range(first_row, first_row + height)]
                fragments = [canonical_vehicle_header(value) for value in values if value not in (None, "")]
                combined = canonical_vehicle_header(" ".join(fragments))
                if any(fragment in vehicle_aliases for fragment in fragments) or combined in vehicle_aliases:
                    vehicle_columns.append(column)
                for value in reversed(values):
                    oil = normalize_oil_nomenclature(value)
                    if oil:
                        oils.append((column, str(value).strip(), oil))
                        break
            if len(vehicle_columns) > 1:
                raise ValueError(f"Неоднозначна колонка номера для масел на аркуші {ws.title!r}")
            if len(vehicle_columns) == 1 and oils:
                return first_row + height - 1, vehicle_columns[0], oils
    return None


def target_identifier_rows(blocks) -> dict[str, list[int]]:
    rows: dict[str, set[int]] = defaultdict(set)
    for block in blocks:
        identifiers = getattr(block, "vehicles", None) or getattr(block, "identifiers", {})
        for identifier, candidates in identifiers.items():
            rows[identifier].update(candidates)
    return {identifier: sorted(candidates) for identifier, candidates in rows.items()}


def build_oil_operations(source_path: Path, source_kind: str, blocks, target_oil_columns: dict[str, object]) -> list[dict[str, object]]:
    workbook = open_input_workbook(source_path, data_only=True)
    operations: list[dict[str, object]] = []
    target_rows = target_identifier_rows(blocks)
    nomenclature_columns = target_oil_columns["nomenclatures"]
    try:
        for ws in workbook.worksheets:
            header = find_source_oil_header(ws)
            if header is None:
                continue
            header_row, vehicle_column, oil_columns = header
            for row in range(header_row + 1, ws.max_row + 1):
                raw_identifier = ws.cell(row, vehicle_column).value
                try:
                    identifier = normalize_identifier(raw_identifier)
                except IdentifierNormalizationError:
                    identifier = ""
                for oil_column, original_oil, oil in oil_columns:
                    amount = ws.cell(row, oil_column).value
                    if isinstance(amount, bool) or not isinstance(amount, (int, float)) or amount == 0:
                        if amount not in (None, "", 0):
                            operations.append({
                                "operation": "oil", "source": f"{source_kind}: {source_path.name} / {ws.title}",
                                "source_type": source_kind.upper(), "source_file": str(source_path.resolve()),
                                "source_sheet": ws.title, "source_row": row,
                                "vehicle_number": str(raw_identifier or "").strip(), "fuel_type": original_oil,
                                "oil_nomenclature": oil, "amount": amount, "detected_block_name": "",
                                "detected_target_row": "", "detected_target_column": "", "target_cell": "",
                                "status": "invalid_amount",
                            })
                        continue
                    candidates = target_rows.get(identifier, []) if identifier else []
                    if not identifier:
                        status = "vehicle_number_missing"
                    elif not candidates:
                        status = "vehicle_not_found"
                    elif len(candidates) > 1:
                        status = "vehicle_ambiguous"
                    elif oil not in nomenclature_columns:
                        status = "oil_column_not_found"
                    else:
                        status = "oil_planned"
                    target_row = candidates[0] if len(candidates) == 1 else None
                    target_column = nomenclature_columns.get(oil)
                    operations.append({
                        "operation": "oil",
                        "source": f"{source_kind}: {source_path.name} / {ws.title}",
                        "source_type": source_kind.upper(),
                        "source_file": str(source_path.resolve()),
                        "source_sheet": ws.title,
                        "source_row": row,
                        "vehicle_number": str(raw_identifier or "").strip(),
                        "fuel_type": original_oil,
                        "oil_nomenclature": oil,
                        "amount": amount,
                        "detected_block_name": "",
                        "detected_target_row": target_row or "",
                        "detected_target_column": get_column_letter(target_column) if target_column else "",
                        "target_cell": f"{get_column_letter(target_column)}{target_row}" if target_column and target_row else "",
                        "status": status,
                    })
    finally:
        workbook.close()
    return operations


def aggregate_oil_operations(rows: list[dict[str, object]]) -> tuple[dict[tuple[str, str], dict[str, object]], dict[str, float]]:
    by_oil: dict[tuple[str, str], dict[str, object]] = {}
    totals: dict[str, float] = defaultdict(float)
    for row in rows:
        if row.get("operation") != "oil" or row.get("status") not in {"oil_planned", "oil_column_not_found"}:
            continue
        try:
            identifier = normalize_identifier(decode_excel_safe_identifier(row.get("vehicle_number")))
        except IdentifierNormalizationError:
            continue
        oil = str(row.get("oil_nomenclature") or "")
        amount = float(row.get("amount") or 0)
        target_row = str(row.get("detected_target_row") or "")
        if not oil or not target_row.isdigit():
            continue
        key = (identifier, oil)
        item = by_oil.setdefault(key, {
            "vehicle_identifier": identifier,
            "oil_nomenclature": oil,
            "amount": 0.0,
            "target_rows": set(),
            "statuses": set(),
        })
        item["amount"] += amount
        item["target_rows"].add(int(target_row))
        item["statuses"].add(row["status"])
        totals[identifier] += amount
    return by_oil, dict(totals)


def apply_guarded_value(cell, amount: float) -> tuple[str, object, object, bool]:
    new_value = int(amount) if float(amount).is_integer() else amount
    old_value = cell.value
    if cell.data_type == "f" or (isinstance(old_value, str) and old_value.startswith("=")):
        return "protected_formula", old_value, new_value, False
    try:
        numeric_old = Decimal(str(old_value).strip().replace(",", ".")) if old_value not in (None, "") else Decimal(0)
    except (InvalidOperation, ValueError):
        numeric_old = None
    if old_value in (None, "") or numeric_old == 0:
        changed = old_value != new_value
        cell.value = new_value
        return "written", old_value, new_value, changed
    if numeric_old == Decimal(str(new_value)):
        return "already_correct", old_value, new_value, False
    return "conflict_nonzero", old_value, new_value, False
