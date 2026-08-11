"""Post-process selected source workbooks using existing pipeline outcomes only."""

from __future__ import annotations

import csv
import hashlib
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from csv_safety import decode_excel_safe_identifier, protect_identifier_fields
from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from input_workbook import open_input_workbook


PROCESSED_FIELDS = (
    "source_type", "source_file", "source_sheet", "source_row",
    "identifier_original", "identifier_normalized", "item_type",
    "nomenclature", "amount", "processed_status", "reason",
    "target_sheet", "target_cell",
)

FILLS = {
    "GREEN": PatternFill("solid", fgColor="C6EFCE"),
    "YELLOW": PatternFill("solid", fgColor="FFF2CC"),
    "RED": PatternFill("solid", fgColor="F4CCCC"),
}
SUCCESS = {"written", "already_correct"}
WARNING = {"conflict_nonzero", "protected_formula", "skipped_ambiguous", "skipped_ambiguous_dry_run", "skipped_block_conflict"}


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _identifier(value: object) -> str:
    try:
        return normalize_identifier(decode_excel_safe_identifier(value))
    except IdentifierNormalizationError:
        return ""


def _write_outcomes(write_log: Path):
    fuels = {}
    oil_items = {}
    oil_totals = defaultdict(list)
    with write_log.open("r", encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            operation = row.get("operation", "")
            identifier = _identifier(row.get("vehicle_identifier") or row.get("normalized_identifier"))
            if operation == "write_source_amount":
                key = (row.get("source", "").upper(), identifier, row.get("fuel_type", "").strip())
                fuels[key] = row
            elif operation == "write_oil_nomenclature":
                oil_items[(identifier, row.get("oil_nomenclature", ""))] = row
            elif operation in {"write_oil_total_received", "write_oil_total_used"}:
                oil_totals[identifier].append(row)
    return fuels, oil_items, oil_totals


def _classify(row, fuels, oil_items, oil_totals) -> tuple[str, str, str]:
    dry_status = row.get("status", "")
    identifier = _identifier(row.get("vehicle_number"))
    if row.get("operation") == "fuel":
        if dry_status != "planned":
            status = "YELLOW" if "ambiguous" in dry_status else "RED"
            return status, dry_status or "skipped", ""
        outcome = fuels.get((row.get("source_type", "").upper(), identifier, row.get("fuel_type", "").strip()))
        if not outcome:
            return "RED", "write outcome not found", ""
        final = outcome.get("status", "")
        color = "GREEN" if final in SUCCESS else "YELLOW" if final in WARNING else "RED"
        return color, final, outcome.get("target_cell", "")

    if dry_status not in {"oil_planned", "oil_column_not_found"}:
        return ("YELLOW" if "ambiguous" in dry_status else "RED"), dry_status or "skipped", ""
    if dry_status == "oil_column_not_found":
        return "RED", "unknown or unsupported oil nomenclature", ""
    outcome = oil_items.get((identifier, row.get("oil_nomenclature", "")))
    related = ([outcome] if outcome else []) + oil_totals.get(identifier, [])
    statuses = [item.get("status", "") for item in related if item]
    if statuses and all(status in SUCCESS for status in statuses):
        return "GREEN", "oil included", outcome.get("target_cell", "") if outcome else ""
    if any(status in SUCCESS for status in statuses) or any(status in WARNING for status in statuses):
        return "YELLOW", ", ".join(statuses) or "partial oil result", outcome.get("target_cell", "") if outcome else ""
    return "RED", ", ".join(statuses) or "oil write outcome not found", outcome.get("target_cell", "") if outcome else ""


def _row_status(operations: list[dict[str, str]]) -> str:
    statuses = {item["processed_status"] for item in operations}
    if statuses == {"GREEN"}:
        return "GREEN"
    if "GREEN" in statuses or "YELLOW" in statuses:
        return "YELLOW"
    return "RED"


def _unique_output(source: Path, output_dir: Path) -> Path:
    suffix = ".xlsx" if source.suffix.casefold() == ".xls" else source.suffix
    candidate = output_dir / f"{source.stem}_PROCESSED{suffix}"
    counter = 2
    while candidate.exists():
        candidate = output_dir / f"{source.stem}_PROCESSED_{counter}{suffix}"
        counter += 1
    return candidate


def _color_openxml(source: Path, destination: Path, row_operations) -> None:
    keep_vba = source.suffix.casefold() == ".xlsm"
    workbook = load_workbook(source, data_only=False, keep_vba=keep_vba)
    try:
        for (sheet_name, row_number), operations in row_operations.items():
            if sheet_name not in workbook.sheetnames:
                continue
            ws = workbook[sheet_name]
            last_column = max((cell.column for cell in ws[row_number] if cell.value not in (None, "")), default=0)
            if not last_column:
                continue
            fill = FILLS[_row_status(operations)]
            for column in range(1, last_column + 1):
                ws.cell(row_number, column).fill = fill
        workbook.save(destination)
    finally:
        workbook.close()


def _convert_and_color_xls(source: Path, destination: Path, row_operations) -> None:
    original = open_input_workbook(source, data_only=False)
    target = Workbook()
    target.remove(target.active)
    try:
        for source_ws in original.worksheets:
            ws = target.create_sheet(source_ws.title[:31])
            for row in range(1, source_ws.max_row + 1):
                for column in range(1, source_ws.max_column + 1):
                    value = source_ws.cell(row, column).value
                    ws.cell(row, column, value)
            for area in source_ws.merged_ranges:
                ws.merge_cells(area)
            for (sheet_name, row_number), operations in row_operations.items():
                if sheet_name != source_ws.title:
                    continue
                last_column = max((column for column in range(1, source_ws.max_column + 1)
                                   if source_ws.cell(row_number, column).value not in (None, "")), default=0)
                fill = FILLS[_row_status(operations)]
                for column in range(1, last_column + 1):
                    ws.cell(row_number, column).fill = fill
        target.save(destination)
    finally:
        original.close()
        target.close()


def create_processed_sources(dry_run_file: Path, write_log: Path, output_dir: Path) -> dict[str, object]:
    """Create copies only for selected sources and return counts; originals stay byte-identical."""
    fuels, oil_items, oil_totals = _write_outcomes(write_log)
    audit_rows = []
    by_source = defaultdict(lambda: defaultdict(list))
    with dry_run_file.open("r", encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            color, reason, target_cell = _classify(row, fuels, oil_items, oil_totals)
            source_path = Path(row["source_file"])
            audit = {
                "source_type": row.get("source_type", ""), "source_file": source_path.name,
                "source_sheet": row.get("source_sheet", ""), "source_row": row.get("source_row", ""),
                "identifier_original": decode_excel_safe_identifier(row.get("vehicle_number", "")),
                "identifier_normalized": _identifier(row.get("vehicle_number", "")),
                "item_type": row.get("operation", ""),
                "nomenclature": row.get("oil_nomenclature") or row.get("fuel_type", ""),
                "amount": row.get("amount", ""), "processed_status": color, "reason": reason,
                "target_sheet": "Табл витрати", "target_cell": target_cell,
            }
            audit_rows.append(audit)
            by_source[source_path][(row.get("source_sheet", ""), int(row["source_row"]))].append(audit)

    output_dir.mkdir(parents=True, exist_ok=True)
    created = []
    integrity = {}
    row_counts = defaultdict(int)
    for source, rows in by_source.items():
        before = file_sha256(source)
        destination = _unique_output(source, output_dir)
        if source.suffix.casefold() == ".xls":
            _convert_and_color_xls(source, destination, rows)
        else:
            _color_openxml(source, destination, rows)
        after = file_sha256(source)
        if before != after:
            raise RuntimeError(f"SOURCE HASH CHANGED: {source}")
        integrity[str(source)] = before == after
        created.append(destination)
        for operations in rows.values():
            row_counts[_row_status(operations)] += 1

    log_file = output_dir / "processed_sources.csv"
    with log_file.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=PROCESSED_FIELDS)
        writer.writeheader()
        writer.writerows(protect_identifier_fields(audit_rows, {"identifier_original", "identifier_normalized"}))
    return {
        "processed_files": created, "processed_log": log_file,
        "processed_green": row_counts["GREEN"], "processed_yellow": row_counts["YELLOW"],
        "processed_red": row_counts["RED"], "source_integrity": integrity,
    }
