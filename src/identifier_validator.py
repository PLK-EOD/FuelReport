"""Read-only identifier and workbook structure validation for the GUI."""

from __future__ import annotations

import csv
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from dry_run import detect_blocks, find_target_header, source_header
from csv_safety import protect_identifier_fields
from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from input_workbook import open_input_workbook
from oil_support import find_source_oil_header
from progress import ProgressCallback, ProgressUpdate, emit_progress
from validation_issues import ValidationIssue, sorted_issues


FIELDS = ("severity", "source_type", "file_name", "sheet_name", "cell", "original_value", "normalized_value", "excel_type", "issue_code", "description")
BLOCKING_ERROR = "BLOCKING_ERROR"
ROW_ERROR = "ROW_ERROR"


def excel_type(cell) -> str:
    if isinstance(cell.value, (datetime, date)) or cell.is_date:
        return "date"
    if cell.data_type == "f" or (isinstance(cell.value, str) and cell.value.startswith("=")):
        return "formula"
    if isinstance(cell.value, bool):
        return "boolean"
    if isinstance(cell.value, (int, float)):
        return "number"
    if cell.value in (None, ""):
        return "empty"
    return "text"


def add(rows, severity, source_type, path, ws, cell, issue_code, description, normalized=""):
    rows.append(ValidationIssue.from_validation_cell(
        severity,
        source_type,
        path,
        ws,
        cell,
        issue_code,
        description,
        normalized,
        excel_type(cell) if cell else "",
    ))


def normalization_issues(cell, normalized: str) -> list[tuple[str, str, str]]:
    raw = str(cell.value)
    issues = []
    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
        issues.append(("WARNING", "NUMERIC_EXCEL_TYPE", "Числовий ідентифікатор безпечно перетворено на рядок"))
    if raw != raw.strip() or "\u00a0" in raw or re.search(r"\s{2,}", raw):
        issues.append(("AUTO_NORMALIZED", "SPACES_NORMALIZED", "Нормалізовано пробіли"))
    if any(character in raw for character in "‐‑‒–—―−﹘﹣－"):
        issues.append(("AUTO_NORMALIZED", "HYPHEN_NORMALIZED", "Уніфіковано Unicode-дефіс"))
    if raw.strip().startswith("№"):
        issues.append(("AUTO_NORMALIZED", "OPTIONAL_NUMBER_SIGN", "Прибрано необов’язковий початковий символ №"))
    if re.search(r"[АВСЕНКМОРТХІ]", raw.upper()):
        issues.append(("AUTO_NORMALIZED", "CYRILLIC_LATIN_NORMALIZED", "Візуально однакові кириличні літери канонізовано"))
    if any(unicodedata.category(character) in {"Cf", "Cc", "Cs"} for character in raw):
        issues.append(("WARNING", "INVISIBLE_UNICODE", "Виявлено невидимий або службовий Unicode-символ"))
    if raw.upper().strip() != normalized and not issues:
        issues.append(("AUTO_NORMALIZED", "CASE_OR_SEPARATOR_NORMALIZED", "Безпечно нормалізовано регістр або розділювач"))
    return issues


def validate_selected_files(
    report_path: Path,
    pzp_paths: list[Path],
    warehouse_paths: list[Path],
    output_csv: Path,
    other_unit_paths: list[Path] | None = None,
    progress_callback: ProgressCallback | None = None,
) -> dict[str, object]:
    rows: list[ValidationIssue] = []
    target_locations: dict[str, list[tuple[str, int, str]]] = defaultdict(list)
    checked_keys: set[tuple[str, str, str]] = set()
    detected_blocks = []
    source_groups = (("PZP", pzp_paths), ("WAREHOUSE", warehouse_paths), ("OTHER_UNIT", other_unit_paths or []))
    total_files = 1 + sum(len(paths) for _, paths in source_groups)
    completed_files = 0
    emit_progress(progress_callback, ProgressUpdate.determinate("Перевірка даних", completed_files, total_files))
    try:
        report_book = load_workbook(report_path, read_only=False, data_only=False)
        try:
            if "Табл витрати" not in report_book.sheetnames:
                add(rows, BLOCKING_ERROR, "REPORT", report_path, None, None, "MISSING_SHEET", "Не знайдено аркуш «Табл витрати»")
            else:
                ws = report_book["Табл витрати"]
                try:
                    header_row, columns = find_target_header(ws)
                    blocks = detect_blocks(ws, header_row, columns["vehicle"])
                    detected_blocks = blocks
                    if not blocks:
                        add(rows, BLOCKING_ERROR, "REPORT", report_path, ws, None, "MISSING_FUEL_BLOCKS", "Не знайдено паливні блоки")
                    for block in blocks:
                        for identifier, block_rows in block.vehicles.items():
                            for row_number in block_rows:
                                cell = ws.cell(row_number, columns["vehicle"])
                                target_locations[identifier].append((block.name, row_number, cell.coordinate))
                                checked_keys.add(("REPORT", ws.title, cell.coordinate))
                                issues = normalization_issues(cell, identifier)
                                if not issues:
                                    add(rows, "OK", "REPORT", report_path, ws, cell, "OK", "Ідентифікатор коректний", identifier)
                                for severity, code, description in issues:
                                    add(rows, severity, "REPORT", report_path, ws, cell, code, description, identifier)
                            if len(block_rows) > 1:
                                for row_number in block_rows:
                                    add(rows, BLOCKING_ERROR, "REPORT", report_path, ws, ws.cell(row_number, columns["vehicle"]), "DUPLICATE_IN_FUEL_BLOCK", f"Ідентифікатор дублюється у блоці «{block.name}»", identifier)
                except SystemExit as error:
                    add(rows, BLOCKING_ERROR, "REPORT", report_path, ws, None, "MISSING_HEADER", str(error))
        finally:
            report_book.close()
    except (InvalidFileException, OSError, ValueError) as error:
        add(rows, BLOCKING_ERROR, "REPORT", report_path, None, None, "DAMAGED_FILE", str(error))
    completed_files += 1
    emit_progress(progress_callback, ProgressUpdate.determinate("Перевірка даних", completed_files, total_files))

    for source_type, paths in source_groups:
        for path in paths:
            try:
                workbook = open_input_workbook(path, data_only=False)
                try:
                    found_structure = False
                    for ws in workbook.worksheets:
                        tables: dict[tuple[int, int], set[int]] = defaultdict(set)
                        try:
                            header_row, identifier_column, fuels = source_header(ws, detected_blocks)
                        except (ValueError, AttributeError):
                            pass
                        else:
                            tables[(header_row, identifier_column)].update(column for column, _ in fuels)
                        oil_header = find_source_oil_header(ws)
                        if oil_header is not None:
                            oil_row, oil_identifier_column, oils = oil_header
                            tables[(oil_row, oil_identifier_column)].update(column for column, _, _ in oils)
                        for (header_row, identifier_column), amount_columns in tables.items():
                            found_structure = True
                            for row_number in range(header_row + 1, ws.max_row + 1):
                                has_amount = any(isinstance(ws.cell(row_number, column).value, (int, float)) and ws.cell(row_number, column).value != 0 for column in amount_columns)
                                if not has_amount:
                                    continue
                                cell = ws.cell(row_number, identifier_column)
                                checked_keys.add((source_type, ws.title, cell.coordinate))
                                try:
                                    identifier = normalize_identifier(cell.value)
                                except IdentifierNormalizationError as error:
                                    code = str(error)
                                    severity_code = {"date": "DATE_IDENTIFIER", "formula": "FORMULA_IDENTIFIER", "empty": "EMPTY_IDENTIFIER"}.get(code, "INVALID_IDENTIFIER")
                                    add(rows, ROW_ERROR, source_type, path, ws, cell, severity_code, f"Небезпечний ідентифікатор: {code}")
                                    continue
                                issues = normalization_issues(cell, identifier)
                                if not issues:
                                    add(rows, "OK", source_type, path, ws, cell, "OK", "Ідентифікатор коректний", identifier)
                                for severity, code, description in issues:
                                    add(rows, severity, source_type, path, ws, cell, code, description, identifier)
                                if identifier not in target_locations:
                                    add(rows, "WARNING", source_type, path, ws, cell, "MISSING_IN_REPORT", "Ідентифікатор із роздатки відсутній у донесенні", identifier)
                    if not found_structure:
                        add(rows, BLOCKING_ERROR, source_type, path, None, None, "MISSING_HEADER", "Не знайдено заголовки номера та номенклатур ПММ")
                finally:
                    workbook.close()
            except (InvalidFileException, OSError, ValueError) as error:
                add(rows, BLOCKING_ERROR, source_type, path, None, None, "DAMAGED_FILE", str(error))
            finally:
                completed_files += 1
                emit_progress(progress_callback, ProgressUpdate.determinate("Перевірка даних", completed_files, total_files))

    output_csv.parent.mkdir(parents=True, exist_ok=True)
    with output_csv.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=FIELDS)
        writer.writeheader()
        legacy_rows = [issue.to_legacy_csv_row() for issue in rows]
        writer.writerows(protect_identifier_fields(legacy_rows, {"original_value", "normalized_value"}))
    problem_issues = sorted_issues(issue for issue in rows if issue.problem_type != "OK")
    summary = {
        "checked": len(checked_keys),
        "auto_normalized": sum(issue.legacy_severity == "AUTO_NORMALIZED" for issue in rows),
        "warnings": sum(issue.legacy_severity == "WARNING" for issue in rows),
        "row_errors": sum(issue.legacy_severity == ROW_ERROR for issue in rows),
        "blocking_errors": sum(issue.legacy_severity == BLOCKING_ERROR for issue in rows),
        "critical_issues": sum(issue.severity == "CRITICAL" for issue in rows),
        "missing": sum(issue.problem_type == "MISSING_IN_REPORT" for issue in rows),
        "ambiguous": sum(issue.problem_type == "DUPLICATE_IN_FUEL_BLOCK" for issue in rows),
        "dates": sum(issue.problem_type == "DATE_IDENTIFIER" for issue in rows),
        "numeric": sum(issue.problem_type == "NUMERIC_EXCEL_TYPE" for issue in rows),
        "alphabet": sum(issue.problem_type == "CYRILLIC_LATIN_NORMALIZED" for issue in rows),
        "issues": problem_issues,
        "validation_csv": output_csv,
    }
    emit_progress(progress_callback, ProgressUpdate.completed("Перевірку завершено", blocked=bool(summary["blocking_errors"])))
    return summary
