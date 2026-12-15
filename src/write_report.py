"""Create and validate a test-filled copy of the anonymized fuel report."""

from __future__ import annotations

import csv
import re
from collections import defaultdict
from copy import copy
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from csv_safety import decode_excel_safe_identifier, protect_identifier_fields
from oil_support import (
    aggregate_oil_operations,
    apply_guarded_value,
    find_oil_target_columns,
    target_identifier_rows,
)


PROJECT_DIR = Path(__file__).resolve().parents[1]
INPUT_DIR = PROJECT_DIR / "input"
DRY_RUN_FILE = PROJECT_DIR / "output" / "dry_run_report.csv"
OUTPUT_FILE = PROJECT_DIR / "output" / "report_test_filled.xlsx"
LOG_FILE = PROJECT_DIR / "output" / "write_log.csv"
VALIDATION_FILE = PROJECT_DIR / "output" / "validation_report.txt"
TARGET_PATTERN = "ДОНЕСЕННЯ*.xlsx"
TARGET_SHEET = "Табл витрати"

LOG_FIELDS = (
    "operation", "vehicle_identifier", "pzp_amount", "warehouse_amount", "other_unit_amount", "calculated_consumption",
    "source", "source_rows", "normalized_identifier", "fuel_type", "amount",
    "detected_block_name", "target_row", "target_column", "target_cell",
    "old_value", "new_value", "status", "details",
    "oil_nomenclature", "total_oil_amount", "reason",
)

def normalized_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().casefold()


def find_target_file() -> Path:
    matches = sorted(path for path in INPUT_DIR.glob(TARGET_PATTERN) if path.is_file() and not path.name.startswith("~$"))
    if len(matches) != 1:
        raise SystemExit(f"Очікував один файл {TARGET_PATTERN!r}, знайдено {len(matches)}")
    return matches[0]


def find_headers(ws) -> tuple[int, dict[str, int]]:
    required = {
        "identifier": "реєстраційний номер",
        "pzp": "отримано з пзп",
        "warehouse": "заправлено зі складу частини",
        "consumption": "витрата пального",
    }
    for row in ws.iter_rows():
        found = {}
        for cell in row:
            value = normalized_text(cell.value)
            for key, phrase in required.items():
                if phrase in value:
                    found[key] = cell.column
        if len(found) == len(required):
            return row[0].row, found
    raise SystemExit("Не знайдено рядок з усіма потрібними заголовками")


@dataclass
class FuelBlock:
    name: str
    start_row: int
    total_row: int
    identifiers: dict[str, list[int]] = field(default_factory=dict)


def detect_blocks(ws, header_row: int, identifier_column: int) -> list[FuelBlock]:
    blocks = []
    row = header_row + 1
    while row <= ws.max_row:
        name = ws.cell(row, 1).value
        other_values = [ws.cell(row, column).value for column in range(2, ws.max_column + 1)]
        if name not in (None, "") and not any(value not in (None, "") for value in other_values):
            total_row = next((candidate for candidate in range(row + 1, ws.max_row + 1) if normalized_text(ws.cell(candidate, 1).value) == "разом:"), None)
            if total_row is not None:
                identifiers: dict[str, list[int]] = defaultdict(list)
                for candidate in range(row + 1, total_row):
                    try:
                        identifier = normalize_identifier(ws.cell(candidate, identifier_column).value)
                    except IdentifierNormalizationError:
                        continue
                    identifiers[identifier].append(candidate)
                blocks.append(FuelBlock(str(name).strip(), row, total_row, dict(identifiers)))
                row = total_row + 1
                continue
        row += 1
    return blocks


def source_kind(source: str) -> str | None:
    value = normalized_text(source)
    if value.startswith("pzp:"):
        return "pzp"
    if value.startswith("warehouse:"):
        return "warehouse"
    if value.startswith("other_unit:"):
        return "other_unit"
    if "пзп" in value:
        return "pzp"
    if "склад" in value:
        return "warehouse"
    if "other_unit" in value or "інші частини" in value:
        return "other_unit"
    return None


def read_and_aggregate(dry_run_file: Path = DRY_RUN_FILE) -> list[dict[str, object]]:
    grouped: dict[tuple[str, str, str], dict[str, object]] = {}
    with dry_run_file.open("r", encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            if row.get("status") != "planned":
                continue
            kind = source_kind(row.get("source", ""))
            try:
                identifier = normalize_identifier(decode_excel_safe_identifier(row.get("vehicle_number", "")))
            except IdentifierNormalizationError:
                continue
            fuel = row.get("fuel_type", "").strip()
            if kind is None or not identifier or not fuel:
                continue
            key = (identifier, fuel, kind)
            if key not in grouped:
                grouped[key] = {
                    "source": kind,
                    "source_rows": [],
                    "normalized_identifier": identifier,
                    "fuel_type": fuel,
                    "amount": 0.0,
                    "block_names": set(),
                    "target_rows": set(),
                }
            item = grouped[key]
            item["amount"] += float(row["amount"])
            item["source_rows"].append(row.get("source_row", ""))
            item["block_names"].add(row.get("detected_block_name", "").strip())
            item["target_rows"].add(row.get("detected_target_row", "").strip())
    return list(grouped.values())


def log_entry(item, column: int, status: str, details: str, *, block_name="", row=None, old_value="", new_value=""):
    coordinate = f"{get_column_letter(column)}{row}" if row else ""
    amount = item["amount"]
    if float(amount).is_integer():
        amount = int(amount)
    return {
        "operation": "write_source_amount",
        "vehicle_identifier": item["normalized_identifier"],
        "pzp_amount": "",
        "warehouse_amount": "",
        "other_unit_amount": "",
        "calculated_consumption": "",
        "source": item["source"].upper(),
        "source_rows": ",".join(item["source_rows"]),
        "normalized_identifier": item["normalized_identifier"],
        "fuel_type": item["fuel_type"],
        "amount": amount,
        "detected_block_name": block_name,
        "target_row": row or "",
        "target_column": get_column_letter(column),
        "target_cell": coordinate,
        "old_value": old_value,
        "new_value": new_value,
        "status": status,
        "details": details,
    }


def apply_fuel_consumption(cell, pzp_amount: float, warehouse_amount: float, other_unit_amount: float = 0) -> tuple[str, object, object, bool]:
    """Apply the guarded consumption-cell rule and return status/old/new/changed."""
    calculated = pzp_amount + warehouse_amount + other_unit_amount
    calculated = int(calculated) if float(calculated).is_integer() else calculated
    old_value = cell.value
    if cell.data_type == "f" or (isinstance(old_value, str) and old_value.startswith("=")):
        return "protected_formula", old_value, calculated, False
    try:
        numeric_old = Decimal(str(old_value).strip().replace(",", ".")) if old_value not in (None, "") else Decimal(0)
    except (InvalidOperation, ValueError):
        numeric_old = None
    if old_value in (None, "") or numeric_old == 0:
        changed = old_value != calculated
        cell.value = calculated
        return "written", old_value, calculated, changed
    if numeric_old == Decimal(str(calculated)):
        return "already_correct", old_value, calculated, False
    return "conflict_nonzero", old_value, calculated, False


def consumption_log_entry(item, column: int, row: int, status: str, old_value: object, calculated: object, block_name: str) -> dict[str, object]:
    return {
        "operation": "write_fuel_consumption",
        "vehicle_identifier": item["normalized_identifier"],
        "fuel_type": item["fuel_type"],
        "pzp_amount": item["pzp_amount"],
        "warehouse_amount": item["warehouse_amount"],
        "other_unit_amount": item.get("other_unit_amount", 0),
        "calculated_consumption": calculated,
        "target_cell": f"{get_column_letter(column)}{row}",
        "old_value": old_value,
        "new_value": calculated if status == "written" else old_value,
        "status": status,
        "source": "PZP+WAREHOUSE+OTHER_UNIT" if item.get("other_unit_amount", 0) else "PZP+WAREHOUSE",
        "source_rows": "",
        "normalized_identifier": item["normalized_identifier"],
        "amount": calculated,
        "detected_block_name": block_name,
        "target_row": row,
        "target_column": get_column_letter(column),
        "details": "Розрахунок витрати пального з уже агрегованих сум",
    }


def oil_log_entry(operation: str, identifier: str, oil: str, amount: object, total: object,
                  column: int | None, row: int | None, old_value: object, new_value: object,
                  status: str, reason: str) -> dict[str, object]:
    return {
        "operation": operation,
        "vehicle_identifier": identifier,
        "oil_nomenclature": oil,
        "amount": amount,
        "total_oil_amount": total,
        "target_cell": f"{get_column_letter(column)}{row}" if column and row else "",
        "target_row": row or "",
        "target_column": get_column_letter(column) if column else "",
        "old_value": old_value,
        "new_value": new_value,
        "status": status,
        "reason": reason,
        "details": reason,
    }


def write_test_copy(source_path: Path, dry_run_file: Path = DRY_RUN_FILE, output_file: Path = OUTPUT_FILE, log_file: Path = LOG_FILE) -> tuple[set[str], list[dict[str, object]]]:
    workbook = load_workbook(source_path, data_only=False)
    allowed_cells: set[str] = set()
    logs = []
    try:
        ws = workbook[TARGET_SHEET]
        header_row, columns = find_headers(ws)
        blocks = detect_blocks(ws, header_row, columns["identifier"])
        blocks_by_name: dict[str, list[FuelBlock]] = defaultdict(list)
        for block in blocks:
            blocks_by_name[normalized_text(block.name)].append(block)

        aggregated_items = read_and_aggregate(dry_run_file)
        if any(item["source"] == "other_unit" for item in aggregated_items):
            from dry_run import find_other_unit_column
            columns["other_unit"] = find_other_unit_column(ws, header_row)
        for item in aggregated_items:
            column = columns[item["source"]]
            block_names = {name for name in item["block_names"] if name}
            planned_rows = {int(row) for row in item["target_rows"] if row.isdigit()}
            if len(block_names) != 1 or len(planned_rows) != 1:
                logs.append(log_entry(item, column, "skipped_ambiguous_dry_run", "Dry-run містить кілька блоків або цільових рядків"))
                continue
            block_name = next(iter(block_names))
            matching_blocks = blocks_by_name.get(normalized_text(block_name), [])
            if len(matching_blocks) != 1:
                logs.append(log_entry(item, column, "skipped_block_conflict", "Паливний блок відсутній або неоднозначний", block_name=block_name))
                continue
            block = matching_blocks[0]
            rows = block.identifiers.get(item["normalized_identifier"], [])
            if len(rows) != 1:
                status = "skipped_identifier_not_found" if not rows else "skipped_duplicate_identifier"
                logs.append(log_entry(item, column, status, f"Кількість точних рядків у блоці: {len(rows)}", block_name=block.name))
                continue
            target_row = rows[0]
            if target_row not in planned_rows:
                logs.append(log_entry(item, column, "skipped_target_mismatch", "Повторно знайдений рядок не збігається з dry-run", block_name=block.name, row=target_row))
                continue
            cell = ws.cell(target_row, column)
            if cell.data_type == "f" or (isinstance(cell.value, str) and cell.value.startswith("=")):
                logs.append(log_entry(item, column, "protected_formula", "Цільова клітинка містить формулу", block_name=block.name, row=target_row, old_value=cell.value))
                continue
            amount = item["amount"]
            if cell.value != 0:
                try:
                    already_correct = Decimal(str(cell.value).strip().replace(",", ".")) == Decimal(str(amount))
                except (InvalidOperation, ValueError):
                    already_correct = False
                if already_correct:
                    logs.append(log_entry(item, column, "already_correct", "Ненульове значення чисельно дорівнює агрегованій сумі", block_name=block.name, row=target_row, old_value=cell.value, new_value=cell.value))
                    continue
                logs.append(log_entry(item, column, "conflict_nonzero", "Цільова клітинка не дорівнює 0", block_name=block.name, row=target_row, old_value=cell.value))
                continue
            new_value = int(amount) if float(amount).is_integer() else amount
            cell.value = new_value
            allowed_cells.add(cell.coordinate)
            logs.append(log_entry(item, column, "written", "Агреговану суму записано замість 0", block_name=block.name, row=target_row, old_value=0, new_value=new_value))

        consumption_groups: dict[tuple[str, str], dict[str, object]] = {}
        for item in aggregated_items:
            key = (item["normalized_identifier"], item["fuel_type"])
            if key not in consumption_groups:
                consumption_groups[key] = {
                    "normalized_identifier": item["normalized_identifier"],
                    "fuel_type": item["fuel_type"],
                    "pzp_amount": 0.0,
                    "warehouse_amount": 0.0,
                    "other_unit_amount": 0.0,
                    "block_names": set(),
                    "target_rows": set(),
                }
            group = consumption_groups[key]
            group[f"{item['source']}_amount"] += item["amount"]
            group["block_names"].update(name for name in item["block_names"] if name)
            group["target_rows"].update(row for row in item["target_rows"] if row)

        for item in consumption_groups.values():
            block_names = item["block_names"]
            planned_rows = {int(row) for row in item["target_rows"] if str(row).isdigit()}
            if len(block_names) != 1 or len(planned_rows) != 1:
                continue
            matching_blocks = blocks_by_name.get(normalized_text(next(iter(block_names))), [])
            if len(matching_blocks) != 1:
                continue
            block = matching_blocks[0]
            rows = block.identifiers.get(item["normalized_identifier"], [])
            if len(rows) != 1 or rows[0] not in planned_rows:
                continue
            target_row = rows[0]
            cell = ws.cell(target_row, columns["consumption"])
            status, old_value, calculated, changed = apply_fuel_consumption(cell, item["pzp_amount"], item["warehouse_amount"], item["other_unit_amount"])
            if changed:
                allowed_cells.add(cell.coordinate)
            logs.append(consumption_log_entry(item, columns["consumption"], target_row, status, old_value, calculated, block.name))

        oil_columns = find_oil_target_columns(ws)
        with dry_run_file.open("r", encoding="utf-8-sig", newline="") as handle:
            oil_rows = [row for row in csv.DictReader(handle) if row.get("operation") == "oil"]
        oil_groups, oil_totals = aggregate_oil_operations(oil_rows)
        exact_rows = target_identifier_rows(blocks)

        for item in oil_groups.values():
            identifier = item["vehicle_identifier"]
            oil = item["oil_nomenclature"]
            amount = item["amount"]
            rows = exact_rows.get(identifier, [])
            planned_rows = item["target_rows"]
            if len(rows) != 1 or planned_rows != {rows[0]}:
                logs.append(oil_log_entry("write_oil_nomenclature", identifier, oil, amount, oil_totals.get(identifier, 0), None, None, "", "", "skipped_ambiguous", "Ідентифікатор або цільовий рядок неоднозначні"))
                continue
            target_row = rows[0]
            column = oil_columns["nomenclatures"].get(oil)
            if column is None or "oil_column_not_found" in item["statuses"]:
                logs.append(oil_log_entry("write_oil_nomenclature", identifier, oil, amount, oil_totals.get(identifier, 0), None, target_row, "", "", "oil_column_not_found", "У донесенні немає точної колонки номенклатури"))
                continue
            cell = ws.cell(target_row, column)
            status, old_value, new_value, changed = apply_guarded_value(cell, amount)
            if changed:
                allowed_cells.add(cell.coordinate)
            logs.append(oil_log_entry("write_oil_nomenclature", identifier, oil, amount, oil_totals[identifier], column, target_row, old_value, new_value, status, "Точна номенклатура масла"))

        for identifier, total in oil_totals.items():
            rows = exact_rows.get(identifier, [])
            if len(rows) != 1:
                continue
            target_row = rows[0]
            for operation, key in (("write_oil_total_received", "received"), ("write_oil_total_used", "used")):
                column = oil_columns[key]
                cell = ws.cell(target_row, column)
                status, old_value, new_value, changed = apply_guarded_value(cell, total)
                if changed:
                    allowed_cells.add(cell.coordinate)
                logs.append(oil_log_entry(operation, identifier, "", total, total, column, target_row, old_value, new_value, status, "Сума всіх масел для техніки"))

        output_file.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output_file)
    finally:
        workbook.close()

    with log_file.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=LOG_FIELDS)
        writer.writeheader()
        writer.writerows(protect_identifier_fields(logs, {"vehicle_identifier", "normalized_identifier"}))
    return allowed_cells, logs


def formula_map(ws) -> dict[str, str]:
    return {
        cell.coordinate: cell.value
        for row in ws.iter_rows()
        for cell in row
        if cell.data_type == "f" or (isinstance(cell.value, str) and cell.value.startswith("="))
    }


def cell_formatting(cell, workbook_formats: dict[int, tuple]) -> tuple:
    """Resolve formatting properties, using style IDs only within one workbook."""
    style_id = cell.style_id
    if style_id not in workbook_formats:
        # openpyxl wraps style components in proxies. Copy to compare the underlying values.
        workbook_formats[style_id] = (
            copy(cell.font),
            copy(cell.fill),
            copy(cell.border),
            copy(cell.alignment),
            cell.number_format,
            copy(cell.protection),
            cell.quotePrefix,
            cell.pivotButton,
        )
    return workbook_formats[style_id]


def validate(source_path: Path, allowed_cells: set[str], logs: list[dict[str, object]], output_file: Path = OUTPUT_FILE, validation_file: Path = VALIDATION_FILE) -> bool:
    original = load_workbook(source_path, data_only=False)
    result = load_workbook(output_file, data_only=False)
    lines = ["VALIDATION REPORT", f"Source: {source_path}", f"Result: {output_file}"]
    passed = True
    try:
        sheet_names_ok = original.sheetnames == result.sheetnames
        lines.append(f"Кількість аркушів: source={len(original.sheetnames)}, result={len(result.sheetnames)} — {'PASS' if sheet_names_ok else 'FAIL'}")
        lines.append(f"Назви аркушів: {'PASS' if sheet_names_ok else 'FAIL'} — {result.sheetnames}")
        passed &= sheet_names_ok
        all_changes = []
        style_changes = []
        original_formats = {}
        result_formats = {}
        for sheet_name in original.sheetnames:
            before, after = original[sheet_name], result[sheet_name]
            dimensions_ok = (before.max_row, before.max_column) == (after.max_row, after.max_column)
            merged_before = sorted(str(area) for area in before.merged_cells.ranges)
            merged_after = sorted(str(area) for area in after.merged_cells.ranges)
            merged_ok = merged_before == merged_after
            formulas_before, formulas_after = formula_map(before), formula_map(after)
            formulas_ok = formulas_before == formulas_after
            lines.append(f"{sheet_name}: max_row/max_column {before.max_row}/{before.max_column} — {'PASS' if dimensions_ok else 'FAIL'}")
            lines.append(f"{sheet_name}: merged cells={len(merged_before)} — {'PASS' if merged_ok else 'FAIL'}")
            lines.append(f"{sheet_name}: formulas={len(formulas_before)} — {'PASS' if formulas_ok else 'FAIL'}")
            passed &= dimensions_ok and merged_ok and formulas_ok
            max_row = max(before.max_row, after.max_row)
            max_column = max(before.max_column, after.max_column)
            for row in range(1, max_row + 1):
                for column in range(1, max_column + 1):
                    old_cell, new_cell = before.cell(row, column), after.cell(row, column)
                    if old_cell.value != new_cell.value:
                        all_changes.append((sheet_name, old_cell.coordinate, old_cell.value, new_cell.value))
                    if cell_formatting(old_cell, original_formats) != cell_formatting(new_cell, result_formats):
                        style_changes.append((sheet_name, old_cell.coordinate))
        actual_target_changes = {coordinate for sheet, coordinate, _, _ in all_changes if sheet == TARGET_SHEET}
        forbidden_changes = [(sheet, coordinate) for sheet, coordinate, _, _ in all_changes if sheet != TARGET_SHEET or coordinate not in allowed_cells]
        allowed_ok = not forbidden_changes and actual_target_changes == allowed_cells
        styles_ok = not style_changes
        lines.append(f"Змінено значень: {len(all_changes)}; дозволених записів: {len(allowed_cells)} — {'PASS' if allowed_ok else 'FAIL'}")
        lines.append(f"Зміни поза дозволеними клітинками: {forbidden_changes or 'немає'}")
        lines.append(f"Зміни форматування: {style_changes or 'немає'} — {'PASS' if styles_ok else 'FAIL'}")
        lines.append(f"Записи журналу: {len(logs)}; written={sum(item['status'] == 'written' for item in logs)}")
        passed &= allowed_ok and styles_ok
    finally:
        original.close()
        result.close()
    lines.append(f"ЗАГАЛЬНИЙ РЕЗУЛЬТАТ: {'PASS' if passed else 'FAIL'}")
    validation_file.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return passed


def process_report(source_path: Path, dry_run_file: Path, output_dir: Path) -> dict[str, object]:
    output_file = output_dir / "report_test_filled.xlsx"
    log_file = output_dir / "write_log.csv"
    validation_file = output_dir / "validation_report.txt"
    allowed_cells, logs = write_test_copy(source_path, dry_run_file, output_file, log_file)
    passed = validate(source_path, allowed_cells, logs, output_file, validation_file)
    oil_operations = {"write_oil_total_received", "write_oil_total_used", "write_oil_nomenclature"}
    return {
        "written": sum(item["status"] == "written" and item.get("operation") == "write_source_amount" for item in logs),
        "already_correct": sum(item["status"] == "already_correct" and item.get("operation") == "write_source_amount" for item in logs),
        "conflict_nonzero": sum(item["status"] == "conflict_nonzero" and item.get("operation") == "write_source_amount" for item in logs),
        "protected_formula": sum(item["status"] == "protected_formula" and item.get("operation") == "write_source_amount" for item in logs),
        "not_found": sum(item["status"] == "skipped_identifier_not_found" and item.get("operation") == "write_source_amount" for item in logs),
        "skipped": sum(item["status"] not in {"written", "already_correct"} and item.get("operation") == "write_source_amount" for item in logs),
        "consumption_written": sum(item["status"] == "written" and item.get("operation") == "write_fuel_consumption" for item in logs),
        "consumption_already_correct": sum(item["status"] == "already_correct" and item.get("operation") == "write_fuel_consumption" for item in logs),
        "consumption_conflict_nonzero": sum(item["status"] == "conflict_nonzero" and item.get("operation") == "write_fuel_consumption" for item in logs),
        "consumption_protected_formula": sum(item["status"] == "protected_formula" and item.get("operation") == "write_fuel_consumption" for item in logs),
        "oil_received_written": sum(item["status"] == "written" and item.get("operation") == "write_oil_total_received" for item in logs),
        "oil_used_written": sum(item["status"] == "written" and item.get("operation") == "write_oil_total_used" for item in logs),
        "oil_nomenclature_written": sum(item["status"] == "written" and item.get("operation") == "write_oil_nomenclature" for item in logs),
        "oil_unknown_nomenclatures": len({item.get("oil_nomenclature") for item in logs if item["status"] == "oil_column_not_found"}),
        "oil_conflicts": sum(item["status"] in {"conflict_nonzero", "protected_formula"} and item.get("operation") in oil_operations for item in logs),
        "other_unit_written": sum(item["status"] == "written" and item.get("source") == "OTHER_UNIT" for item in logs),
        "validation_pass": passed,
        "output_file": output_file,
        "log_file": log_file,
        "validation_file": validation_file,
    }


def main() -> None:
    source_path = find_target_file()
    summary = process_report(source_path, DRY_RUN_FILE, OUTPUT_FILE.parent)
    print(f"Записано клітинок: {summary['written']}")
    print(f"Пропущено/конфліктів: {summary['skipped']}")
    print(f"Validation: {'PASS' if summary['validation_pass'] else 'FAIL'}")
    print(f"Копія: {summary['output_file']}")
    print(f"Журнал: {summary['log_file']}")
    print(f"Перевірка: {summary['validation_file']}")
    if not summary["validation_pass"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
