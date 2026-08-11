"""Build a read-only transfer plan from anonymized issue sheets to the report."""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from input_workbook import open_input_workbook
from csv_safety import protect_identifier_fields
from oil_support import aggregate_oil_operations, build_oil_operations, find_oil_target_columns


PROJECT_DIR = Path(__file__).resolve().parents[1]
INPUT_DIR = PROJECT_DIR / "input"
OUTPUT_FILE = PROJECT_DIR / "output" / "dry_run_report.csv"
TARGET_PATTERN = "ДОНЕСЕННЯ*.xlsx"
TARGET_SHEET = "Табл витрати"

REPORT_FIELDS = (
    "operation", "source", "source_type", "source_file", "source_sheet", "source_row", "vehicle_number", "fuel_type", "oil_nomenclature", "amount",
    "detected_block_name", "detected_target_row", "detected_target_column",
    "target_cell", "status",
)


def normalized_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().casefold()


def normalized_header(value: object) -> str:
    text = str(value or "").replace("\u00a0", " ").replace("\u202f", " ")
    text = re.sub(r"[\r\n]+", " ", text).casefold()
    text = re.sub(r"[.:;,]+$", "", text.strip())
    return re.sub(r"\s+", " ", text)


VEHICLE_HEADER_ALIASES = {"номер", "номер машини"}


def canonical_vehicle_header(value: object) -> str:
    """Normalize explicit Latin/Cyrillic homoglyphs in vehicle headers."""
    return normalized_header(value).translate(str.maketrans({
        "a": "а", "b": "в", "c": "с", "e": "е", "h": "н", "k": "к",
        "m": "м", "o": "о", "p": "р", "t": "т", "x": "х",
    }))


def canonical_fuel_header(value: object) -> str | None:
    text = normalized_header(value).replace(" ", "").replace("-", "")
    aliases = {
        "а92": "A92", "a92": "A92",
        "а95": "A95", "a95": "A95",
        "дп": "DIESEL", "дизельнепальне": "DIESEL",
        "adblue": "ADBLUE",
    }
    return aliases.get(text)


def canonical_block_name(value: object) -> str | None:
    text = normalized_header(value).replace(" ", "").replace("-", "")
    if "adblue" in text:
        return "ADBLUE"
    if "диз" in text or text == "дп":
        return "DIESEL"
    if "92" in text:
        return "A92"
    if "95" in text:
        return "A95"
    return None


def fuel_tokens(value: object) -> set[str]:
    """Convert fuel wording and common abbreviations into comparable tokens."""
    value = normalized_text(value).replace("ё", "е")
    tokens = set(re.findall(r"[a-zа-яіїєґ0-9]+", value))
    ignored = {"автомобільний", "автомобільне", "пальне", "бензин", "масло", "олива", "на", "зі", "з"}
    tokens -= ignored
    if "дп" in tokens or "дизельне" in tokens or "дизель" in tokens:
        tokens.add("diesel")
    if "adblue" in value.replace(" ", ""):
        tokens.add("adblue")
    if "а" in tokens and ("92" in tokens or "95" in tokens):
        tokens.add("petrol")
    return tokens


def fuel_similarity(source_name: object, block_name: object) -> int:
    source = fuel_tokens(source_name)
    target = fuel_tokens(block_name)
    common = source & target
    score = len(common) * 10
    decisive_match = False
    for decisive in ("92", "95", "diesel", "adblue", "5w30", "5w40", "10w40", "15w40"):
        if decisive in source and decisive in target:
            score += 30
            decisive_match = True
        elif decisive in source or decisive in target:
            score -= 30
    if not common and not decisive_match:
        return -100
    cards_source = "карт" in normalized_text(source_name)
    cards_target = "карт" in normalized_text(block_name)
    if cards_source == cards_target:
        score += 5
    elif cards_target:
        score -= 20
    return score


def find_one(pattern: str) -> Path:
    matches = sorted(path for path in INPUT_DIR.glob(pattern) if path.is_file() and not path.name.startswith("~$"))
    if len(matches) != 1:
        raise SystemExit(f"За шаблоном {pattern!r} очікував один файл, знайдено {len(matches)}")
    return matches[0]


def find_target_header(ws) -> tuple[int, dict[str, int]]:
    required = {
        "vehicle": "реєстраційний номер",
        "pzp": "отримано з пзп",
        "warehouse": "заправлено зі складу",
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
    raise SystemExit("Не знайдено рядок з усіма трьома цільовими заголовками")


def find_other_unit_column(ws, header_row: int) -> int:
    """Find the exact semantic OTHER_UNIT target; aliases are explicit, never fuzzy."""
    aliases = {"заправлено в іншій в/ч", "заправлено в іншій військовій частині", "заправлено в інших в/ч"}
    matches = [cell.column for cell in ws[header_row] if normalized_header(cell.value) in aliases]
    if len(matches) != 1:
        raise SystemExit("Не знайдено однозначну колонку «заправлено в іншій в/ч»")
    return matches[0]


@dataclass
class FuelBlock:
    name: str
    start_row: int
    end_row: int
    vehicles: dict[str, list[int]]


def detect_blocks(ws, header_row: int, vehicle_column: int) -> list[FuelBlock]:
    blocks = []
    row = header_row + 1
    while row <= ws.max_row:
        name = ws.cell(row, 1).value
        # A block title is a non-empty first-column cell with no other values in its row.
        other_values = [ws.cell(row, column).value for column in range(2, ws.max_column + 1)]
        if name not in (None, "") and not any(value not in (None, "") for value in other_values):
            total_row = next((candidate for candidate in range(row + 1, ws.max_row + 1) if normalized_text(ws.cell(candidate, 1).value) == "разом:"), None)
            if total_row is not None:
                vehicles: dict[str, list[int]] = {}
                for candidate in range(row + 1, total_row):
                    try:
                        vehicle = normalize_identifier(ws.cell(candidate, vehicle_column).value)
                    except IdentifierNormalizationError:
                        continue
                    vehicles.setdefault(vehicle, []).append(candidate)
                blocks.append(FuelBlock(str(name).strip(), row, total_row, vehicles))
                row = total_row + 1
                continue
        row += 1
    return blocks


def choose_block(fuel_name: object, blocks: Iterable[FuelBlock]) -> tuple[FuelBlock | None, str]:
    ranked = sorted(((fuel_similarity(fuel_name, block.name), block) for block in blocks), key=lambda item: item[0], reverse=True)
    if not ranked or ranked[0][0] <= 0:
        return None, "fuel_block_not_found"
    if len(ranked) > 1 and ranked[0][0] == ranked[1][0]:
        return None, "fuel_block_ambiguous"
    return ranked[0][1], ""


def source_header(ws, blocks: list[FuelBlock]) -> tuple[int, int, list[tuple[int, str]]]:
    target_fuels = {canonical_block_name(block.name) for block in blocks}
    target_fuels.discard(None)
    max_scan_row = min(ws.max_row, 50)
    for first_row in range(1, max_scan_row + 1):
        for height in (1, 2):
            if first_row + height - 1 > max_scan_row:
                continue
            vehicle_columns = []
            fuel_columns: list[tuple[int, str]] = []
            for column in range(1, ws.max_column + 1):
                values = [ws.cell(row, column).value for row in range(first_row, first_row + height)]
                fragments = [canonical_vehicle_header(value) for value in values if value not in (None, "")]
                combined = canonical_vehicle_header(" ".join(fragments))
                if any(fragment in VEHICLE_HEADER_ALIASES for fragment in fragments) or combined in VEHICLE_HEADER_ALIASES:
                    vehicle_columns.append(column)
                for value in reversed(values):
                    fuel = canonical_fuel_header(value)
                    if fuel and fuel in target_fuels:
                        fuel_columns.append((column, str(value).strip()))
                        break
            unique_fuels = list(dict.fromkeys(fuel_columns))
            if len(vehicle_columns) > 1:
                raise ValueError(f"Неоднозначна колонка номера на аркуші {ws.title!r}, рядки {first_row}-{first_row + height - 1}")
            if len(vehicle_columns) == 1 and unique_fuels:
                return first_row + height - 1, vehicle_columns[0], unique_fuels
    raise ValueError(f"Не знайдено заголовки джерела на аркуші {ws.title!r}")


def numeric_amount(value: object) -> float | int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and value != 0:
        return value
    return None


def build_operations(source_path: Path, source_kind: str, blocks: list[FuelBlock], target_columns: dict[str, int]) -> list[dict[str, object]]:
    # Normal in-memory mode keeps random cell access fast. The workbook is never saved.
    workbook = open_input_workbook(source_path, data_only=True)
    operations = []
    try:
        for ws in workbook.worksheets:
            try:
                header_row, vehicle_column, fuels = source_header(ws, blocks)
            except ValueError:
                continue
            for row in range(header_row + 1, ws.max_row + 1):
                raw_vehicle = ws.cell(row, vehicle_column).value
                try:
                    vehicle = normalize_identifier(raw_vehicle)
                except IdentifierNormalizationError:
                    vehicle = ""
                for fuel_column, fuel_name in fuels:
                    raw_amount = ws.cell(row, fuel_column).value
                    amount = numeric_amount(raw_amount)
                    if amount is None:
                        if raw_amount not in (None, "", 0):
                            operations.append({
                                "operation": "fuel", "source": f"{source_kind}: {source_path.name} / {ws.title}",
                                "source_type": source_kind.upper(), "source_file": str(source_path.resolve()),
                                "source_sheet": ws.title, "source_row": row,
                                "vehicle_number": str(raw_vehicle or "").strip(), "fuel_type": fuel_name,
                                "amount": raw_amount, "detected_block_name": "", "detected_target_row": "",
                                "detected_target_column": get_column_letter(target_columns[source_kind]),
                                "target_cell": "", "status": "invalid_amount",
                            })
                        continue
                    block, status = choose_block(fuel_name, blocks)
                    target_row = None
                    block_name = ""
                    if block is not None:
                        block_name = block.name
                        candidates = block.vehicles.get(vehicle, []) if vehicle else []
                        if not vehicle:
                            status = "vehicle_number_missing"
                        elif not candidates:
                            status = "vehicle_not_found"
                        elif len(candidates) > 1:
                            status = "vehicle_ambiguous"
                        else:
                            target_row = candidates[0]
                            status = "planned"
                    target_column = target_columns[source_kind]
                    operations.append({
                        "operation": "fuel",
                        "source": f"{source_kind}: {source_path.name} / {ws.title}",
                        "source_type": source_kind.upper(),
                        "source_file": str(source_path.resolve()),
                        "source_sheet": ws.title,
                        "source_row": row,
                        "vehicle_number": str(raw_vehicle or "").strip(),
                        "fuel_type": fuel_name,
                        "amount": amount,
                        "detected_block_name": block_name,
                        "detected_target_row": target_row or "",
                        "detected_target_column": get_column_letter(target_column),
                        "target_cell": f"{get_column_letter(target_column)}{target_row}" if target_row else "",
                        "status": status,
                    })
    finally:
        workbook.close()
    return operations


def run_dry_run(target_path: Path, sources: list[tuple[Path, str]], output_file: Path) -> dict[str, int]:
    target_book = load_workbook(target_path, read_only=False, data_only=False)
    try:
        if TARGET_SHEET not in target_book.sheetnames:
            raise SystemExit(f"Немає аркуша {TARGET_SHEET!r}")
        target_sheet = target_book[TARGET_SHEET]
        header_row, target_columns = find_target_header(target_sheet)
        if any(source_kind == "other_unit" for _, source_kind in sources):
            target_columns["other_unit"] = find_other_unit_column(target_sheet, header_row)
        blocks = detect_blocks(target_sheet, header_row, target_columns["vehicle"])
        if not blocks:
            raise SystemExit("Не знайдено жодного паливного блоку")
        oil_columns = find_oil_target_columns(target_sheet)

        operations = []
        for source_path, source_kind in sources:
            operations.extend(build_operations(source_path, source_kind, blocks, target_columns))
            operations.extend(build_oil_operations(source_path, source_kind, blocks, oil_columns))
    finally:
        target_book.close()

    output_file.parent.mkdir(parents=True, exist_ok=True)
    with output_file.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=REPORT_FIELDS)
        writer.writeheader()
        writer.writerows(protect_identifier_fields(operations, {"vehicle_number"}))

    planned = sum(item["status"] == "planned" for item in operations)
    oil_rows = [item for item in operations if item.get("operation") == "oil"]
    oil_exact = [item for item in oil_rows if item["status"] in {"oil_planned", "oil_column_not_found"}]
    oil_groups, oil_totals = aggregate_oil_operations(oil_rows)
    planned_oil_groups = [item for item in oil_groups.values() if "oil_column_not_found" not in item["statuses"]]
    unknown = {item["oil_nomenclature"] for item in oil_rows if item["status"] == "oil_column_not_found"}
    return {
        "operations": len(operations), "planned": planned, "skipped": len(operations) - planned,
        "oil_operations": len(oil_rows),
        "oil_exact_vehicle_matches": len(oil_exact),
        "oil_exact_vehicles": len(oil_totals),
        "oil_unknown_nomenclatures": len(unknown),
        "oil_planned_writes": len(planned_oil_groups) + 2 * len(oil_totals),
    }


def main() -> None:
    target_path = find_one(TARGET_PATTERN)
    sources = [
        (find_one("*пзп*.xlsx"), "pzp"),
        (find_one("*склад*.xlsx"), "warehouse"),
    ]
    summary = run_dry_run(target_path, sources, OUTPUT_FILE)
    print(f"Операцій: {summary['operations']}; planned: {summary['planned']}; проблемних: {summary['skipped']}")
    print(f"Dry-run звіт: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
