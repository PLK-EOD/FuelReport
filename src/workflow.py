"""GUI-facing orchestration; business logic remains in dry_run/write_report."""

from __future__ import annotations

import csv
import tempfile
from pathlib import Path

from dry_run import run_dry_run
from identifier_validator import validate_selected_files
from write_report import LOG_FIELDS, process_report
from csv_safety import decode_excel_safe_identifier, protect_identifier_fields
from processed_sources import create_processed_sources
from progress import ProgressCallback, ProgressUpdate, emit_progress


REPORT_EXTENSIONS = {".xlsx", ".xlsm"}
SOURCE_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}


def validate_inputs(report: Path, pzp: list[Path], warehouse: list[Path], output_dir: Path, other_unit: list[Path] | None = None) -> None:
    other_unit = other_unit or []
    if not report:
        raise ValueError("Оберіть файл донесення.")
    if not pzp and not warehouse and not other_unit:
        raise ValueError("Додайте хоча б одну роздатку ПЗП або складу.")
    if not output_dir:
        raise ValueError("Оберіть папку результату.")
    for path in [report, *pzp, *warehouse, *other_unit]:
        if not path.is_file():
            raise FileNotFoundError(f"Файл не існує: {path}")
    if report.suffix.casefold() not in REPORT_EXTENSIONS:
        raise ValueError(f"Файл донесення повинен мати формат .xlsx або .xlsm: {report.name}")
    for path in [*pzp, *warehouse, *other_unit]:
        if path.suffix.casefold() not in SOURCE_EXTENSIONS:
            raise ValueError(f"Неправильне розширення роздатки: {path.name}")
    if not output_dir.is_dir():
        raise FileNotFoundError(f"Папка результату недоступна: {output_dir}")


def check_files(
    report: Path,
    pzp: list[Path],
    warehouse: list[Path],
    output_dir: Path,
    other_unit: list[Path] | None = None,
    progress_callback: ProgressCallback | None = None,
) -> dict[str, object]:
    other_unit = other_unit or []
    validate_inputs(report, pzp, warehouse, output_dir, other_unit)
    return validate_selected_files(report, pzp, warehouse, output_dir / "identifier_validation.csv", other_unit, progress_callback)


def generate(
    report: Path,
    pzp: list[Path],
    warehouse: list[Path],
    output_dir: Path,
    other_unit: list[Path] | None = None,
    progress_callback: ProgressCallback | None = None,
) -> dict[str, object]:
    other_unit = other_unit or []
    emit_progress(progress_callback, ProgressUpdate.indeterminate("Підготовка", "Підготовка файлів..."))
    validate_inputs(report, pzp, warehouse, output_dir, other_unit)
    output_file = output_dir / "report_test_filled.xlsx"
    if output_file.exists():
        raise FileExistsError(f"Результат уже існує: {output_file}")
    sources = [(path, "pzp") for path in pzp] + [(path, "warehouse") for path in warehouse] + [(path, "other_unit") for path in other_unit]
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(prefix="dry_run_", suffix=".csv", dir=output_dir, delete=False) as handle:
            temporary_path = Path(handle.name)
        emit_progress(progress_callback, ProgressUpdate.indeterminate("Читання файлів", "Читання файлів..."))
        run_dry_run(report, sources, temporary_path)
        emit_progress(progress_callback, ProgressUpdate.indeterminate("Формування донесення", "Формування донесення..."))
        summary = process_report(report, temporary_path, output_dir)
        validation_csv = output_dir / "identifier_validation.csv"
        row_error_logs = []
        if validation_csv.is_file():
            with validation_csv.open("r", encoding="utf-8-sig", newline="") as handle:
                for row in csv.DictReader(handle):
                    if row.get("severity") != "ROW_ERROR":
                        continue
                    row_error_logs.append({
                        "source": row.get("source_type", ""),
                        "source_rows": row.get("cell", ""),
                        "normalized_identifier": decode_excel_safe_identifier(row.get("normalized_value", "")),
                        "fuel_type": "", "amount": "", "detected_block_name": "",
                        "target_row": "", "target_column": "", "target_cell": "",
                        "old_value": decode_excel_safe_identifier(row.get("original_value", "")), "new_value": "",
                        "status": "skipped_row_error",
                        "details": f"{row.get('issue_code', '')}: {row.get('description', '')}",
                    })
        if row_error_logs:
            with Path(summary["log_file"]).open("a", encoding="utf-8-sig", newline="") as handle:
                writer = csv.DictWriter(handle, fieldnames=LOG_FIELDS)
                writer.writerows(protect_identifier_fields(row_error_logs, {"vehicle_identifier", "normalized_identifier"}))
        summary["row_errors_skipped"] = len(row_error_logs)
        summary["skipped"] += len(row_error_logs)
        if not summary["validation_pass"]:
            summary.update({"processed_files": [], "processed_green": 0, "processed_yellow": 0, "processed_red": 0, "processed_warning": ""})
            emit_progress(progress_callback, ProgressUpdate.failed("Не вдалося підтвердити коректність сформованого донесення."))
            return summary
        try:
            emit_progress(progress_callback, ProgressUpdate.indeterminate("Створення оброблених копій", "Створення оброблених копій..."))
            summary.update(create_processed_sources(temporary_path, Path(summary["log_file"]), output_dir))
            summary["processed_warning"] = ""
        except Exception as error:
            summary.update({"processed_files": [], "processed_green": 0, "processed_yellow": 0, "processed_red": 0})
            summary["processed_warning"] = f"Донесення сформовано, але не вдалося створити опрацьовану копію роздатки: {error}"
        emit_progress(progress_callback, ProgressUpdate.indeterminate("Збереження результатів", "Збереження результатів..."))
        emit_progress(progress_callback, ProgressUpdate.completed("Донесення успішно сформовано."))
        return summary
    finally:
        if temporary_path and temporary_path.exists():
            temporary_path.unlink()
