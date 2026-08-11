"""Structured validation issues, presentation helpers and XLSX export."""

from __future__ import annotations

from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


LEGACY_TO_SEVERITY = {
    "BLOCKING_ERROR": "CRITICAL",
    "ROW_ERROR": "ERROR",
    "WARNING": "WARNING",
    "AUTO_NORMALIZED": "INFO",
    "OK": "INFO",
}
SEVERITY_ORDER = {"CRITICAL": 0, "ERROR": 1, "WARNING": 2, "INFO": 3}
REPORT_COLUMNS = (
    "Severity",
    "Blocking",
    "Problem Type",
    "Source Type",
    "Source File",
    "Sheet",
    "Row",
    "Column / Field",
    "Original Value",
    "Normalized Value",
    "Message",
)


@dataclass(frozen=True)
class ValidationIssue:
    severity: str
    problem_type: str
    source_type: str = ""
    source_file: str = ""
    source_sheet: str = ""
    source_row: int | None = None
    source_column: str = ""
    original_value: str = ""
    normalized_value: str = ""
    message: str = ""
    blocking: bool = False
    legacy_severity: str = ""
    cell: str = ""
    excel_type: str = ""

    @classmethod
    def from_validation_cell(
        cls,
        legacy_severity: str,
        source_type: str,
        path: Path,
        worksheet,
        cell,
        problem_type: str,
        message: str,
        normalized_value: object = "",
        excel_value_type: str = "",
    ) -> "ValidationIssue":
        return cls(
            severity=LEGACY_TO_SEVERITY.get(legacy_severity, "INFO"),
            problem_type=problem_type,
            source_type=source_type or "",
            source_file=path.name if path else "",
            source_sheet=worksheet.title if worksheet is not None else "",
            source_row=cell.row if cell is not None else None,
            source_column=(getattr(cell, "column_letter", "") or get_column_letter(cell.column)) if cell is not None else "",
            original_value="" if cell is None or cell.value is None else str(cell.value),
            normalized_value="" if normalized_value is None else str(normalized_value),
            message=message or "",
            blocking=legacy_severity == "BLOCKING_ERROR",
            legacy_severity=legacy_severity,
            cell=cell.coordinate if cell is not None else "",
            excel_type=excel_value_type,
        )

    def to_dict(self) -> dict[str, object]:
        return asdict(self)

    def to_legacy_csv_row(self) -> dict[str, object]:
        return {
            "severity": self.legacy_severity,
            "source_type": self.source_type,
            "file_name": self.source_file,
            "sheet_name": self.source_sheet,
            "cell": self.cell,
            "original_value": self.original_value,
            "normalized_value": self.normalized_value,
            "excel_type": self.excel_type,
            "issue_code": self.problem_type,
            "description": self.message,
        }


def issue_sort_key(issue: ValidationIssue | dict[str, object]) -> tuple[object, ...]:
    value = issue.to_dict() if isinstance(issue, ValidationIssue) else issue
    return (
        SEVERITY_ORDER.get(str(value.get("severity", "INFO")), 99),
        str(value.get("source_file", "")).casefold(),
        str(value.get("source_sheet", "")).casefold(),
        value.get("source_row") if isinstance(value.get("source_row"), int) else 10**12,
        str(value.get("problem_type", "")),
    )


def sorted_issues(issues: Iterable[ValidationIssue | dict[str, object]]) -> list[dict[str, object]]:
    values = [issue.to_dict() if isinstance(issue, ValidationIssue) else dict(issue) for issue in issues]
    return sorted(values, key=issue_sort_key)


def display_value(value: object) -> str:
    return "—" if value in (None, "") else str(value)


def format_issue(issue: ValidationIssue | dict[str, object]) -> str:
    value = issue.to_dict() if isinstance(issue, ValidationIssue) else issue
    labels = {"CRITICAL": "КРИТИЧНА", "ERROR": "ПОМИЛКА", "WARNING": "ПОПЕРЕДЖЕННЯ", "INFO": "ІНФОРМАЦІЯ"}
    lines = [
        f"[{labels.get(str(value.get('severity', 'INFO')), 'ІНФОРМАЦІЯ')}]",
        f"Файл: {display_value(value.get('source_file'))}",
        f"Аркуш: {display_value(value.get('source_sheet'))}",
        f"Рядок: {display_value(value.get('source_row'))}",
        f"Поле/колонка: {display_value(value.get('source_column'))}",
    ]
    original = value.get("original_value")
    normalized = value.get("normalized_value")
    if normalized not in (None, "") and str(normalized) != str(original or ""):
        lines.extend((f"Оригінал: {display_value(original)}", f"Нормалізовано: {display_value(normalized)}"))
    else:
        lines.append(f"Значення: {display_value(original)}")
    lines.extend((f"Тип: {display_value(value.get('problem_type'))}", f"Причина: {display_value(value.get('message'))}"))
    return "\n".join(lines)


def visible_issues(
    issues: Iterable[ValidationIssue | dict[str, object]],
    severity: str = "ALL",
    show_all: bool = False,
    compact_limit: int = 20,
) -> tuple[list[dict[str, object]], int]:
    ordered = sorted_issues(issues)
    if severity != "ALL":
        ordered = [issue for issue in ordered if issue.get("severity") == severity]
    if show_all or severity == "CRITICAL":
        return ordered, 0
    critical = [issue for issue in ordered if issue.get("severity") == "CRITICAL"]
    remainder = [issue for issue in ordered if issue.get("severity") != "CRITICAL"]
    shown = critical + remainder[:compact_limit]
    return shown, max(0, len(ordered) - len(shown))


def export_validation_report(
    issues: Iterable[ValidationIssue | dict[str, object]],
    output_dir: Path,
    timestamp: datetime | None = None,
) -> Path:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = (timestamp or datetime.now()).strftime("%Y%m%d_%H%M%S")
    path = output_dir / f"FuelReport_validation_report_{stamp}.xlsx"
    if path.exists():
        suffix = 2
        while (candidate := output_dir / f"FuelReport_validation_report_{stamp}_{suffix}.xlsx").exists():
            suffix += 1
        path = candidate

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Validation Issues"
    worksheet.append(REPORT_COLUMNS)
    fills = {
        "CRITICAL": PatternFill("solid", fgColor="F4CCCC"),
        "ERROR": PatternFill("solid", fgColor="FCE5CD"),
        "WARNING": PatternFill("solid", fgColor="FFF2CC"),
        "INFO": PatternFill("solid", fgColor="D9EAF7"),
    }
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="44546A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for issue in sorted_issues(issues):
        worksheet.append((
            issue.get("severity", "INFO"),
            "TRUE" if issue.get("blocking") else "FALSE",
            issue.get("problem_type", ""),
            issue.get("source_type", ""),
            issue.get("source_file", ""),
            issue.get("source_sheet", ""),
            issue.get("source_row") or "",
            issue.get("source_column", ""),
            issue.get("original_value", ""),
            issue.get("normalized_value", ""),
            issue.get("message", ""),
        ))
        row_number = worksheet.max_row
        fill = fills.get(str(issue.get("severity", "INFO")), fills["INFO"])
        for cell in worksheet[row_number]:
            cell.fill = fill
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    widths = (12, 10, 28, 16, 34, 22, 10, 18, 24, 24, 60)
    for index, width in enumerate(widths, 1):
        worksheet.column_dimensions[get_column_letter(index)].width = width
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    workbook.save(path)
    workbook.close()
    return path
