from __future__ import annotations

import inspect
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from gui import FuelReportApp, blocking_validation_message, critical_issue_count, validation_presentation
from ui.dialogs import validation_details_dialog
from validation_issues import (
    REPORT_COLUMNS,
    ValidationIssue,
    export_validation_report,
    format_issue,
    sorted_issues,
    visible_issues,
)


class ValidationIssueTests(unittest.TestCase):
    def _cell_issue(self, legacy="BLOCKING_ERROR", *, value="АА1234", normalized="AA1234"):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Лист1"
        cell = worksheet["C248"]
        cell.value = value
        issue = ValidationIssue.from_validation_cell(
            legacy,
            "PZP",
            Path("Роздатка_01.xlsx"),
            worksheet,
            cell,
            "DUPLICATE_IN_FUEL_BLOCK",
            "Неоднозначний дубль — знайдено декілька можливих відповідностей.",
            normalized,
            "text",
        )
        workbook.close()
        return issue

    def test_critical_issue_has_complete_traceability_and_blocking_flag(self):
        issue = self._cell_issue()
        self.assertEqual(issue.severity, "CRITICAL")
        self.assertTrue(issue.blocking)
        self.assertEqual((issue.source_type, issue.source_file, issue.source_sheet, issue.source_row, issue.source_column),
                         ("PZP", "Роздатка_01.xlsx", "Лист1", 248, "C"))
        self.assertEqual((issue.original_value, issue.normalized_value), ("АА1234", "AA1234"))

    def test_missing_sheet_row_and_metadata_are_safe(self):
        issue = ValidationIssue.from_validation_cell(
            "BLOCKING_ERROR", "REPORT", Path("report.xlsx"), None, None,
            "MISSING_SHEET", "Аркуш не знайдено",
        )
        rendered = format_issue(issue)
        self.assertIn("Аркуш: —", rendered)
        self.assertIn("Рядок: —", rendered)
        self.assertIn("Поле/колонка: —", rendered)
        self.assertIn("Значення: —", rendered)

    def test_multiple_severity_levels_sort_critical_first(self):
        issues = [
            ValidationIssue("WARNING", "WARN", message="warning"),
            ValidationIssue("INFO", "INFO", message="info"),
            ValidationIssue("ERROR", "ERROR", message="error"),
            self._cell_issue(),
            ValidationIssue("CRITICAL", "SECOND", message="critical", blocking=True),
        ]
        ordered = sorted_issues(issues)
        self.assertEqual([row["severity"] for row in ordered], ["CRITICAL", "CRITICAL", "ERROR", "WARNING", "INFO"])
        self.assertEqual(sum(bool(row["blocking"]) for row in ordered), 2)

    def test_critical_counter_and_dynamic_blocking_message(self):
        summary = {"blocking_errors": 2, "critical_issues": 2}
        self.assertEqual(critical_issue_count(summary), 2)
        self.assertIn("виявлено 2 критичні помилки", blocking_validation_message(summary))
        self.assertIn("Деталі перевірки", inspect.getsource(FuelReportApp._build_validation_card))
        self.assertIn("Відкрити проблеми", inspect.getsource(validation_presentation))

    def test_compact_main_summary_for_pass_warnings_and_critical(self):
        passed = validation_presentation({"blocking_errors": 0, "issues": []})
        warning = validation_presentation({"blocking_errors": 0, "issues": [{"severity": "WARNING"}]})
        critical = validation_presentation({"blocking_errors": 2, "critical_issues": 2, "issues": []})
        self.assertIn("Критичних проблем не виявлено", passed["message"])
        self.assertIn("Потребують уваги: 1", warning["message"])
        self.assertIn("Формування заблоковано", critical["message"])
        self.assertEqual(critical["button"], "Відкрити проблеми")

    def test_large_warning_list_is_compact_until_show_all(self):
        issues = [ValidationIssue("CRITICAL", "BLOCK", blocking=True).to_dict()]
        issues.extend(ValidationIssue("WARNING", f"WARN_{index}").to_dict() for index in range(100))
        shown, hidden = visible_issues(issues)
        self.assertEqual(len(shown), 21)
        self.assertEqual(hidden, 80)
        all_warnings, hidden = visible_issues(issues, "WARNING", show_all=True)
        self.assertEqual((len(all_warnings), hidden), (100, 0))

    def test_dialog_has_filters_show_all_and_safe_export_failure(self):
        source = inspect.getsource(validation_details_dialog)
        for label in ("Усі", "Критичні", "Помилки", "Попередження", "Показати всі проблеми", "Експортувати звіт перевірки"):
            self.assertIn(label, source)
        self.assertIn("except Exception", source)

    def test_export_xlsx_columns_sorting_and_unicode(self):
        issues = [
            ValidationIssue("WARNING", "UNICODE", "PZP", "роздатка.xlsx", "Аркуш", 7, "Б", "КИЇВ", "KYIV", "Кирилиця/латиниця"),
            self._cell_issue(),
            ValidationIssue("ERROR", "INVALID_AMOUNT", "WAREHOUSE", "склад.xlsx", "Дані", 9, "D", "abc", "", "Некоректна кількість"),
        ]
        with tempfile.TemporaryDirectory() as directory:
            path = export_validation_report(issues, Path(directory), datetime(2026, 8, 11, 16, 5, 9))
            self.assertEqual(path.name, "FuelReport_validation_report_20260811_160509.xlsx")
            workbook = load_workbook(path)
            worksheet = workbook["Validation Issues"]
            self.assertEqual(tuple(cell.value for cell in worksheet[1]), REPORT_COLUMNS)
            self.assertEqual([worksheet.cell(row, 1).value for row in range(2, 5)], ["CRITICAL", "ERROR", "WARNING"])
            self.assertEqual(worksheet["E4"].value, "роздатка.xlsx")
            self.assertEqual(worksheet["K4"].value, "Кирилиця/латиниця")
            workbook.close()

    def test_empty_validation_report_has_headers_only(self):
        with tempfile.TemporaryDirectory() as directory:
            path = export_validation_report([], Path(directory), datetime(2026, 8, 11, 16, 6, 0))
            workbook = load_workbook(path)
            worksheet = workbook["Validation Issues"]
            self.assertEqual(worksheet.max_row, 1)
            self.assertEqual(tuple(cell.value for cell in worksheet[1]), REPORT_COLUMNS)
            workbook.close()


if __name__ == "__main__":
    unittest.main()
