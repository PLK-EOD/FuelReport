from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import xlwt
from openpyxl import Workbook

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from dry_run import FuelBlock, source_header
from identifier_normalizer import IdentifierNormalizationError, normalize_identifier
from identifier_validator import validate_selected_files
from input_workbook import open_input_workbook
from workflow import validate_inputs


BLOCKS = [
    FuelBlock("Автомобільний бензин А-95", 2, 4, {"CAR1": [3]}),
    FuelBlock("Дизельне пальне", 5, 7, {"CAR1": [6]}),
]


class InputFormatTests(unittest.TestCase):
    def _xlsx(self, directory: str, rows: list[list[object]], name="source.xlsx") -> Path:
        path = Path(directory) / name
        workbook = Workbook()
        sheet = workbook.active
        for row in rows:
            sheet.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def _xls(self, directory: str, rows: list[list[object]], name="source.xls") -> Path:
        path = Path(directory) / name
        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet("Роздатка")
        for row_index, row in enumerate(rows):
            for column_index, value in enumerate(row):
                sheet.write(row_index, column_index, value)
        workbook.save(str(path))
        return path

    def test_working_warehouse_xlsx_header(self):
        path = next((PROJECT_DIR / "input_anonymized").glob("*склад*.xlsx"))
        workbook = open_input_workbook(path, data_only=True)
        try:
            header_row, vehicle_column, fuels = source_header(workbook.worksheets[0], BLOCKS)
        finally:
            workbook.close()
        self.assertEqual(header_row, 1)
        self.assertEqual(vehicle_column, 2)
        self.assertEqual({name for _, name in fuels}, {"А-95", "ДП"})

    def test_working_pzp_xlsx_header(self):
        path = next((PROJECT_DIR / "input_anonymized").glob("*пзп*.xlsx"))
        workbook = open_input_workbook(path, data_only=True)
        try:
            header_row, vehicle_column, fuels = source_header(workbook.worksheets[0], BLOCKS)
        finally:
            workbook.close()
        self.assertEqual(header_row, 1)
        self.assertEqual(vehicle_column, 3)
        self.assertEqual({name for _, name in fuels}, {"А-95", "ДП"})

    def test_legacy_warehouse_xls(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._xls(directory, [["Службовий рядок"], [], ["Марка", "Номер", "А-95", "ДП"], ["ТЗ", "CAR1", 10, 20]])
            workbook = open_input_workbook(path, data_only=True)
            try:
                header = source_header(workbook.worksheets[0], BLOCKS)
                self.assertEqual(workbook.worksheets[0].cell(4, 2).raw_value, "CAR1")
            finally:
                workbook.close()
            self.assertEqual(header[0:2], (3, 2))

    def test_header_on_another_row_and_line_break(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._xlsx(directory, [["Звіт"], [], [], ["Марка", "Номер\nмашини", "А-95"], ["ТЗ", "CAR1", 10]])
            workbook = open_input_workbook(path, data_only=True)
            try:
                self.assertEqual(source_header(workbook.worksheets[0], BLOCKS)[0:2], (4, 2))
            finally:
                workbook.close()

    def test_mixed_latin_cyrillic_vehicle_header(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._xlsx(directory, [["Марка", "Hомер", "А-95", "ДП"], ["ТЗ", "CAR1", 10, 20]])
            workbook = open_input_workbook(path, data_only=True)
            try:
                header = source_header(workbook.worksheets[0], BLOCKS)
            finally:
                workbook.close()
            self.assertEqual(header[0:2], (1, 2))
            self.assertEqual({name for _, name in header[2]}, {"А-95", "ДП"})

    def test_deterministic_two_row_header(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._xlsx(directory, [["Марка", "Номер", "ПММ"], ["", "машини", "ДП"], ["ТЗ", "CAR1", 10]])
            workbook = open_input_workbook(path, data_only=True)
            try:
                self.assertEqual(source_header(workbook.worksheets[0], BLOCKS)[0:2], (2, 2))
            finally:
                workbook.close()

    def test_merged_header_cells_do_not_break_detection(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "merged.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet["A2"] = "Номер машини"
            sheet.merge_cells("A2:A3")
            sheet["B2"] = "ПММ"
            sheet["B3"] = "ДП"
            sheet["A4"] = "CAR1"
            sheet["B4"] = 10
            workbook.save(path)
            workbook.close()
            opened = open_input_workbook(path, data_only=True)
            try:
                self.assertEqual(source_header(opened.worksheets[0], BLOCKS)[0:2], (3, 1))
                self.assertIn("A2:A3", opened.worksheets[0].merged_ranges)
            finally:
                opened.close()

    def test_xls_allowed_only_for_distribution_sources(self):
        with tempfile.TemporaryDirectory() as directory:
            report = self._xlsx(directory, [["report"]], "report.xlsx")
            source = self._xls(directory, [["Номер", "ДП"], ["CAR1", 10]])
            output = Path(directory)
            validate_inputs(report, [source], [], output)
            with self.assertRaisesRegex(ValueError, "донесення"):
                validate_inputs(source, [source], [], output)

    def test_xls_date_identifier_remains_date_error(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "date.xls"
            workbook = xlwt.Workbook()
            sheet = workbook.add_sheet("Роздатка")
            sheet.write(0, 0, "Номер")
            sheet.write(0, 1, "ДП")
            date_style = xlwt.easyxf(num_format_str="DD.MM.YYYY")
            sheet.write(1, 0, datetime(2026, 5, 14), date_style)
            sheet.write(1, 1, 10)
            workbook.save(str(path))
            opened = open_input_workbook(path, data_only=False)
            try:
                identifier_cell = opened.worksheets[0].cell(2, 1)
                self.assertTrue(identifier_cell.is_date)
                with self.assertRaisesRegex(IdentifierNormalizationError, "date"):
                    normalize_identifier(identifier_cell.value)
            finally:
                opened.close()

    def test_missing_required_header_is_blocking(self):
        with tempfile.TemporaryDirectory() as directory:
            report = Path(directory) / "report.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Табл витрати"
            sheet.append(["", "Реєстраційний номер", "отримано з ПЗП", "заправлено зі складу"])
            sheet.append(["Дизельне пальне"])
            sheet.append(["ТЗ", "CAR1"])
            sheet.append(["Разом:"])
            workbook.save(report)
            workbook.close()
            source = self._xlsx(directory, [["Марка", "Невідоме поле", "ДП"], ["ТЗ", "CAR1", 10]], "bad.xlsx")
            summary = validate_selected_files(report, [], [source], Path(directory) / "validation.csv")
            self.assertGreater(summary["blocking_errors"], 0)


if __name__ == "__main__":
    unittest.main()
