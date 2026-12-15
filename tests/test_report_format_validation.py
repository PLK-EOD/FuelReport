import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from workflow import check_files, generate
from write_report import TARGET_SHEET, validate


class ReportFormatValidationTests(unittest.TestCase):
    def test_full_generation_writes_958_values_including_cells_absent_from_xml(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "template.xlsx"
            pzp = root / "pzp.xlsx"
            warehouse = root / "warehouse.xlsx"

            workbook = Workbook()
            sheet = workbook.active
            sheet.title = TARGET_SHEET
            sheet.append([
                "Реєстраційний номер", "Отримано з ПЗП", "Заправлено зі складу частини",
                "Витрата пального", "Отримано масла", "Витрачено масла", "Залишок масла",
            ])
            sheet.append(["ДП"])
            for index in range(320):
                sheet.append([f"CAR{index:04}", 0, 0, None if index < 16 else 0])
            sheet.append(["Разом:", None, None, "=SUM(D3:D322)"])
            sheet["D322"].number_format = "0.00"
            workbook.save(source)
            workbook.close()
            original_bytes = source.read_bytes()

            missing_cells = {f"D{row}" for row in range(3, 19)}
            with ZipFile(source) as archive:
                xml = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
                stored_cells = {cell.attrib["r"] for cell in xml.findall(".//{*}c")}
            self.assertTrue(missing_cells.isdisjoint(stored_cells))

            for path, count, amount in ((pzp, 320, 10), (warehouse, 318, 5)):
                workbook = Workbook()
                sheet = workbook.active
                sheet.append(["Номер", "ДП"])
                for index in range(count):
                    sheet.append([f"CAR{index:04}", amount])
                workbook.save(path)
                workbook.close()

            self.assertEqual(check_files(source, [pzp], [warehouse], root)["blocking_errors"], 0)
            result = generate(source, [pzp], [warehouse], root)
            report = result["validation_file"].read_text(encoding="utf-8")
            self.assertTrue(result["validation_pass"], report)
            self.assertEqual((result["written"], result["consumption_written"]), (638, 320))
            self.assertIn("Змінено значень: 958; дозволених записів: 958 — PASS", report)
            self.assertIn("Зміни форматування: немає — PASS", report)
            self.assertIn("ЗАГАЛЬНИЙ РЕЗУЛЬТАТ: PASS", report)
            self.assertEqual(source.read_bytes(), original_bytes)

            workbook = load_workbook(result["output_file"])
            try:
                sheet = workbook[TARGET_SHEET]
                for coordinate in missing_cells:
                    self.assertEqual(sheet[coordinate].value, 15)
                self.assertEqual(sheet["D322"].number_format, "0.00")
            finally:
                workbook.close()

    def test_detects_format_changes_when_style_ids_match(self):
        style_changes = (
            ("font", Font(bold=True), Font(italic=True)),
            ("fill", PatternFill("solid", fgColor="FF0000"), PatternFill("solid", fgColor="00FF00")),
            ("border", Border(left=Side(style="thin")), Border(left=Side(style="thick"))),
            ("alignment", Alignment(horizontal="left"), Alignment(horizontal="right")),
            ("number_format", '0.0 "kg"', '0.0 "L"'),
            ("protection", Protection(locked=False), Protection(hidden=True)),
        )
        with tempfile.TemporaryDirectory() as directory:
            source, result, report = [Path(directory) / name for name in ("input.xlsx", "output.xlsx", "report.txt")]
            for attribute, before, after in style_changes:
                with self.subTest(attribute=attribute):
                    style_ids = []
                    for path, style in ((source, before), (result, after)):
                        workbook = Workbook()
                        cell = workbook.active["A1"]
                        cell.value = 10
                        setattr(cell, attribute, style)
                        style_ids.append(cell.style_id)
                        workbook.save(path)
                        workbook.close()
                    self.assertEqual(*style_ids)
                    self.assertFalse(validate(source, set(), [], result, report))
                    self.assertIn("Зміни форматування: [('Sheet', 'A1')] — FAIL", report.read_text(encoding="utf-8"))

    def test_accepts_equivalent_formatting_with_different_style_ids(self):
        with tempfile.TemporaryDirectory() as directory:
            source, result, report = [Path(directory) / name for name in ("input.xlsx", "output.xlsx", "report.txt")]
            style_ids = []
            for path, registration_order in ((source, ("A1", "A2")), (result, ("A2", "A1"))):
                workbook = Workbook()
                sheet = workbook.active
                sheet.append([10])
                sheet.append([20])
                fonts = {"A1": Font(bold=True), "A2": Font(italic=True)}
                registered_ids = {}
                for coordinate in registration_order:
                    sheet[coordinate].font = fonts[coordinate]
                    registered_ids[coordinate] = sheet[coordinate].style_id
                style_ids.append(registered_ids["A1"])
                workbook.save(path)
                workbook.close()
            self.assertNotEqual(*style_ids)
            self.assertTrue(validate(source, set(), [], result, report), report.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
