from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from oil_support import (
    aggregate_oil_operations,
    apply_guarded_value,
    build_oil_operations,
    find_oil_target_columns,
    normalize_oil_nomenclature,
)


class OilSupportTests(unittest.TestCase):
    def _source(self, directory: str, name: str, headers: list[str], rows: list[list[object]]) -> Path:
        path = Path(directory) / name
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def _operations(self, path: Path, source: str = "pzp", target_oils=None, vehicles=None):
        blocks = [SimpleNamespace(vehicles=vehicles or {"CAR1": [4]})]
        columns = {"nomenclatures": target_oils or {"5W30": 20, "10W40": 21}}
        return build_oil_operations(path, source, blocks, columns)

    def test_one_vehicle_one_oil(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "5W30"], [["CAR1", 4]])
            operations = self._operations(path)
            grouped, totals = aggregate_oil_operations(operations)
            self.assertEqual(grouped[("CAR1", "5W30")]["amount"], 4)
            self.assertEqual(totals["CAR1"], 4)

    def test_one_vehicle_multiple_oils(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "5W30", "10W-40"], [["CAR1", 4, 6]])
            grouped, totals = aggregate_oil_operations(self._operations(path))
            self.assertEqual(len(grouped), 2)
            self.assertEqual(totals["CAR1"], 10)

    def test_multiple_issues_same_oil(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "SAE 5W30"], [["CAR1", 2], ["CAR1", 3]])
            grouped, totals = aggregate_oil_operations(self._operations(path))
            self.assertEqual(grouped[("CAR1", "5W30")]["amount"], 5)
            self.assertEqual(totals["CAR1"], 5)

    def test_oil_only_in_pzp(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "5W30"], [["CAR1", 1]])
            self.assertEqual(self._operations(path, "pzp")[0]["status"], "oil_planned")

    def test_oil_only_in_warehouse(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "warehouse.xlsx", ["Номер", "5W30"], [["CAR1", 1]])
            self.assertEqual(self._operations(path, "warehouse")[0]["status"], "oil_planned")

    def test_oil_column_not_found(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "15W40"], [["CAR1", 2]])
            operations = self._operations(path, target_oils={"5W30": 20})
            self.assertEqual(operations[0]["status"], "oil_column_not_found")

    def test_already_correct(self):
        cell = Workbook().active["A1"]
        cell.value = 4
        self.assertEqual(apply_guarded_value(cell, 4)[0], "already_correct")

    def test_conflict_nonzero(self):
        cell = Workbook().active["A1"]
        cell.value = 3
        self.assertEqual(apply_guarded_value(cell, 4)[0], "conflict_nonzero")

    def test_protected_formula(self):
        cell = Workbook().active["A1"]
        cell.value = "=1+1"
        self.assertEqual(apply_guarded_value(cell, 2)[0], "protected_formula")

    def test_vehicle_not_found(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self._source(directory, "pzp.xlsx", ["Номер", "5W30"], [["OTHER", 1]])
            self.assertEqual(self._operations(path)[0]["status"], "vehicle_not_found")

    def test_cyrillic_latin_oil_name(self):
        self.assertEqual(normalize_oil_nomenclature("M8B"), "M8B")
        self.assertEqual(normalize_oil_nomenclature("М-8В"), "M8B")
        self.assertEqual(normalize_oil_nomenclature("М8В"), "M8B")

    def test_dynamic_target_headers(self):
        sheet = Workbook().active
        sheet["C3"] = "Отримано масла"
        sheet["F3"] = "Витрачено масла"
        sheet["H3"] = "Залишок масла"
        sheet["J2"] = "SAE 5W-30"
        columns = find_oil_target_columns(sheet)
        self.assertEqual(columns["received"], 3)
        self.assertEqual(columns["used"], 6)
        self.assertEqual(columns["balance"], 8)
        self.assertEqual(columns["nomenclatures"]["5W30"], 10)


if __name__ == "__main__":
    unittest.main()
