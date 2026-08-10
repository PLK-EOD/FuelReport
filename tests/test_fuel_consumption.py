from __future__ import annotations

import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from write_report import apply_fuel_consumption


class FuelConsumptionTests(unittest.TestCase):
    def cell(self, value=None):
        workbook = Workbook()
        cell = workbook.active["A1"]
        cell.value = value
        self.addCleanup(workbook.close)
        return cell

    def test_pzp_plus_warehouse(self):
        cell = self.cell()
        self.assertEqual(apply_fuel_consumption(cell, 120, 80), ("written", None, 200, True))
        self.assertEqual(cell.value, 200)

    def test_only_pzp(self):
        cell = self.cell(0)
        status, _, calculated, _ = apply_fuel_consumption(cell, 120, 0)
        self.assertEqual((status, calculated, cell.value), ("written", 120, 120))

    def test_only_warehouse(self):
        cell = self.cell(0)
        status, _, calculated, _ = apply_fuel_consumption(cell, 0, 80)
        self.assertEqual((status, calculated, cell.value), ("written", 80, 80))

    def test_both_zero(self):
        cell = self.cell()
        status, _, calculated, _ = apply_fuel_consumption(cell, 0, 0)
        self.assertEqual((status, calculated, cell.value), ("written", 0, 0))

    def test_already_correct(self):
        cell = self.cell(200)
        self.assertEqual(apply_fuel_consumption(cell, 120, 80)[0], "already_correct")
        self.assertEqual(cell.value, 200)

    def test_conflict_nonzero(self):
        cell = self.cell(199)
        status, old, calculated, changed = apply_fuel_consumption(cell, 120, 80)
        self.assertEqual((status, old, calculated, changed), ("conflict_nonzero", 199, 200, False))
        self.assertEqual(cell.value, 199)

    def test_protected_formula(self):
        cell = self.cell("=D1+F1")
        status, old, calculated, changed = apply_fuel_consumption(cell, 120, 80)
        self.assertEqual((status, old, calculated, changed), ("protected_formula", "=D1+F1", 200, False))
        self.assertEqual(cell.value, "=D1+F1")


if __name__ == "__main__":
    unittest.main()
