import sys
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from dry_run import find_other_unit_column
from workflow import validate_inputs
from write_report import apply_fuel_consumption, source_kind


class OtherUnitTests(unittest.TestCase):
    def test_consumption_includes_other_unit(self):
        cell = Workbook().active["A1"]
        self.assertEqual(apply_fuel_consumption(cell, 100, 50, 30)[2], 180)

    def test_old_consumption_call_is_unchanged(self):
        cell = Workbook().active["A1"]
        self.assertEqual(apply_fuel_consumption(cell, 100, 50)[2], 150)

    def test_exact_other_unit_header_alias(self):
        ws = Workbook().active
        ws.cell(4, 7, "заправлено в іншій в/ч")
        self.assertEqual(find_other_unit_column(ws, 4), 7)

    def test_fuzzy_header_is_rejected(self):
        ws = Workbook().active
        ws.cell(1, 2, "десь заправлено в іншій в/ч приблизно")
        with self.assertRaises(SystemExit):
            find_other_unit_column(ws, 1)

    def test_other_unit_source_marker(self):
        self.assertEqual(source_kind("other_unit: file.xlsx / Sheet"), "other_unit")

    def test_other_unit_alone_satisfies_source_requirement(self):
        with self.assertRaises(FileNotFoundError):
            validate_inputs(Path("missing.xlsx"), [], [], Path.cwd(), [Path("other.xlsx")])


if __name__ == "__main__":
    unittest.main()
