from __future__ import annotations

import csv
import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from gui import formation_allowed
from workflow import check_files, generate


class ValidationPolicyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        input_dir = PROJECT_DIR / "input_anonymized"
        cls.report = next(input_dir.glob("ДОНЕСЕННЯ*.xlsx"))
        cls.pzp = [next(input_dir.glob("*пзп*.xlsx"))]
        cls.warehouse = [next(input_dir.glob("*склад*.xlsx"))]

    def test_current_files_have_row_errors_but_no_blocking_errors(self):
        with tempfile.TemporaryDirectory() as directory:
            result = check_files(self.report, self.pzp, self.warehouse, Path(directory))
            self.assertEqual(result["row_errors"], 7)
            self.assertEqual(result["blocking_errors"], 0)
            self.assertEqual(result["dates"], 5)
            self.assertTrue(formation_allowed(result))

            with (Path(directory) / "identifier_validation.csv").open("r", encoding="utf-8-sig", newline="") as handle:
                rows = list(csv.DictReader(handle))
            codes = [row["issue_code"] for row in rows if row["severity"] == "ROW_ERROR"]
            self.assertEqual(codes.count("DATE_IDENTIFIER"), 5)
            self.assertEqual(codes.count("EMPTY_IDENTIFIER"), 2)

    def test_blocking_errors_disable_formation(self):
        self.assertFalse(formation_allowed({"blocking_errors": 1, "row_errors": 0}))
        self.assertFalse(formation_allowed({"blocking_errors": 2, "row_errors": 7}))

    def test_row_errors_are_appended_to_write_log(self):
        with tempfile.TemporaryDirectory() as directory:
            output_dir = Path(directory)
            check_files(self.report, self.pzp, self.warehouse, output_dir)
            result = generate(self.report, self.pzp, self.warehouse, output_dir)
            self.assertEqual(result["row_errors_skipped"], 7)
            with (output_dir / "write_log.csv").open("r", encoding="utf-8-sig", newline="") as handle:
                rows = list(csv.DictReader(handle))
            self.assertEqual(sum(row["status"] == "skipped_row_error" for row in rows), 7)
            self.assertTrue(result["validation_pass"])


if __name__ == "__main__":
    unittest.main()
