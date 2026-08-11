from __future__ import annotations

import hashlib
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from workflow import check_files, generate
from oil_support import find_oil_target_columns
from write_report import find_headers


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class GuiWorkflowRegressionTests(unittest.TestCase):
    def test_selected_file_cycle_matches_previous_result(self):
        input_dir = PROJECT_DIR / "input_anonymized"
        report = next(input_dir.glob("ДОНЕСЕННЯ*.xlsx"))
        pzp = [next(input_dir.glob("*пзп*.xlsx"))]
        warehouse = [next(input_dir.glob("*склад*.xlsx"))]
        sources = [report, *pzp, *warehouse]
        hashes_before = {path: digest(path) for path in sources}
        baseline_path = PROJECT_DIR / "output" / "report_test_filled.xlsx"

        with tempfile.TemporaryDirectory() as directory:
            output_dir = Path(directory)
            validation_progress = []
            validation = check_files(report, pzp, warehouse, output_dir, progress_callback=validation_progress.append)
            self.assertEqual(validation["blocking_errors"], 0)
            generation_progress = []
            result = generate(report, pzp, warehouse, output_dir, progress_callback=generation_progress.append)
            self.assertEqual(result["written"], 444)
            self.assertEqual(result["already_correct"], 13)
            self.assertEqual(result["skipped"], 7)
            self.assertEqual(result["conflict_nonzero"], 0)
            self.assertEqual(result["protected_formula"], 0)
            self.assertEqual(result["not_found"], 0)
            self.assertGreater(result["consumption_written"], 0)
            self.assertTrue(result["validation_pass"])
            self.assertEqual(validation_progress[-1].percentage, 100)
            self.assertEqual(generation_progress[-1].percentage, 100)
            self.assertEqual(generation_progress[-1].message, "Донесення успішно сформовано.")
            stages = [update.stage for update in generation_progress]
            self.assertIn("Підготовка", stages)
            self.assertIn("Читання файлів", stages)
            self.assertIn("Формування донесення", stages)
            self.assertIn("Створення оброблених копій", stages)
            self.assertIn("Збереження результатів", stages)

            baseline = load_workbook(baseline_path, data_only=False)
            generated = load_workbook(result["output_file"], data_only=False)
            try:
                self.assertEqual(baseline.sheetnames, generated.sheetnames)
                for name in baseline.sheetnames:
                    left, right = baseline[name], generated[name]
                    self.assertEqual((left.max_row, left.max_column), (right.max_row, right.max_column))
                    self.assertEqual(sorted(map(str, left.merged_cells.ranges)), sorted(map(str, right.merged_cells.ranges)))
                    allowed_feature_columns = set()
                    if name == "Табл витрати":
                        allowed_feature_columns.add(find_headers(right)[1]["consumption"])
                        oil_columns = find_oil_target_columns(right)
                        allowed_feature_columns.update((oil_columns["received"], oil_columns["used"]))
                        allowed_feature_columns.update(oil_columns["nomenclatures"].values())
                    for row in range(1, left.max_row + 1):
                        for column in range(1, left.max_column + 1):
                            if column not in allowed_feature_columns:
                                self.assertEqual(left.cell(row, column).value, right.cell(row, column).value)
                            self.assertEqual(left.cell(row, column).style_id, right.cell(row, column).style_id)
            finally:
                baseline.close()
                generated.close()

        self.assertEqual(hashes_before, {path: digest(path) for path in sources})


if __name__ == "__main__":
    unittest.main()
