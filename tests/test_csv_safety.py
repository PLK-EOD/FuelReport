from __future__ import annotations

import csv
import io
import sys
import unittest
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from csv_safety import decode_excel_safe_identifier, excel_safe_identifier, protect_identifier_fields


class CsvSafetyTests(unittest.TestCase):
    def test_excel_safe_identifier_round_trip(self):
        encoded = excel_safe_identifier("3002E1")
        self.assertEqual(encoded, '="3002E1"')
        self.assertEqual(decode_excel_safe_identifier(encoded), "3002E1")

    def test_identifier_csv_field_is_controlled_text_formula(self):
        stream = io.StringIO(newline="")
        writer = csv.DictWriter(stream, fieldnames=["normalized_value"])
        writer.writeheader()
        writer.writerows(protect_identifier_fields([{"normalized_value": "3002E1"}], {"normalized_value"}))
        stream.seek(0)
        exported = next(csv.DictReader(stream))["normalized_value"]
        self.assertEqual(exported, '="3002E1"')
        self.assertEqual(decode_excel_safe_identifier(exported), "3002E1")
        self.assertNotEqual(decode_excel_safe_identifier(exported), "30020")

    def test_quotes_and_formula_prefixes_cannot_escape_text_formula(self):
        raw = '=1+1"&HYPERLINK("https://invalid")'
        encoded = excel_safe_identifier(raw)
        self.assertTrue(encoded.startswith('="') and encoded.endswith('"'))
        self.assertEqual(decode_excel_safe_identifier(encoded), raw)

    def test_decoder_does_not_evaluate_arbitrary_formulas(self):
        self.assertEqual(decode_excel_safe_identifier("=1+1"), "=1+1")
        self.assertEqual(decode_excel_safe_identifier("@SUM(A1:A2)"), "@SUM(A1:A2)")


if __name__ == "__main__":
    unittest.main()
