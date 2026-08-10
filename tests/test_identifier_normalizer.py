from __future__ import annotations

import sys
import unittest
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from identifier_normalizer import IdentifierNormalizationError, normalize_identifier


class IdentifierNormalizerTests(unittest.TestCase):
    def test_e_series_identifiers_remain_text(self):
        examples = {
            "3002 E1": "3002E1",
            "3002 Е1": "3002E1",
            "3004 E1": "3004E1",
            "5144 E1": "5144E1",
            "0010 E2": "0010E2",
        }
        for raw, expected in examples.items():
            with self.subTest(raw=raw):
                actual = normalize_identifier(raw)
                self.assertIs(type(actual), str)
                self.assertEqual(actual, expected)
        self.assertNotEqual(normalize_identifier("3002 E1"), "3.00E+04")
        self.assertNotEqual(normalize_identifier("3002 E1"), "30020")

    def test_e_series_identifiers_do_not_collide(self):
        values = [normalize_identifier(value) for value in ("3002 E1", "3003 E1", "3004 E1", "3005 E1")]
        self.assertEqual(len(set(values)), 4)

    def assertEquivalent(self, *values: object) -> None:
        self.assertEqual(len({normalize_identifier(value) for value in values}), 1)

    def test_cyrillic_latin_pairs(self):
        self.assertEquivalent("0010H2", "0010Н2")
        self.assertEquivalent("0574K2", "0574К2")
        self.assertEquivalent("3002E1", "3002Е1")

    def test_plate_separators(self):
        self.assertEquivalent("6307 К9", "6307К9", "6307-К9")

    def test_optional_number_sign(self):
        self.assertEquivalent("№5.14", "№ 5.14", "5.14")

    def test_unicode_hyphen(self):
        self.assertEquivalent("DJ44–112", "DJ44-112")

    def test_numeric_identifier(self):
        self.assertEquivalent(177955, "177955")
        self.assertEqual(normalize_identifier(177955.0), "177955")

    def test_date_rejected(self):
        with self.assertRaisesRegex(IdentifierNormalizationError, "date"):
            normalize_identifier(datetime(2026, 1, 2))

    def test_formula_rejected(self):
        with self.assertRaisesRegex(IdentifierNormalizationError, "formula"):
            normalize_identifier("=A1")

    def test_empty_rejected(self):
        for value in (None, "", "   "):
            with self.assertRaises(IdentifierNormalizationError):
                normalize_identifier(value)

    def test_invisible_unicode_rejected(self):
        with self.assertRaisesRegex(IdentifierNormalizationError, "invisible_unicode"):
            normalize_identifier("DJ44\u200b-112")


if __name__ == "__main__":
    unittest.main()
