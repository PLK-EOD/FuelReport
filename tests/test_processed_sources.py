from __future__ import annotations

import csv
import sys
import tempfile
import unittest
from pathlib import Path

import xlwt
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from dry_run import REPORT_FIELDS
from processed_sources import PROCESSED_FIELDS, create_processed_sources, file_sha256
from write_report import LOG_FIELDS


class ProcessedSourcesTests(unittest.TestCase):
    def _source(self, directory, name="pzp.xlsx"):
        path = Path(directory) / name
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["Номер", "ДП"])
        ws.append(["CAR1", 10])
        ws.append(["CAR2", 20])
        ws.append(["MISSING", 30])
        ws.append(["CAR3", 40, 2])
        wb.save(path)
        wb.close()
        return path

    def _xls_source(self, directory):
        path = Path(directory) / "legacy.xls"
        wb = xlwt.Workbook()
        ws = wb.add_sheet("Sheet1")
        for r, row in enumerate((["Номер", "ДП"], ["CAR1", 10])):
            for c, value in enumerate(row):
                ws.write(r, c, value)
        wb.save(str(path))
        return path

    def _dry_row(self, source, row, *, source_type="PZP", operation="fuel", status="planned", vehicle="CAR1", fuel="ДП", oil="", amount=10):
        return {
            "operation": operation, "source": "", "source_type": source_type,
            "source_file": str(source.resolve()), "source_sheet": "Sheet1", "source_row": row,
            "vehicle_number": vehicle, "fuel_type": fuel, "oil_nomenclature": oil, "amount": amount,
            "detected_block_name": "ДП", "detected_target_row": 10,
            "detected_target_column": "D", "target_cell": "D10", "status": status,
        }

    def _log_row(self, *, source="PZP", identifier="CAR1", fuel="ДП", status="written", operation="write_source_amount", oil=""):
        return {
            "operation": operation, "vehicle_identifier": identifier, "normalized_identifier": identifier,
            "source": source, "fuel_type": fuel, "oil_nomenclature": oil, "status": status,
            "target_cell": "D10",
        }

    def _run(self, directory, sources_and_rows, logs):
        dry = Path(directory) / "dry.csv"
        write_log = Path(directory) / "write.csv"
        with dry.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.DictWriter(handle, fieldnames=REPORT_FIELDS)
            writer.writeheader(); writer.writerows([row for _, rows in sources_and_rows for row in rows])
        with write_log.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.DictWriter(handle, fieldnames=LOG_FIELDS)
            writer.writeheader(); writer.writerows(logs)
        return create_processed_sources(dry, write_log, Path(directory) / "out")

    def test_green_yellow_red_and_partial_aggregate(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            before = file_sha256(source)
            rows = [
                self._dry_row(source, 2),
                self._dry_row(source, 3, vehicle="CAR2", status="planned"),
                self._dry_row(source, 4, vehicle="MISSING", status="vehicle_not_found"),
                self._dry_row(source, 5, vehicle="CAR3", fuel="ДП"),
                self._dry_row(source, 5, vehicle="CAR3", fuel="A95", status="unknown_fuel"),
            ]
            logs = [
                self._log_row(),
                self._log_row(identifier="CAR2", status="conflict_nonzero"),
                self._log_row(identifier="CAR3"),
            ]
            result = self._run(directory, [(source, rows)], logs)
            self.assertEqual((result["processed_green"], result["processed_yellow"], result["processed_red"]), (1, 2, 1))
            self.assertEqual(before, file_sha256(source))
            wb = load_workbook(result["processed_files"][0]); ws = wb["Sheet1"]
            self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:], "C6EFCE")
            self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "FFF2CC")
            self.assertEqual(ws["A4"].fill.fgColor.rgb[-6:], "F4CCCC")
            self.assertEqual(ws.max_column, 3)
            wb.close()

    def test_already_correct_is_green(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            result = self._run(directory, [(source, [self._dry_row(source, 2)])], [self._log_row(status="already_correct")])
            self.assertEqual(result["processed_green"], 1)

    def test_protected_formula_is_yellow(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            result = self._run(directory, [(source, [self._dry_row(source, 2)])], [self._log_row(status="protected_formula")])
            self.assertEqual(result["processed_yellow"], 1)

    def test_invalid_amount_and_unknown_fuel_are_red(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            rows = [self._dry_row(source, 2, status="invalid_amount", amount="bad"),
                    self._dry_row(source, 3, status="unknown_fuel", vehicle="CAR2", fuel="UNKNOWN")]
            result = self._run(directory, [(source, rows)], [])
            self.assertEqual(result["processed_red"], 2)

    def test_aggregated_source_rows_are_all_green(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            rows = [self._dry_row(source, 2), self._dry_row(source, 3, vehicle="CAR1", amount=20)]
            result = self._run(directory, [(source, rows)], [self._log_row()])
            self.assertEqual(result["processed_green"], 2)

    def test_all_source_type_combinations_create_only_selected_copies(self):
        combinations = (("PZP",), ("WAREHOUSE",), ("OTHER_UNIT",),
                        ("PZP", "WAREHOUSE"), ("PZP", "OTHER_UNIT"),
                        ("WAREHOUSE", "OTHER_UNIT"), ("PZP", "WAREHOUSE", "OTHER_UNIT"))
        for selected in combinations:
            with self.subTest(selected=selected), tempfile.TemporaryDirectory() as directory:
                sources_and_rows, logs = [], []
                for source_type in selected:
                    source = self._source(directory, f"{source_type.lower()}.xlsx")
                    sources_and_rows.append((source, [self._dry_row(source, 2, source_type=source_type)]))
                    logs.append(self._log_row(source=source_type))
                result = self._run(directory, sources_and_rows, logs)
                self.assertEqual(len(result["processed_files"]), len(selected))

    def test_oil_success_and_unknown_oil(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            rows = [self._dry_row(source, 2, operation="oil", status="oil_planned", oil="5W30"),
                    self._dry_row(source, 3, operation="oil", status="oil_column_not_found", vehicle="CAR2", oil="UNKNOWN")]
            logs = [self._log_row(operation="write_oil_nomenclature", oil="5W30"),
                    self._log_row(operation="write_oil_total_received"), self._log_row(operation="write_oil_total_used")]
            result = self._run(directory, [(source, rows)], logs)
            self.assertEqual((result["processed_green"], result["processed_red"]), (1, 1))

    def test_multiple_selected_files_get_independent_copies(self):
        with tempfile.TemporaryDirectory() as directory:
            first = self._source(directory, "one.xlsx"); second = self._source(directory, "two.xlsx")
            result = self._run(directory, [(first, [self._dry_row(first, 2)]), (second, [self._dry_row(second, 2)])], [self._log_row()])
            self.assertEqual(len(result["processed_files"]), 2)
            self.assertEqual({p.name for p in result["processed_files"]}, {"one_PROCESSED.xlsx", "two_PROCESSED.xlsx"})

    def test_unselected_source_has_no_copy(self):
        with tempfile.TemporaryDirectory() as directory:
            selected = self._source(directory, "selected.xlsx"); self._source(directory, "not_selected.xlsx")
            result = self._run(directory, [(selected, [self._dry_row(selected, 2)])], [self._log_row()])
            self.assertEqual([p.name for p in result["processed_files"]], ["selected_PROCESSED.xlsx"])

    def test_xlsm_copy_keeps_extension_and_unique_name(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory, "macro.xlsm")
            out = Path(directory) / "out"; out.mkdir(); (out / "macro_PROCESSED.xlsm").write_bytes(b"existing")
            result = self._run(directory, [(source, [self._dry_row(source, 2)])], [self._log_row()])
            self.assertEqual(result["processed_files"][0].name, "macro_PROCESSED_2.xlsm")

    def test_legacy_xls_becomes_xlsx_and_preserves_source_hash(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._xls_source(directory); before = file_sha256(source)
            result = self._run(directory, [(source, [self._dry_row(source, 2)])], [self._log_row()])
            self.assertEqual(result["processed_files"][0].suffix, ".xlsx")
            self.assertEqual(file_sha256(source), before)
            self.assertEqual(load_workbook(result["processed_files"][0])["Sheet1"]["A2"].value, "CAR1")

    def test_processed_log_has_traceability_schema(self):
        with tempfile.TemporaryDirectory() as directory:
            source = self._source(directory)
            result = self._run(directory, [(source, [self._dry_row(source, 2, source_type="OTHER_UNIT")])], [self._log_row(source="OTHER_UNIT")])
            with Path(result["processed_log"]).open("r", encoding="utf-8-sig", newline="") as handle:
                reader = csv.DictReader(handle); row = next(reader)
                self.assertEqual(tuple(reader.fieldnames), PROCESSED_FIELDS)
                self.assertEqual((row["source_type"], row["source_file"], row["source_sheet"], row["source_row"]), ("OTHER_UNIT", source.name, "Sheet1", "2"))


if __name__ == "__main__":
    unittest.main()
