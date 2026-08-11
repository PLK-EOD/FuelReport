from __future__ import annotations

import sys
import tkinter as tk
import unittest
import inspect
from pathlib import Path
from unittest.mock import patch

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from gui import FuelReportApp


class GuiNoFlickerTests(unittest.TestCase):
    def test_distribution_picker_includes_legacy_xls(self):
        source = inspect.getsource(FuelReportApp._excel_files)
        self.assertIn("*.xls", source)
        self.assertIn("allow_legacy", source)

    def test_selection_refresh_does_not_rebuild_ui(self):
        self.assertNotIn("_build(", inspect.getsource(FuelReportApp.invalidate))
        self.assertNotIn("_build(", inspect.getsource(FuelReportApp.choose_report))
        self.assertNotIn("_build(", inspect.getsource(FuelReportApp.choose_output))
        self.assertNotIn("_build(", inspect.getsource(FuelReportApp._add_files))

    def test_main_screen_hides_internal_status_counters(self):
        validation_card = inspect.getsource(FuelReportApp._build_validation_card)
        generation_card = inspect.getsource(FuelReportApp._build_generation_card)
        for technical in ("Нормалізовано", "Помилки рядків", "Відкрити CSV"):
            self.assertNotIn(technical, validation_card)
        for technical in ("Already correct", "Зелені рядки", "Жовті рядки", "Червоні рядки", "Конфлікти масел"):
            self.assertNotIn(technical, generation_card)
        self.assertIn("Деталі перевірки", validation_card)

    def test_gui_uses_single_callback_driven_progress_area(self):
        build = inspect.getsource(FuelReportApp._build)
        worker = inspect.getsource(FuelReportApp._worker)
        self.assertIn("ttk.Progressbar", build)
        self.assertIn("progress_callback=self._queue_progress", worker)
        self.assertNotIn("pack_forget", inspect.getsource(FuelReportApp._finish_success))

    def test_file_selection_updates_existing_widgets(self):
        try:
            app = FuelReportApp()
        except tk.TclError as error:
            self.skipTest(f"Tcl GUI runtime недоступний у sandbox: {error}")
        try:
            original_widgets = (
                app.report_name_label,
                app.pzp_summary_label,
                app.warehouse_summary_label,
                app.output_name_label,
                app.validation_state_label,
            )
            input_dir = PROJECT_DIR / "input_anonymized"
            report = next(input_dir.glob("ДОНЕСЕННЯ*.xlsx"))
            pzp = next(input_dir.glob("*пзп*.xlsx"))
            warehouse = next(input_dir.glob("*склад*.xlsx"))

            app._excel_files = lambda multiple=False: str(report) if not multiple else (str(pzp),)
            app.choose_report()
            app.add_pzp()
            app._excel_files = lambda multiple=False: (str(warehouse),) if multiple else ""
            app.add_warehouse()
            with patch("gui.filedialog.askdirectory", return_value=str(PROJECT_DIR / "output")):
                app.choose_output()

            self.assertEqual(original_widgets, (
                app.report_name_label,
                app.pzp_summary_label,
                app.warehouse_summary_label,
                app.output_name_label,
                app.validation_state_label,
            ))
            self.assertEqual(app.report_name_label.cget("text"), report.name)
            self.assertIn("1 файл", app.pzp_title_label.cget("text"))
            self.assertIn("1 файл", app.warehouse_title_label.cget("text"))

            state_before_cancel = (app.report_path, list(app.pzp_paths), list(app.warehouse_paths), app.output_dir)
            app._excel_files = lambda multiple=False: () if multiple else ""
            with patch("gui.filedialog.askdirectory", return_value=""):
                app.choose_report()
                app.add_pzp()
                app.add_warehouse()
                app.choose_output()
            self.assertEqual(state_before_cancel, (app.report_path, app.pzp_paths, app.warehouse_paths, app.output_dir))
        finally:
            app.destroy()


if __name__ == "__main__":
    unittest.main()
