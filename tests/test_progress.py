from __future__ import annotations

import sys
import unittest
from pathlib import Path
from unittest.mock import MagicMock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from gui import FuelReportApp
from progress import ProgressUpdate


class ProgressTests(unittest.TestCase):
    def test_current_total_and_percentage(self):
        update = ProgressUpdate.determinate("Перевірка даних", 1240, 1995)
        self.assertEqual((update.current, update.total, update.percentage), (1240, 1995, 62))
        self.assertEqual(update.message, "Перевірка даних — 1240 з 1995")

    def test_indeterminate_has_no_fake_percentage(self):
        update = ProgressUpdate.indeterminate("Формування донесення", "Формування донесення...")
        self.assertEqual(update.state, "indeterminate")
        self.assertIsNone(update.percentage)

    def test_completed_and_validation_blocked_finish_at_100(self):
        completed = ProgressUpdate.completed("Готово")
        blocked = ProgressUpdate.completed("Перевірку завершено", blocked=True)
        self.assertEqual(completed.percentage, 100)
        self.assertEqual(blocked.percentage, 100)
        self.assertTrue(blocked.blocked)

    def test_failed_state_is_not_ready(self):
        update = ProgressUpdate.failed()
        self.assertEqual(update.state, "failed")
        self.assertIsNone(update.percentage)
        self.assertNotEqual(update.message, "Готово")

    def _app_stub(self):
        app = FuelReportApp.__new__(FuelReportApp)
        app.progress = MagicMock()
        app.progress_status_label = MagicMock()
        app.progress_percent_label = MagicMock()
        app.status_text = ""
        return app

    def test_gui_switches_between_determinate_and_indeterminate(self):
        app = self._app_stub()
        FuelReportApp._apply_progress(app, ProgressUpdate.determinate("Перевірка", 3, 4))
        app.progress.configure.assert_called_with(mode="determinate", maximum=100, value=75)
        app.progress_percent_label.configure.assert_called_with(text="75%")

        app.progress.reset_mock()
        FuelReportApp._apply_progress(app, ProgressUpdate.indeterminate("Підготовка"))
        app.progress.configure.assert_called_with(mode="indeterminate", maximum=100, value=0)
        app.progress.start.assert_called_with(12)
        app.progress_percent_label.configure.assert_called_with(text="")

    def test_gui_failed_state_stops_animation(self):
        app = self._app_stub()
        FuelReportApp._apply_progress(app, ProgressUpdate.failed())
        app.progress.stop.assert_called_once()
        app.progress.configure.assert_called_with(mode="determinate", maximum=100, value=0)
        app.progress_percent_label.configure.assert_called_with(text="")


if __name__ == "__main__":
    unittest.main()
