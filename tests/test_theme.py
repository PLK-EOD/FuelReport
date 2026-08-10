from __future__ import annotations

import inspect
import sys
import unittest
from unittest.mock import MagicMock, patch

from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_DIR / "src"))

from gui import FuelReportApp
from ui.theme import apply_windows_titlebar_theme, detect_windows_theme, palette


class _Setter:
    def __init__(self, results):
        self.results = iter(results)
        self.attributes = []
        self.argtypes = None
        self.restype = None

    def __call__(self, _hwnd, attribute, _value, _size):
        self.attributes.append(attribute)
        return next(self.results)


class ThemeTests(unittest.TestCase):
    def test_registry_dark_and_light(self):
        key = MagicMock()
        key.__enter__.return_value = key
        with patch("ui.theme.sys.platform", "win32"), patch("winreg.OpenKey", return_value=key), patch("winreg.QueryValueEx", return_value=(0, 4)):
            self.assertEqual(detect_windows_theme(), "dark")
        with patch("ui.theme.sys.platform", "win32"), patch("winreg.OpenKey", return_value=key), patch("winreg.QueryValueEx", return_value=(1, 4)):
            self.assertEqual(detect_windows_theme(), "light")

    def test_registry_failure_falls_back_to_light(self):
        with patch("ui.theme.sys.platform", "win32"), patch("winreg.OpenKey", side_effect=OSError):
            self.assertEqual(detect_windows_theme(), "light")

    def test_dwm_attribute_20_then_19(self):
        setter = _Setter([1, 0])
        library = MagicMock(DwmSetWindowAttribute=setter)
        window = MagicMock()
        window.winfo_id.return_value = 123
        with patch("ui.theme.sys.platform", "win32"), patch("ui.theme.ctypes.WinDLL", return_value=library), patch("ui.theme.ctypes.windll.user32.GetParent", return_value=0):
            self.assertTrue(apply_windows_titlebar_theme(window, True))
        self.assertEqual(setter.attributes, [20, 19])

    def test_dwm_unavailable_is_safe(self):
        window = MagicMock()
        with patch("ui.theme.sys.platform", "win32"), patch("ui.theme.ctypes.WinDLL", side_effect=OSError):
            self.assertFalse(apply_windows_titlebar_theme(window, True))

    def test_light_and_dark_palettes_are_distinct(self):
        self.assertNotEqual(palette("Світла")["bg"], palette("Темна")["bg"])
        self.assertNotEqual(palette("Світла")["text"], palette("Темна")["text"])

    def test_theme_switch_does_not_rebuild_gui(self):
        self.assertNotIn("_build(", inspect.getsource(FuelReportApp._change_theme))


if __name__ == "__main__":
    unittest.main()
