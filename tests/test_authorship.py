import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from ui.dialogs import AUTHOR_NAME, CONTACT_TEXT, CONTACT_URL, open_contact_url


class AuthorshipTests(unittest.TestCase):
    def test_author_and_contact_constants(self):
        self.assertEqual(AUTHOR_NAME, "Дмитро Поляк")
        self.assertEqual(CONTACT_TEXT, "t.me/AH0001BP")
        self.assertEqual(CONTACT_URL, "https://t.me/AH0001BP")

    def test_windows_metadata(self):
        metadata = (ROOT / "version_info.txt").read_text(encoding="utf-8")
        for value in ("FuelReport", "1.0.4.1", "© 2026 Дмитро Поляк", "Дмитро Поляк"):
            self.assertIn(value, metadata)

    def test_business_modules_unchanged_by_authorship_feature(self):
        dialog_source = (ROOT / "src" / "ui" / "dialogs.py").read_text(encoding="utf-8")
        self.assertIn('(opener or webbrowser.open)(CONTACT_URL)', dialog_source)
        self.assertNotIn("requests", dialog_source)

    def test_contact_is_delegated_to_browser(self):
        calls = []
        self.assertTrue(open_contact_url(lambda url: calls.append(url) or True))
        self.assertEqual(calls, [CONTACT_URL])

    def test_browser_failure_is_safe(self):
        def fail(_url):
            raise OSError("no browser")
        self.assertFalse(open_contact_url(fail))


if __name__ == "__main__":
    unittest.main()
