import shutil
import unittest
from unittest.mock import patch

from demo_catalog import demo_entries, demo_workbook
from preview import MAX_FILE_BYTES, render_preview


class TestPreview(unittest.TestCase):
    def test_bad_input_rejected(self):
        for name, data in (("bad.pdf", b"x"), ("empty.xls", b""), ("big.xlsx", b"x"*(MAX_FILE_BYTES+1))):
            with self.subTest(name=name), self.assertRaises(ValueError):
                render_preview(name, data)

    def test_missing_converter_has_download_fallback(self):
        with patch("preview.shutil.which", return_value=None):
            with self.assertRaisesRegex(RuntimeError, "Скачайте оригинал"):
                render_preview("source.xlsx", b"test")

    @unittest.skipUnless((shutil.which("libreoffice") or shutil.which("soffice")) and shutil.which("pdftoppm"),
                         "LibreOffice and Poppler are required for rendering")
    def test_both_realistic_demo_variants_have_two_pages(self):
        for variant in ("ПРОВОЗ", "декл СВС"):
            with self.subTest(variant=variant):
                entry = next(e for e in demo_entries() if e.variant == variant)
                data = demo_workbook(entry)
                pages = render_preview(entry.name, data)
                self.assertEqual(len(pages), 2)
                self.assertTrue(all(page.startswith(b"\x89PNG\r\n\x1a\n") for page in pages))


if __name__ == "__main__":
    unittest.main()
