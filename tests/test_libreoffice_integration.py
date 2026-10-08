"""
Runs the LibreOffice engine against a real LibreOffice install.

Skipped when LibreOffice isn't installed, unless REQUIRE_LIBREOFFICE is set
(as in CI), in which case a missing install is a failure.

The input is an SVG rather than a .pub: no redistributable .pub sample is
available, and both open in LibreOffice Draw and go through the same PDF
export path, which is what this exercises (profile isolation, headless
conversion, export filter, PDF/A option, moving the output into place).
How faithfully LibreOffice renders a given .pub layout still needs checking
by hand against real files.
"""

import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import converter  # noqa: E402

SVG = """<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100">
  <rect width="200" height="100" fill="#3a7"/>
  <text x="20" y="60" font-size="24">Hello PDF</text>
</svg>
"""

HAVE_LIBREOFFICE = converter.find_soffice() is not None
REQUIRED = bool(os.environ.get("REQUIRE_LIBREOFFICE"))


@unittest.skipUnless(HAVE_LIBREOFFICE or REQUIRED, "LibreOffice is not installed")
class RealLibreOfficeTests(unittest.TestCase):
    def setUp(self):
        self.assertTrue(HAVE_LIBREOFFICE, "REQUIRE_LIBREOFFICE is set but soffice was not found")
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.source = self.root / "drawing.svg"
        self.source.write_text(SVG, encoding="utf-8")

    def tearDown(self):
        self._tmp.cleanup()

    def convert(self, **overrides):
        values = dict(
            output_mode="same_folder",
            output_folder=None,
            overwrite_existing=True,
            include_document_properties=True,
            use_pdfa=False,
            show_publisher_window=False,
            intent=converter.PB_INTENT_PRINTING,
            print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
            timeout_seconds=180,
            engine=converter.ENGINE_LIBREOFFICE,
        )
        values.update(overrides)
        target = self.root / "out" / "drawing.pdf"
        converter.convert_one_file_with_timeout(
            self.source, target, converter.ConversionSettings(**values)
        )
        return target.read_bytes()

    def test_produces_a_pdf(self):
        data = self.convert()
        self.assertTrue(data.startswith(b"%PDF-"))
        self.assertNotEqual(data[:8], b"%PDF-1.4", "expected LibreOffice's default (newer) PDF version")

    def test_pdfa_produces_pdfa1(self):
        data = self.convert(use_pdfa=True)
        # PDF/A-1 is based on PDF 1.4.
        self.assertEqual(data[:8], b"%PDF-1.4")


if __name__ == "__main__":
    unittest.main()
