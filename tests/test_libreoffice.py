import os
import queue
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import converter  # noqa: E402

FAKE_SOFFICE = Path(__file__).resolve().parent / "fake_soffice.py"


def settings(**overrides):
    values = dict(
        output_mode="same_folder",
        output_folder=None,
        overwrite_existing=False,
        include_document_properties=True,
        use_pdfa=False,
        show_publisher_window=False,
        intent=converter.PB_INTENT_PRINTING,
        print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
        timeout_seconds=30,
        engine=converter.ENGINE_LIBREOFFICE,
    )
    values.update(overrides)
    return converter.ConversionSettings(**values)


class FakeSofficeTestCase(unittest.TestCase):
    def setUp(self):
        self._originals = (converter.find_soffice, converter._soffice_command)
        converter.find_soffice = lambda: FAKE_SOFFICE
        converter._soffice_command = lambda soffice: [sys.executable, str(soffice)]

        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self):
        converter.find_soffice, converter._soffice_command = self._originals
        self._tmp.cleanup()

    def pub(self, name):
        path = self.root / name
        path.write_text("x", encoding="utf-8")
        return path


class LibreOfficeConversionTests(FakeSofficeTestCase):
    def test_converts_with_isolated_profile_and_draw_exporter(self):
        source = self.pub("flyer.pub")
        target = self.root / "out" / "flyer.pdf"

        converter.convert_one_file_with_timeout(source, target, settings())

        args = target.read_text(encoding="utf-8")
        self.assertTrue(args.startswith("%PDF"))
        self.assertIn("--headless", args)
        self.assertIn("-env:UserInstallation=file:", args)
        self.assertIn("pdf:draw_pdf_Export", args)
        self.assertNotIn("SelectPdfVersion", args)
        self.assertFalse(converter.partial_pdf_path(target).exists())

    def test_pdfa_option_is_passed(self):
        source = self.pub("archive.pub")
        target = self.root / "archive.pdf"

        converter.convert_one_file_with_timeout(source, target, settings(use_pdfa=True))

        self.assertIn('"SelectPdfVersion"', target.read_text(encoding="utf-8"))

    def test_failure_reports_libreoffice_output(self):
        source = self.pub("fail.pub")
        target = self.root / "fail.pdf"

        with self.assertRaises(RuntimeError) as caught:
            converter.convert_one_file_with_timeout(source, target, settings())

        self.assertIn("could not be loaded", str(caught.exception))
        self.assertFalse(target.exists())

    def test_stuck_conversion_times_out_and_is_killed(self):
        source = self.pub("stuck.pub")
        started = time.monotonic()

        with self.assertRaises(TimeoutError):
            converter.convert_one_file_with_timeout(
                source, self.root / "stuck.pdf", settings(timeout_seconds=0.5)
            )

        self.assertLess(time.monotonic() - started, 10)

    def test_stop_cancels_a_running_conversion(self):
        source = self.pub("stuck.pub")
        cancel_event = threading.Event()
        threading.Timer(0.5, cancel_event.set).start()
        started = time.monotonic()

        with self.assertRaises(converter.CancelledError):
            converter.convert_one_file_with_timeout(
                source, self.root / "stuck.pdf", settings(timeout_seconds=0), cancel_event
            )

        self.assertLess(time.monotonic() - started, 10)


class WorkerEngineTests(FakeSofficeTestCase):
    def test_auto_falls_back_to_libreoffice_without_publisher(self):
        original = converter.publisher_installed
        converter.publisher_installed = lambda: False
        try:
            sources = [self.pub("a.pub"), self.pub("fail.pub")]
            events = queue.Queue()
            converter.ConversionWorker(
                sources,
                {},
                settings(engine=converter.ENGINE_AUTO, reuse_publisher=True),
                events,
                threading.Event(),
                threading.Event(),
            ).run()
        finally:
            converter.publisher_installed = original

        messages = []
        while not events.empty():
            messages.append(events.get_nowait())

        logs = " ".join(m[1] for m in messages if m[0] == "log")
        self.assertIn("Converting with LibreOffice", logs)
        self.assertIn("ignores", logs)
        self.assertIn(("done", 1, 1, False), messages)
        self.assertTrue((self.root / "a.pdf").exists())


class ResolveEngineTests(unittest.TestCase):
    def setUp(self):
        self._originals = (converter.publisher_installed, converter.find_soffice, converter.pythoncom)

    def tearDown(self):
        converter.publisher_installed, converter.find_soffice, converter.pythoncom = self._originals

    def test_auto_prefers_publisher(self):
        converter.publisher_installed = lambda: True
        converter.find_soffice = lambda: FAKE_SOFFICE
        self.assertEqual(converter.resolve_engine("auto"), converter.ENGINE_PUBLISHER)

    def test_auto_uses_libreoffice_without_publisher(self):
        converter.publisher_installed = lambda: False
        converter.find_soffice = lambda: FAKE_SOFFICE
        self.assertEqual(converter.resolve_engine("auto"), converter.ENGINE_LIBREOFFICE)

    def test_auto_with_neither_explains(self):
        converter.publisher_installed = lambda: False
        converter.find_soffice = lambda: None
        with self.assertRaisesRegex(RuntimeError, "Neither Microsoft Publisher nor LibreOffice"):
            converter.resolve_engine("auto")

    def test_explicit_libreoffice_must_be_installed(self):
        converter.find_soffice = lambda: None
        with self.assertRaisesRegex(RuntimeError, "LibreOffice was not found"):
            converter.resolve_engine("libreoffice")

    def test_explicit_publisher_needs_pywin32(self):
        converter.pythoncom = None
        with self.assertRaises(RuntimeError):
            converter.resolve_engine("publisher")


class FindSofficeTests(unittest.TestCase):
    def test_environment_override(self):
        original = os.environ.get("PUB2PDF_SOFFICE")
        try:
            os.environ["PUB2PDF_SOFFICE"] = str(FAKE_SOFFICE)
            self.assertEqual(converter.find_soffice(), FAKE_SOFFICE)

            os.environ["PUB2PDF_SOFFICE"] = str(FAKE_SOFFICE.with_name("missing"))
            self.assertIsNone(converter.find_soffice())
        finally:
            if original is None:
                os.environ.pop("PUB2PDF_SOFFICE", None)
            else:
                os.environ["PUB2PDF_SOFFICE"] = original


if __name__ == "__main__":
    unittest.main()
