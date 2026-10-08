"""
Tests for the Publisher automation path, using a fake Publisher COM object
so they run on any OS without Publisher or pywin32 installed.
"""

import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import converter  # noqa: E402


class FakePythonCom:
    @staticmethod
    def CoInitialize():
        pass

    @staticmethod
    def CoUninitialize():
        pass


class FakeDocument:
    def __init__(self, source: Path):
        self.source = source
        self.closed = False
        self.Pages = type("Pages", (), {"Count": 1})()

    def ExportAsFixedFormat(self, *args, **kwargs):
        file_name = kwargs.get("FileName", args[1] if len(args) > 1 else None)

        if "bad" in self.source.name:
            raise RuntimeError("Publisher could not export this file")

        if "stuck" in self.source.name:
            time.sleep(1.5)

        Path(file_name).write_bytes(b"%PDF-1.7 fake")

    def Close(self, *args):
        self.closed = True


class FakePublisher:
    def __init__(self):
        self.quit_called = False
        self.opened: list[str] = []
        self.ActiveWindow = type("Window", (), {"Visible": False})()

    def Open(self, path, *args):
        self.opened.append(Path(path).name)
        return FakeDocument(Path(path))

    def Quit(self):
        self.quit_called = True


class FakePublisherFactory:
    def __init__(self):
        self.instances: list[FakePublisher] = []
        self.lock = threading.Lock()

    def __call__(self, prog_id):
        assert prog_id == "Publisher.Application"
        app = FakePublisher()
        with self.lock:
            self.instances.append(app)
        return app


class AutomationTestCase(unittest.TestCase):
    def setUp(self):
        self.factory = FakePublisherFactory()
        self._originals = (converter.DispatchEx, converter.pythoncom)
        converter.DispatchEx = self.factory
        converter.pythoncom = FakePythonCom

        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self):
        converter.DispatchEx, converter.pythoncom = self._originals
        self._tmp.cleanup()

    def make_pubs(self, *names):
        paths = []
        for name in names:
            path = self.root / name
            path.write_text("x", encoding="utf-8")
            paths.append(path)
        return paths

    def settings(self, **overrides):
        values = dict(
            output_mode="same_folder",
            output_folder=None,
            overwrite_existing=False,
            include_document_properties=True,
            use_pdfa=False,
            show_publisher_window=False,
            intent=converter.PB_INTENT_PRINTING,
            print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
            timeout_seconds=10,
        )
        values.update(overrides)
        return converter.ConversionSettings(**values)


class FreshInstanceTests(AutomationTestCase):
    def test_converts_and_quits_publisher(self):
        (source,) = self.make_pubs("a.pub")
        target = self.root / "a.pdf"

        converter.convert_one_file(source, target, self.settings())

        self.assertTrue(target.read_bytes().startswith(b"%PDF"))
        self.assertEqual(len(self.factory.instances), 1)
        self.assertTrue(self.factory.instances[0].quit_called)

    def test_export_failure_still_quits_publisher(self):
        (source,) = self.make_pubs("bad.pub")

        with self.assertRaises(RuntimeError):
            converter.convert_one_file(source, self.root / "bad.pdf", self.settings())

        self.assertTrue(self.factory.instances[0].quit_called)
        self.assertFalse((self.root / "bad.pdf").exists())


class SessionTests(AutomationTestCase):
    def convert_all(self, sources, session, **settings_overrides):
        settings = self.settings(**settings_overrides)
        errors = {}

        for source in sources:
            try:
                converter.convert_one_file_with_timeout(
                    source, source.with_suffix(".pdf"), settings, session=session
                )
            except Exception as exc:
                errors[source.name] = exc

        return errors

    def test_reuses_one_instance_across_files(self):
        sources = self.make_pubs("a.pub", "b.pub", "c.pub")
        session = converter.PublisherSession()
        try:
            errors = self.convert_all(sources, session)
        finally:
            session.close()

        self.assertEqual(errors, {})
        self.assertEqual(len(self.factory.instances), 1)
        self.assertEqual(self.factory.instances[0].opened, ["a.pub", "b.pub", "c.pub"])
        self.assertTrue(self.factory.instances[0].quit_called)
        self.assertTrue(all(s.with_suffix(".pdf").exists() for s in sources))

    def test_restarts_after_a_failure(self):
        sources = self.make_pubs("a.pub", "bad.pub", "c.pub")
        session = converter.PublisherSession()
        try:
            errors = self.convert_all(sources, session)
        finally:
            session.close()

        self.assertEqual(list(errors), ["bad.pub"])
        self.assertEqual(len(self.factory.instances), 2)
        self.assertTrue(self.factory.instances[0].quit_called)
        self.assertEqual(self.factory.instances[1].opened, ["c.pub"])

    def test_restarts_periodically(self):
        sources = self.make_pubs("a.pub", "b.pub", "c.pub")
        session = converter.PublisherSession(restart_every=2)
        try:
            self.convert_all(sources, session)
        finally:
            session.close()

        self.assertEqual([app.opened for app in self.factory.instances], [["a.pub", "b.pub"], ["c.pub"]])

    def test_stuck_file_times_out_and_next_file_gets_a_new_instance(self):
        sources = self.make_pubs("stuck.pub", "after.pub")
        session = converter.PublisherSession()
        try:
            errors = self.convert_all(sources, session, timeout_seconds=0.3)
        finally:
            session.close()

        self.assertIsInstance(errors.get("stuck.pub"), TimeoutError)
        self.assertNotIn("after.pub", errors)
        self.assertTrue((self.root / "after.pdf").exists())
        self.assertFalse(converter.partial_pdf_path(self.root / "stuck.pdf").exists())
        self.assertEqual(len(self.factory.instances), 2)


class WorkerResultTests(AutomationTestCase):
    def run_worker(self, sources, **settings_overrides):
        import queue

        ui_queue = queue.Queue()
        converter.ConversionWorker(
            sources,
            {},
            self.settings(**settings_overrides),
            ui_queue,
            threading.Event(),
            threading.Event(),
        ).run()

        messages = []
        while not ui_queue.empty():
            messages.append(ui_queue.get_nowait())
        return messages

    def test_reports_a_result_per_file(self):
        good, bad = self.make_pubs("good.pub", "bad.pub")

        for reuse in (False, True):
            with self.subTest(reuse_publisher=reuse):
                results = [m for m in self.run_worker([good, bad], reuse_publisher=reuse) if m[0] == "result"]

                self.assertEqual(results[0][1:4], (str(good), converter.STATUS_DONE, str(self.root / "good.pdf")))
                self.assertEqual(results[0][4], "")
                self.assertEqual(results[1][1:4], (str(bad), converter.STATUS_FAILED, ""))
                self.assertIn("could not export", results[1][4])

                (self.root / "good.pdf").unlink()


if __name__ == "__main__":
    unittest.main()
