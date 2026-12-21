"""
Regression tests for the review fixes: Publisher document closing, which
Publisher process a timeout may kill, overwrite naming, skip-existing, the
CLI's exit codes, and the incremental CSV report.
"""

import csv
import io
import queue
import sys
import tempfile
import threading
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import cli  # noqa: E402
import converter  # noqa: E402
from test_publisher_automation import (  # noqa: E402
    AutomationTestCase,
    FakeDocument,
    FakePublisherFactory,
    FakePythonCom,
)


class RecordingDocument(FakeDocument):
    """A document whose Close() records how it was called and can refuse."""

    def __init__(self, source, close_result=True):
        super().__init__(source)
        self.close_calls = []
        self.close_result = close_result

    def Close(self, *args):
        self.close_calls.append(args)
        if not self.close_result:
            raise RuntimeError("Publisher refused to close the document")
        self.closed = True


class DocumentCloseTests(AutomationTestCase):
    def test_close_takes_no_arguments(self):
        doc = RecordingDocument(Path("a.pub"))
        self.assertTrue(converter.close_publisher_document(doc))
        self.assertEqual(doc.close_calls, [()])

    def test_close_failure_is_reported(self):
        doc = RecordingDocument(Path("a.pub"), close_result=False)
        self.assertFalse(converter.close_publisher_document(doc))

    def test_reused_instance_is_recycled_when_documents_will_not_close(self):
        sources = self.make_pubs("a.pub", "b.pub", "c.pub")
        session = converter.PublisherSession()

        def open_refusing_close(app, path):
            app.opened.append(Path(path).name)
            return RecordingDocument(Path(path), close_result=False)

        try:
            with mock.patch.object(converter, "open_publisher_document", side_effect=open_refusing_close):
                for source in sources:
                    converter.convert_one_file_with_timeout(
                        source, source.with_suffix(".pdf"), self.settings(timeout_seconds=10), session=session
                    )
        finally:
            session.close()

        # Each file's document refused to close, so each file got a new instance.
        self.assertEqual(len(self.factory.instances), 3)
        self.assertEqual([app.opened for app in self.factory.instances], [["a.pub"], ["b.pub"], ["c.pub"]])


class TrackedProcessTests(AutomationTestCase):
    def test_only_processes_started_for_this_file_are_tracked(self):
        # A Publisher the user already had open is in the "before" snapshot, so
        # only the one that appeared when we started is ours.
        snapshots = iter([{100}, {100, 200}])
        with mock.patch.object(converter, "_list_publisher_pids", side_effect=lambda: next(snapshots)):
            app, pids = converter.start_publisher_tracked(self.settings())

        self.assertEqual(pids, {200})
        self.assertIsNotNone(app)

    def test_timeout_kills_only_the_process_this_file_started(self):
        (source,) = self.make_pubs("stuck.pub")
        killed = []

        def stuck_convert(_src, _dst, _settings, on_started=None):
            on_started({300})
            threading.Event().wait(3)

        with mock.patch.object(converter, "convert_one_file", side_effect=stuck_convert), \
             mock.patch.object(converter, "_force_kill_process", side_effect=killed.append):
            with self.assertRaises(TimeoutError):
                converter.convert_one_file_with_timeout(
                    source, self.root / "stuck.pdf", self.settings(timeout_seconds=0.3)
                )

        self.assertEqual(killed, [300])


class OverwriteNamingTests(unittest.TestCase):
    def test_overwrite_replaces_own_earlier_output_on_a_rerun(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)
            settings = converter.ConversionSettings(
                output_mode="chosen_folder", output_folder=out, overwrite_existing=True,
                include_document_properties=True, use_pdfa=False, show_publisher_window=False,
                intent=0, print_style=0,
            )
            sources = [Path("/in/a/x.pub"), Path("/in/b/x.pub")]

            for _run in range(3):
                used: set[str] = set()
                names = []
                for source in sources:
                    target = converter.target_pdf_path(source, settings, used)
                    used.add(converter.normalize_key(target))  # as the worker does
                    names.append(target.name)
                self.assertEqual(names, ["x.pdf", "x (2).pdf"])
                for name in names:  # simulate the PDFs being written
                    (out / name).write_bytes(b"%PDF")

            self.assertEqual(sorted(p.name for p in out.iterdir()), ["x (2).pdf", "x.pdf"])


class SkipExistingTests(unittest.TestCase):
    def test_settings_reject_overwrite_and_skip_together(self):
        with self.assertRaises(ValueError):
            converter.ConversionSettings(
                output_mode="same_folder", output_folder=None, overwrite_existing=True,
                include_document_properties=True, use_pdfa=False, show_publisher_window=False,
                intent=0, print_style=0, skip_existing=True,
            )

    def test_worker_skips_files_whose_pdf_exists(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "done.pub").write_text("x")
            (root / "done.pdf").write_bytes(b"%PDF")
            (root / "new.pub").write_text("x")
            settings = converter.ConversionSettings(
                output_mode="same_folder", output_folder=None, overwrite_existing=False,
                include_document_properties=True, use_pdfa=False, show_publisher_window=False,
                intent=0, print_style=0, timeout_seconds=5, skip_existing=True,
            )
            ui = queue.Queue()

            def fake_convert(_src, dst, _settings, **_kwargs):
                dst.write_bytes(b"%PDF")

            with mock.patch.object(converter, "resolve_engine", return_value=converter.ENGINE_PUBLISHER), \
                 mock.patch.object(converter, "pythoncom", FakePythonCom), \
                 mock.patch.object(converter, "convert_one_file_with_timeout", side_effect=fake_convert):
                converter.ConversionWorker(
                    [root / "done.pub", root / "new.pub"], {}, settings, ui,
                    threading.Event(), threading.Event(),
                ).run()

            results = {Path(m[1]).name: m[2] for m in list(ui.queue) if m[0] == "result"}
            self.assertEqual(results, {"done.pub": converter.STATUS_SKIPPED, "new.pub": converter.STATUS_DONE})


class ReportWriterTests(unittest.TestCase):
    def test_rows_are_on_disk_before_the_report_is_closed(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "report.csv"
            writer = converter.ReportWriter(path)
            try:
                writer.add({"source": "a.pub", "status": "Done", "output": "a.pdf", "error": ""})
                with open(path, encoding="utf-8-sig", newline="") as handle:
                    rows = list(csv.DictReader(handle))
            finally:
                writer.close()

            self.assertEqual([r["source"] for r in rows], ["a.pub"])


class CliTests(unittest.TestCase):
    def setUp(self):
        self._originals = (converter.DispatchEx, converter.pythoncom, converter.publisher_installed)
        converter.DispatchEx = FakePublisherFactory()
        converter.pythoncom = FakePythonCom
        converter.publisher_installed = lambda: True
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name).resolve()
        # Keep the log and conversion record out of the real app data folder.
        for name, value in (("app_data_dir", self.root / "appdata"), ("output_record_path", self.root / "appdata" / "r.sqlite3")):
            patcher = mock.patch.object(cli, name, return_value=value)
            patcher.start()
            self.addCleanup(patcher.stop)
        (self.root / "good.pub").write_text("x")

    def tearDown(self):
        converter.DispatchEx, converter.pythoncom, converter.publisher_installed = self._originals
        self._tmp.cleanup()

    def run_cli(self, *argv):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = cli.run([str(a) for a in argv])
        return code, out.getvalue(), err.getvalue()

    def test_missing_input_fails_the_run_even_if_others_convert(self):
        code, _, err = self.run_cli(self.root / "good.pub", self.root / "typo-folder", "-q")
        self.assertEqual(code, 1)
        self.assertIn("Not found", err)
        self.assertTrue((self.root / "good.pdf").exists())

    def test_report_that_cannot_be_created_fails_before_converting(self):
        blocker = self.root / "blocker"
        blocker.write_text("a file, not a folder")
        code, _, _ = self.run_cli(self.root / "good.pub", "--report", blocker / "r.csv", "-q")
        self.assertEqual(code, 2)
        self.assertFalse((self.root / "good.pdf").exists())

    def test_overwrite_and_skip_existing_are_mutually_exclusive(self):
        with self.assertRaises(SystemExit) as caught, redirect_stderr(io.StringIO()):
            cli.run([str(self.root / "good.pub"), "--overwrite", "--skip-existing"])
        self.assertEqual(caught.exception.code, 2)

    def test_skip_existing_leaves_existing_pdf_alone(self):
        (self.root / "good.pdf").write_bytes(b"%PDF original")
        code, out, _ = self.run_cli(self.root / "good.pub", "--skip-existing")
        self.assertEqual(code, 0)
        self.assertEqual((self.root / "good.pdf").read_bytes(), b"%PDF original")
        self.assertIn("1 skipped", out)


if __name__ == "__main__":
    unittest.main()
