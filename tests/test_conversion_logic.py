import queue
import tempfile
import time
import unittest
from pathlib import Path

import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import converter  # noqa: E402


class DummyPythonCom:
    initialized = 0
    uninitialized = 0

    @classmethod
    def CoInitialize(cls):
        cls.initialized += 1

    @classmethod
    def CoUninitialize(cls):
        cls.uninitialized += 1


class ConversionPathTests(unittest.TestCase):
    def test_target_pdf_path_preserves_subfolders_from_given_source_root(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_root = root / "input"
            source_file = source_root / "nested" / "example.pub"
            output_root = root / "output"

            source_file.parent.mkdir(parents=True)
            source_file.write_text("x", encoding="utf-8")
            output_root.mkdir(parents=True)

            settings = converter.ConversionSettings(
                output_mode="chosen_folder",
                output_folder=output_root,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=converter.PB_INTENT_PRINTING,
                print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=True,
            )

            result = converter.target_pdf_path(
                source_file,
                settings,
                used_output_keys=set(),
                source_root=source_root,
            )

            self.assertEqual(result, output_root / "nested" / "example.pdf")

    def test_target_pdf_path_uses_unique_name_when_taken(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_file = root / "example.pub"
            source_file.write_text("x", encoding="utf-8")

            settings = converter.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=converter.PB_INTENT_PRINTING,
                print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            used = {converter.normalize_key(root / "example.pdf")}
            result = converter.target_pdf_path(source_file, settings, used_output_keys=used)

            self.assertEqual(result, root / "example (2).pdf")


class WorkerFlowTests(unittest.TestCase):
    def test_worker_emits_done_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_files = [root / "a.pub", root / "b.pub"]
            for path in source_files:
                path.write_text("x", encoding="utf-8")

            settings = converter.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=converter.PB_INTENT_PRINTING,
                print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            ui_queue = queue.Queue()
            cancel_event = converter.threading.Event()
            pause_event = converter.threading.Event()

            original_pythoncom = converter.pythoncom
            original_convert = converter.convert_one_file

            def fake_convert(_src, dst, _settings, on_started=None):
                dst.write_text("pdf", encoding="utf-8")

            try:
                converter.pythoncom = DummyPythonCom
                converter.convert_one_file = fake_convert

                worker = converter.ConversionWorker(
                    source_files,
                    {},
                    settings,
                    ui_queue,
                    cancel_event,
                    pause_event,
                )
                worker.run()
            finally:
                converter.pythoncom = original_pythoncom
                converter.convert_one_file = original_convert

            messages = []
            while not ui_queue.empty():
                messages.append(ui_queue.get_nowait())

            self.assertTrue(any(msg[0] == "done" and msg[1] == 2 and msg[2] == 0 and msg[3] is False for msg in messages))

    def test_worker_honors_pre_cancel(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_file = root / "a.pub"
            source_file.write_text("x", encoding="utf-8")

            settings = converter.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=converter.PB_INTENT_PRINTING,
                print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            ui_queue = queue.Queue()
            cancel_event = converter.threading.Event()
            pause_event = converter.threading.Event()
            cancel_event.set()

            original_pythoncom = converter.pythoncom

            try:
                converter.pythoncom = DummyPythonCom
                worker = converter.ConversionWorker(
                    [source_file],
                    {},
                    settings,
                    ui_queue,
                    cancel_event,
                    pause_event,
                )
                worker.run()
            finally:
                converter.pythoncom = original_pythoncom

            messages = []
            while not ui_queue.empty():
                messages.append(ui_queue.get_nowait())

            self.assertTrue(any(msg[0] == "done" and msg[3] is True for msg in messages))


    def test_worker_marks_file_cancelled_when_stopped_mid_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_files = [root / "a.pub", root / "b.pub"]
            for path in source_files:
                path.write_text("x", encoding="utf-8")

            settings = converter.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=converter.PB_INTENT_PRINTING,
                print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                timeout_seconds=0,
            )

            ui_queue = queue.Queue()
            cancel_event = converter.threading.Event()
            pause_event = converter.threading.Event()

            def stuck_convert(_src, _dst, _settings, on_started=None):
                cancel_event.set()
                time.sleep(1)

            original_pythoncom = converter.pythoncom
            original_convert = converter.convert_one_file
            try:
                converter.pythoncom = DummyPythonCom
                converter.convert_one_file = stuck_convert
                converter.ConversionWorker(
                    source_files, {}, settings, ui_queue, cancel_event, pause_event
                ).run()
            finally:
                converter.pythoncom = original_pythoncom
                converter.convert_one_file = original_convert

            messages = []
            while not ui_queue.empty():
                messages.append(ui_queue.get_nowait())

            self.assertIn(("file_status", str(source_files[0]), "Cancelled"), messages)
            self.assertNotIn(("file_status", str(source_files[1]), "Converting"), messages)
            self.assertIn(("done", 0, 0, True), messages)


class TimeoutGuardTests(unittest.TestCase):
    def _settings(self, timeout_seconds):
        return converter.ConversionSettings(
            output_mode="same_folder",
            output_folder=None,
            overwrite_existing=False,
            include_document_properties=True,
            use_pdfa=False,
            show_publisher_window=False,
            intent=converter.PB_INTENT_PRINTING,
            print_style=converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
            preserve_subfolders=False,
            timeout_seconds=timeout_seconds,
        )

    def test_passes_through_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def fake_convert(_src, dst, _settings, on_started=None):
                dst.write_text("pdf", encoding="utf-8")

            original_convert = converter.convert_one_file
            original_pythoncom = converter.pythoncom
            try:
                converter.convert_one_file = fake_convert
                converter.pythoncom = DummyPythonCom
                converter.convert_one_file_with_timeout(source, target, self._settings(5))
            finally:
                converter.convert_one_file = original_convert
                converter.pythoncom = original_pythoncom

            self.assertTrue(target.exists())

    def test_reraises_conversion_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def failing_convert(_src, _dst, _settings, on_started=None):
                raise RuntimeError("boom")

            original_convert = converter.convert_one_file
            original_pythoncom = converter.pythoncom
            try:
                converter.convert_one_file = failing_convert
                converter.pythoncom = DummyPythonCom
                with self.assertRaises(RuntimeError):
                    converter.convert_one_file_with_timeout(source, target, self._settings(5))
            finally:
                converter.convert_one_file = original_convert
                converter.pythoncom = original_pythoncom

    def test_raises_timeout_error_on_stuck_conversion(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def stuck_convert(_src, _dst, _settings, on_started=None):
                time.sleep(2)

            original_convert = converter.convert_one_file
            original_pythoncom = converter.pythoncom
            try:
                converter.convert_one_file = stuck_convert
                converter.pythoncom = DummyPythonCom
                with self.assertRaises(TimeoutError):
                    converter.convert_one_file_with_timeout(source, target, self._settings(0.2))
            finally:
                converter.convert_one_file = original_convert
                converter.pythoncom = original_pythoncom

    def test_zero_timeout_disables_the_guard(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            calls = []

            def fake_convert(src, dst, _settings, on_started=None):
                calls.append((src, dst))
                dst.write_text("pdf", encoding="utf-8")

            original_convert = converter.convert_one_file
            try:
                converter.convert_one_file = fake_convert
                converter.convert_one_file_with_timeout(source, target, self._settings(0))
            finally:
                converter.convert_one_file = original_convert

            self.assertEqual(calls, [(source, target)])


    def test_timeout_removes_partial_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def stuck_convert(_src, dst, _settings, on_started=None):
                converter.partial_pdf_path(dst).write_text("half", encoding="utf-8")
                time.sleep(1)

            original_convert = converter.convert_one_file
            original_pythoncom = converter.pythoncom
            try:
                converter.convert_one_file = stuck_convert
                converter.pythoncom = DummyPythonCom
                with self.assertRaises(TimeoutError):
                    converter.convert_one_file_with_timeout(source, target, self._settings(0.2))
            finally:
                converter.convert_one_file = original_convert
                converter.pythoncom = original_pythoncom

            self.assertFalse(converter.partial_pdf_path(target).exists())
            self.assertFalse(target.exists())

    def test_cancel_abandons_current_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            cancel_event = converter.threading.Event()

            def stuck_convert(_src, _dst, _settings, on_started=None):
                cancel_event.set()
                time.sleep(1)

            original_convert = converter.convert_one_file
            original_pythoncom = converter.pythoncom
            try:
                converter.convert_one_file = stuck_convert
                converter.pythoncom = DummyPythonCom
                started = time.monotonic()
                with self.assertRaises(converter.CancelledError):
                    # No time limit: only the cancel can end this early.
                    converter.convert_one_file_with_timeout(
                        source, target, self._settings(0), cancel_event=cancel_event
                    )
            finally:
                converter.convert_one_file = original_convert
                converter.pythoncom = original_pythoncom

            self.assertLess(time.monotonic() - started, 5)


class AtomicWriteTests(unittest.TestCase):
    def test_replaces_existing_pdf_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.pdf"
            target.write_text("old", encoding="utf-8")

            converter.write_pdf_atomically(target, lambda p: p.write_text("new", encoding="utf-8"))

            self.assertEqual(target.read_text(encoding="utf-8"), "new")
            self.assertFalse(converter.partial_pdf_path(target).exists())

    def test_failed_export_keeps_existing_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.pdf"
            target.write_text("old", encoding="utf-8")

            def failing_export(partial):
                partial.write_text("half", encoding="utf-8")
                raise RuntimeError("export failed")

            with self.assertRaises(RuntimeError):
                converter.write_pdf_atomically(target, failing_export)

            self.assertEqual(target.read_text(encoding="utf-8"), "old")
            self.assertFalse(converter.partial_pdf_path(target).exists())

    def test_empty_export_is_an_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "sub" / "a.pdf"

            with self.assertRaises(RuntimeError):
                converter.write_pdf_atomically(target, lambda p: p.write_bytes(b""))

            self.assertFalse(target.exists())
            self.assertFalse(converter.partial_pdf_path(target).exists())


class FolderScanTests(unittest.TestCase):
    def test_skips_lock_files_and_other_types(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "nested").mkdir()
            for name in ("b.pub", "A.PUB", "~$b.pub", "notes.txt", "nested/c.pub"):
                (root / name).write_text("x", encoding="utf-8")

            flat = [p.name for p in converter.iter_pub_files(root, recursive=False)]
            deep = [p.name for p in converter.iter_pub_files(root, recursive=True)]

            self.assertEqual(flat, ["A.PUB", "b.pub"])
            self.assertEqual(deep, ["A.PUB", "b.pub", "c.pub"])

    @unittest.skipIf(
        sys.platform.startswith("win") or (hasattr(converter.os, "geteuid") and converter.os.geteuid() == 0),
        "needs POSIX permissions as a non-root user",
    )
    def test_unreadable_subfolder_is_reported_and_skipped(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            locked = root / "locked"
            locked.mkdir()
            (locked / "hidden.pub").write_text("x", encoding="utf-8")
            (root / "a.pub").write_text("x", encoding="utf-8")

            errors = []
            locked.chmod(0)
            try:
                found = [p.name for p in converter.iter_pub_files(root, True, on_error=errors.append)]
            finally:
                locked.chmod(0o755)

            self.assertEqual(found, ["a.pub"])
            self.assertEqual(len(errors), 1)


class OutputFolderTests(unittest.TestCase):
    def test_single_folder(self):
        outputs = [Path("/out/a.pdf"), Path("/out/b.pdf")]
        self.assertEqual(converter.output_folder_to_open(outputs), Path("/out"))

    def test_common_parent_of_several_folders(self):
        outputs = [Path("/out/x/a.pdf"), Path("/out/y/b.pdf")]
        self.assertEqual(converter.output_folder_to_open(outputs), Path("/out"))

    def test_falls_back_to_first_folder_when_only_root_is_shared(self):
        outputs = [Path("/x/a.pdf"), Path("/y/b.pdf")]
        self.assertEqual(converter.output_folder_to_open(outputs), Path("/x"))

    def test_nothing_converted(self):
        self.assertIsNone(converter.output_folder_to_open([]))



class FormatExceptionTests(unittest.TestCase):
    def test_uses_message(self):
        self.assertEqual(converter.format_exception(RuntimeError("boom")), "boom")

    def test_falls_back_to_repr_when_message_is_empty(self):
        self.assertEqual(converter.format_exception(ValueError()), "ValueError()")

    def test_formats_com_errors(self):
        class FakeComError(Exception):
            pass

        class FakePywintypes:
            com_error = FakeComError

        error = FakeComError(
            -2147352567,
            "Exception occurred.",
            (0, "Microsoft Publisher", "The file is corrupt.", None, 0, -2146827284),
            None,
        )

        original = converter.pywintypes
        try:
            converter.pywintypes = FakePywintypes
            message = converter.format_exception(error)
        finally:
            converter.pywintypes = original

        self.assertEqual(
            message,
            "Exception occurred. - Microsoft Publisher - The file is corrupt.",
        )

if __name__ == "__main__":
    unittest.main()
