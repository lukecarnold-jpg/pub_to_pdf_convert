import queue
import tempfile
import time
import unittest
from pathlib import Path

import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import main  # noqa: E402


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

            settings = main.ConversionSettings(
                output_mode="chosen_folder",
                output_folder=output_root,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=main.PB_INTENT_PRINTING,
                print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=True,
            )

            result = main.target_pdf_path(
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

            settings = main.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=main.PB_INTENT_PRINTING,
                print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            used = {main.normalize_key(root / "example.pdf")}
            result = main.target_pdf_path(source_file, settings, used_output_keys=used)

            self.assertEqual(result, root / "example (2).pdf")


class WorkerFlowTests(unittest.TestCase):
    def test_worker_emits_done_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_files = [root / "a.pub", root / "b.pub"]
            for path in source_files:
                path.write_text("x", encoding="utf-8")

            settings = main.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=main.PB_INTENT_PRINTING,
                print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            ui_queue = queue.Queue()
            cancel_event = main.threading.Event()
            pause_event = main.threading.Event()

            original_pythoncom = main.pythoncom
            original_convert = main.convert_one_file

            def fake_convert(_src, dst, _settings):
                dst.write_text("pdf", encoding="utf-8")

            try:
                main.pythoncom = DummyPythonCom
                main.convert_one_file = fake_convert

                worker = main.ConversionWorker(
                    source_files,
                    {},
                    settings,
                    ui_queue,
                    cancel_event,
                    pause_event,
                )
                worker.run()
            finally:
                main.pythoncom = original_pythoncom
                main.convert_one_file = original_convert

            messages = []
            while not ui_queue.empty():
                messages.append(ui_queue.get_nowait())

            self.assertTrue(any(msg[0] == "done" and msg[1] == 2 and msg[2] == 0 and msg[3] is False for msg in messages))

    def test_worker_honors_pre_cancel(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source_file = root / "a.pub"
            source_file.write_text("x", encoding="utf-8")

            settings = main.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=main.PB_INTENT_PRINTING,
                print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                preserve_subfolders=False,
            )

            ui_queue = queue.Queue()
            cancel_event = main.threading.Event()
            pause_event = main.threading.Event()
            cancel_event.set()

            original_pythoncom = main.pythoncom

            try:
                main.pythoncom = DummyPythonCom
                worker = main.ConversionWorker(
                    [source_file],
                    {},
                    settings,
                    ui_queue,
                    cancel_event,
                    pause_event,
                )
                worker.run()
            finally:
                main.pythoncom = original_pythoncom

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

            settings = main.ConversionSettings(
                output_mode="same_folder",
                output_folder=None,
                overwrite_existing=False,
                include_document_properties=True,
                use_pdfa=False,
                show_publisher_window=False,
                intent=main.PB_INTENT_PRINTING,
                print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
                timeout_seconds=0,
            )

            ui_queue = queue.Queue()
            cancel_event = main.threading.Event()
            pause_event = main.threading.Event()

            def stuck_convert(_src, _dst, _settings):
                cancel_event.set()
                time.sleep(1)

            original_pythoncom = main.pythoncom
            original_convert = main.convert_one_file
            try:
                main.pythoncom = DummyPythonCom
                main.convert_one_file = stuck_convert
                main.ConversionWorker(
                    source_files, {}, settings, ui_queue, cancel_event, pause_event
                ).run()
            finally:
                main.pythoncom = original_pythoncom
                main.convert_one_file = original_convert

            messages = []
            while not ui_queue.empty():
                messages.append(ui_queue.get_nowait())

            self.assertIn(("file_status", str(source_files[0]), "Cancelled"), messages)
            self.assertNotIn(("file_status", str(source_files[1]), "Converting"), messages)
            self.assertIn(("done", 0, 0, True), messages)


class TimeoutGuardTests(unittest.TestCase):
    def _settings(self, timeout_seconds):
        return main.ConversionSettings(
            output_mode="same_folder",
            output_folder=None,
            overwrite_existing=False,
            include_document_properties=True,
            use_pdfa=False,
            show_publisher_window=False,
            intent=main.PB_INTENT_PRINTING,
            print_style=main.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
            preserve_subfolders=False,
            timeout_seconds=timeout_seconds,
        )

    def test_passes_through_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def fake_convert(_src, dst, _settings):
                dst.write_text("pdf", encoding="utf-8")

            original_convert = main.convert_one_file
            original_pythoncom = main.pythoncom
            try:
                main.convert_one_file = fake_convert
                main.pythoncom = DummyPythonCom
                main.convert_one_file_with_timeout(source, target, self._settings(5))
            finally:
                main.convert_one_file = original_convert
                main.pythoncom = original_pythoncom

            self.assertTrue(target.exists())

    def test_reraises_conversion_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def failing_convert(_src, _dst, _settings):
                raise RuntimeError("boom")

            original_convert = main.convert_one_file
            original_pythoncom = main.pythoncom
            try:
                main.convert_one_file = failing_convert
                main.pythoncom = DummyPythonCom
                with self.assertRaises(RuntimeError):
                    main.convert_one_file_with_timeout(source, target, self._settings(5))
            finally:
                main.convert_one_file = original_convert
                main.pythoncom = original_pythoncom

    def test_raises_timeout_error_on_stuck_conversion(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def stuck_convert(_src, _dst, _settings):
                time.sleep(2)

            original_convert = main.convert_one_file
            original_pythoncom = main.pythoncom
            try:
                main.convert_one_file = stuck_convert
                main.pythoncom = DummyPythonCom
                with self.assertRaises(TimeoutError):
                    main.convert_one_file_with_timeout(source, target, self._settings(0.2))
            finally:
                main.convert_one_file = original_convert
                main.pythoncom = original_pythoncom

    def test_zero_timeout_disables_the_guard(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            calls = []

            def fake_convert(src, dst, _settings):
                calls.append((src, dst))
                dst.write_text("pdf", encoding="utf-8")

            original_convert = main.convert_one_file
            try:
                main.convert_one_file = fake_convert
                main.convert_one_file_with_timeout(source, target, self._settings(0))
            finally:
                main.convert_one_file = original_convert

            self.assertEqual(calls, [(source, target)])


    def test_timeout_removes_partial_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            def stuck_convert(_src, dst, _settings):
                main.partial_pdf_path(dst).write_text("half", encoding="utf-8")
                time.sleep(1)

            original_convert = main.convert_one_file
            original_pythoncom = main.pythoncom
            try:
                main.convert_one_file = stuck_convert
                main.pythoncom = DummyPythonCom
                with self.assertRaises(TimeoutError):
                    main.convert_one_file_with_timeout(source, target, self._settings(0.2))
            finally:
                main.convert_one_file = original_convert
                main.pythoncom = original_pythoncom

            self.assertFalse(main.partial_pdf_path(target).exists())
            self.assertFalse(target.exists())

    def test_cancel_abandons_current_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "a.pub"
            target = root / "a.pdf"
            source.write_text("x", encoding="utf-8")

            cancel_event = main.threading.Event()

            def stuck_convert(_src, _dst, _settings):
                cancel_event.set()
                time.sleep(1)

            original_convert = main.convert_one_file
            original_pythoncom = main.pythoncom
            try:
                main.convert_one_file = stuck_convert
                main.pythoncom = DummyPythonCom
                started = time.monotonic()
                with self.assertRaises(main.CancelledError):
                    # No time limit: only the cancel can end this early.
                    main.convert_one_file_with_timeout(
                        source, target, self._settings(0), cancel_event=cancel_event
                    )
            finally:
                main.convert_one_file = original_convert
                main.pythoncom = original_pythoncom

            self.assertLess(time.monotonic() - started, 5)


class AtomicWriteTests(unittest.TestCase):
    def test_replaces_existing_pdf_on_success(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.pdf"
            target.write_text("old", encoding="utf-8")

            main.write_pdf_atomically(target, lambda p: p.write_text("new", encoding="utf-8"))

            self.assertEqual(target.read_text(encoding="utf-8"), "new")
            self.assertFalse(main.partial_pdf_path(target).exists())

    def test_failed_export_keeps_existing_pdf(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "a.pdf"
            target.write_text("old", encoding="utf-8")

            def failing_export(partial):
                partial.write_text("half", encoding="utf-8")
                raise RuntimeError("export failed")

            with self.assertRaises(RuntimeError):
                main.write_pdf_atomically(target, failing_export)

            self.assertEqual(target.read_text(encoding="utf-8"), "old")
            self.assertFalse(main.partial_pdf_path(target).exists())

    def test_empty_export_is_an_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "sub" / "a.pdf"

            with self.assertRaises(RuntimeError):
                main.write_pdf_atomically(target, lambda p: p.write_bytes(b""))

            self.assertFalse(target.exists())
            self.assertFalse(main.partial_pdf_path(target).exists())


class SettingsTests(unittest.TestCase):
    def test_keeps_valid_values(self):
        data = {
            "output_mode": "chosen_folder",
            "intent_label": next(iter(main.INTENT_CHOICES)),
            "print_style_label": "Envelope",
            "timeout_seconds": 120,
            "use_pdfa": True,
            "output_folder": "C:/out",
        }

        self.assertEqual(main.sanitize_settings(data), data)

    def test_drops_invalid_and_unknown_values(self):
        data = {
            "output_mode": "somewhere_else",
            "intent_label": "A label from an older version",
            "print_style_label": ["not", "a", "string"],
            "timeout_seconds": -5,
            "use_pdfa": "yes",
            "unknown_key": 1,
        }

        self.assertEqual(main.sanitize_settings(data), {})

    def test_rejects_non_dict(self):
        self.assertEqual(main.sanitize_settings(["a"]), {})
        self.assertEqual(main.sanitize_settings(None), {})

    def test_bool_is_not_a_timeout(self):
        self.assertEqual(main.sanitize_settings({"timeout_seconds": True}), {})


class FolderScanTests(unittest.TestCase):
    def test_skips_lock_files_and_other_types(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "nested").mkdir()
            for name in ("b.pub", "A.PUB", "~$b.pub", "notes.txt", "nested/c.pub"):
                (root / name).write_text("x", encoding="utf-8")

            flat = [p.name for p in main.iter_pub_files(root, recursive=False)]
            deep = [p.name for p in main.iter_pub_files(root, recursive=True)]

            self.assertEqual(flat, ["A.PUB", "b.pub"])
            self.assertEqual(deep, ["A.PUB", "b.pub", "c.pub"])

    @unittest.skipIf(
        sys.platform.startswith("win") or (hasattr(main.os, "geteuid") and main.os.geteuid() == 0),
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
                found = [p.name for p in main.iter_pub_files(root, True, on_error=errors.append)]
            finally:
                locked.chmod(0o755)

            self.assertEqual(found, ["a.pub"])
            self.assertEqual(len(errors), 1)


class OutputFolderTests(unittest.TestCase):
    def test_single_folder(self):
        outputs = [Path("/out/a.pdf"), Path("/out/b.pdf")]
        self.assertEqual(main.output_folder_to_open(outputs), Path("/out"))

    def test_common_parent_of_several_folders(self):
        outputs = [Path("/out/x/a.pdf"), Path("/out/y/b.pdf")]
        self.assertEqual(main.output_folder_to_open(outputs), Path("/out"))

    def test_falls_back_to_first_folder_when_only_root_is_shared(self):
        outputs = [Path("/x/a.pdf"), Path("/y/b.pdf")]
        self.assertEqual(main.output_folder_to_open(outputs), Path("/x"))

    def test_nothing_converted(self):
        self.assertIsNone(main.output_folder_to_open([]))


if __name__ == "__main__":
    unittest.main()
