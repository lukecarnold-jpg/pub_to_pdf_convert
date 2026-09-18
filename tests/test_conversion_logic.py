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


if __name__ == "__main__":
    unittest.main()
