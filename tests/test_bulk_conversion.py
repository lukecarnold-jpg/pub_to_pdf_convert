"""
Tests for bulk conversion: "skip existing" must never miss a file, and a
folder scan must be cancellable and leave the list alone unless it succeeds.

The GUI tests are skipped where tkinter or a display isn't available.
"""

import faulthandler
import logging
import os
import queue
import sqlite3
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import converter  # noqa: E402

try:
    import gui
except ImportError:  # no tkinter
    gui = None


class TempFolderTestCase(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()

    def make_pub(self, name):
        path = self.root / "in" / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(name, encoding="utf-8")
        return path


class SkipExistingTests(TempFolderTestCase):
    def setUp(self):
        super().setUp()
        self.out = self.root / "out"
        self.out.mkdir()
        self.record_path = self.root / "record.sqlite3"

    def run_batch(self, *files, failing=(), overwrite=False, record=True, contents=False):
        """Convert into one flat folder; returns {source: status}. Each PDF holds its source's path."""
        settings = converter.ConversionSettings(
            output_mode="chosen_folder", output_folder=self.out, overwrite_existing=overwrite,
            include_document_properties=True, use_pdfa=False, show_publisher_window=False,
            intent=0, print_style=0, engine=converter.ENGINE_LIBREOFFICE, skip_existing=not overwrite,
        )

        def convert(source, target, *_args, **_kwargs):
            if source in failing:
                raise RuntimeError("boom")
            target.write_text(source.read_text(encoding="utf-8") if contents else str(source), encoding="utf-8")

        events = queue.Queue()
        with mock.patch.object(converter, "resolve_engine", return_value=converter.ENGINE_LIBREOFFICE), \
             mock.patch.object(converter, "convert_one_file_with_timeout", side_effect=convert):
            converter.ConversionWorker(
                list(files), {}, settings, events, threading.Event(), threading.Event(),
                record_path=self.record_path if record else None,
            ).run()

        return {Path(e[1]): e[2] for e in list(events.queue) if e[0] == "result"}

    def converted_sources(self):
        return sorted(Path(p.read_text(encoding="utf-8")) for p in self.out.glob("*.pdf"))

    def test_same_named_files_are_all_converted_then_all_skipped(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")

        for record in (True, False):
            with self.subTest(record_saved=record):
                for pdf in self.out.glob("*.pdf"):
                    pdf.unlink()
                self.assertEqual(self.run_batch(a, b, record=record), {a: "Done", b: "Done"})
                self.assertEqual(self.converted_sources(), [a, b])

        self.run_batch(a, b)
        self.assertEqual(self.run_batch(a, b), {a: "Skipped", b: "Skipped"})
        self.assertEqual(self.converted_sources(), [a, b])

    def test_new_file_sorted_between_old_ones_is_converted(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        self.run_batch(a, b)
        new = self.make_pub("aa/x.pub")

        self.assertEqual(self.run_batch(a, new, b), {a: "Skipped", new: "Done", b: "Skipped"})
        self.assertEqual(self.converted_sources(), [a, new, b])

    def test_file_that_failed_is_converted_on_its_own_later(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        self.assertEqual(self.run_batch(a, b, failing=[b]), {a: "Done", b: "Failed"})

        # "Retry failed" runs only b, and x.pdf belongs to a.
        self.assertEqual(self.run_batch(b), {b: "Done"})
        self.assertEqual(self.converted_sources(), [a, b])

    def test_unrecorded_pdf_is_skipped_only_when_one_file_could_own_it(self):
        a, b, only = self.make_pub("a/x.pub"), self.make_pub("b/x.pub"), self.make_pub("only.pub")
        (self.out / "x.pdf").write_text("old", encoding="utf-8")
        (self.out / "only.pdf").write_text("old", encoding="utf-8")

        self.assertEqual(self.run_batch(a, b, only), {a: "Done", b: "Done", only: "Skipped"})
        self.assertEqual((self.out / "x.pdf").read_text(encoding="utf-8"), "old")

    def test_overwriting_updates_who_a_pdf_belongs_to(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        self.run_batch(a)
        self.run_batch(b, overwrite=True)

        self.assertEqual(self.run_batch(a, b), {a: "Done", b: "Skipped"})

    def edit(self, path, text, seconds_later=60):
        """Change a file, with a modified time clearly after the original."""
        path.write_text(text, encoding="utf-8")
        later = time.time() + seconds_later
        os.utime(path, (later, later))

    def pdf_contents(self):
        return {p.name: p.read_text(encoding="utf-8") for p in self.out.glob("*.pdf")}

    def test_changed_file_replaces_its_own_pdf_once(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        self.run_batch(a, b, contents=True)
        self.edit(b, "b, second version")

        self.assertEqual(self.run_batch(a, b, contents=True), {a: "Skipped", b: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "a/x.pub", "x (2).pdf": "b, second version"})
        self.assertEqual(self.run_batch(a, b, contents=True), {a: "Skipped", b: "Skipped"})

    def test_restoring_an_older_version_counts_as_a_change(self):
        a = self.make_pub("a/x.pub")
        self.run_batch(a, contents=True)
        self.edit(a, "older version", seconds_later=-86400)
        self.assertEqual(self.run_batch(a, contents=True), {a: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "older version"})

    def test_failed_reconversion_keeps_the_old_pdf_and_is_tried_again(self):
        a = self.make_pub("a/x.pub")
        self.run_batch(a, contents=True)
        self.edit(a, "second version")
        self.assertEqual(self.run_batch(a, failing=[a], contents=True), {a: "Failed"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "a/x.pub"})
        self.assertEqual(self.run_batch(a, contents=True), {a: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "second version"})

    def test_pdf_edited_by_the_user_is_never_replaced(self):
        a = self.make_pub("a/x.pub")
        self.run_batch(a, contents=True)
        self.edit(self.out / "x.pdf", "with my notes")
        self.assertEqual(self.run_batch(a, contents=True), {a: "Skipped"})

        self.edit(a, "second version")
        self.assertEqual(self.run_batch(a, contents=True), {a: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "with my notes", "x (2).pdf": "second version"})
        self.assertEqual(self.run_batch(a, contents=True), {a: "Skipped"})

    def test_unrecorded_older_pdf_is_kept_beside_the_new_one(self):
        a = self.make_pub("a/x.pub")
        (self.out / "x.pdf").write_text("from elsewhere", encoding="utf-8")
        self.edit(a, "newer")
        self.assertEqual(self.run_batch(a, contents=True), {a: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "from elsewhere", "x (2).pdf": "newer"})

    def test_record_from_v1_3_0_still_works(self):
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        db = sqlite3.connect(self.record_path)
        db.execute("CREATE TABLE outputs (pdf TEXT PRIMARY KEY, source TEXT NOT NULL)")
        for name, source in (("x.pdf", a), ("x (2).pdf", b)):
            (self.out / name).write_text("old", encoding="utf-8")
            db.execute("INSERT INTO outputs VALUES (?, ?)", (converter.normalize_key(self.out / name), converter.normalize_key(source)))
        db.commit()
        db.close()

        self.assertEqual(self.run_batch(a, b, contents=True), {a: "Skipped", b: "Skipped"})
        self.edit(b, "second version")
        self.assertEqual(self.run_batch(a, b, contents=True), {a: "Skipped", b: "Done"})
        self.assertEqual(self.pdf_contents(), {"x.pdf": "old", "x (2).pdf": "old", "x (3).pdf": "second version"})

    def test_deleted_pdf_is_converted_again(self):
        a = self.make_pub("a/x.pub")
        self.run_batch(a)
        (self.out / "x.pdf").unlink()
        self.assertEqual(self.run_batch(a), {a: "Done"})

    def test_unusable_record_does_not_stop_the_batch(self):
        self.record_path.write_text("this is not a database" * 100, encoding="utf-8")
        a, b = self.make_pub("a/x.pub"), self.make_pub("b/x.pub")

        with self.assertLogs("pub_to_pdf_convert", logging.WARNING):
            self.assertEqual(self.run_batch(a, b), {a: "Done", b: "Done"})


class ScanCancelTests(TempFolderTestCase):
    def test_scan_stops_when_asked(self):
        for i in range(5):
            self.make_pub(f"{i}/x.pub")
        checks = iter([False, False, True])

        with self.assertRaises(converter.CancelledError):
            list(converter.iter_pub_files(self.root / "in", True, should_stop=lambda: next(checks)))


@unittest.skipIf(gui is None, "tkinter is not available")
class GuiFolderScanTests(TempFolderTestCase):
    # One window is shared by every test: creating a second Tk window after
    # destroying the first can hang Tk itself on macOS.
    @classmethod
    def setUpClass(cls):
        tmp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        appdata = Path(tmp.name) / "appdata"
        cls.boxes = mock.Mock()

        for patcher in (
            mock.patch.object(gui, "app_data_dir", return_value=appdata),
            mock.patch.object(gui, "output_record_path", return_value=appdata / "r.sqlite3"),
            mock.patch.object(gui, "messagebox", cls.boxes),
        ):
            patcher.start()
            cls.addClassCleanup(patcher.stop)

        logger = logging.getLogger("pub_to_pdf_convert")
        cls.addClassCleanup(setattr, logger, "handlers", list(logger.handlers))

        # End the process with a traceback, rather than stall, if Tk hangs.
        faulthandler.dump_traceback_later(60, exit=True, file=sys.__stderr__)
        cls.addClassCleanup(faulthandler.cancel_dump_traceback_later)

        try:
            cls.app = gui.PublisherPdfGui()
        except gui.tk.TclError as exc:
            raise unittest.SkipTest(f"no display: {exc}")

        cls.app.withdraw()
        cls.addClassCleanup(cls.app.destroy)

    def setUp(self):
        super().setUp()
        self.boxes.reset_mock()
        self.app.cancel_scan()
        self.app.clear_files()
        self.app.output_mode.set("same_folder")

        self.old = self.root / "old.pub"
        self.old.write_text("x", encoding="utf-8")
        self.app.add_path(self.old)

        self.source = self.root / "in"
        self.source.mkdir()
        chooser = mock.patch.object(gui.filedialog, "askdirectory", return_value=str(self.source))
        self.ask_folder = chooser.start()
        self.addCleanup(chooser.stop)

    def wait_until(self, condition):
        deadline = time.monotonic() + 10
        while not condition():
            self.assertLess(time.monotonic(), deadline, "timed out")
            self.app.update()
            time.sleep(0.01)

    def finish_scan(self):
        self.wait_until(lambda: self.app._scan is None)

    def test_window_is_large_enough_for_its_content_and_fits_the_screen(self):
        for screen in ((1920, 1080), (1366, 768)):
            with self.subTest(screen=screen), \
                 mock.patch.object(self.app, "winfo_screenwidth", return_value=screen[0]), \
                 mock.patch.object(self.app, "winfo_screenheight", return_value=screen[1]):
                self.app._fit_to_content()
                width, height = self.app.minsize()
                self.assertGreaterEqual(width, min(self.app.winfo_reqwidth(), screen[0]))
                self.assertGreaterEqual(height, min(self.app.winfo_reqheight(), screen[1] - 120))
                self.assertLessEqual(width, screen[0])
                self.assertLess(height, screen[1])

    def test_controls_stay_visible_on_a_small_screen(self):
        # Only the list and log may give up space when the window is short.
        root = self.app.winfo_children()[0]
        stretchy = {row for row in range(root.grid_size()[1]) if root.rowconfigure(row)["weight"]}
        self.assertEqual(stretchy, {0, 4})
        self.assertNotIn(self.app.start_btn.master.grid_info()["row"], stretchy)
        self.assertNotIn(self.app.progress.master.grid_info()["row"], stretchy)

    def test_adding_a_folder_keeps_the_list_and_adds_to_it(self):
        files = [self.make_pub("a/x.pub"), self.make_pub("b/x.pub")]
        self.app.add_folder()
        self.assertEqual(self.app.files, [self.old])  # still scanning
        self.finish_scan()

        self.assertEqual(self.app.files, [self.old, *files])
        roots = [self.app.file_source_roots[converter.normalize_key(f)] for f in files]
        self.assertEqual(roots, [self.source, self.source])

    def test_added_folder_is_converted_into_the_output_folder_with_its_structure(self):
        """The whole job the separate bulk section used to do."""
        self.app.clear_files()
        self.make_pub("a/x.pub"), self.make_pub("b/x.pub")
        self.app.add_folder()
        self.finish_scan()
        out = self.root / "out"
        self.app.output_mode.set("chosen_folder")
        self.app.output_folder.set(str(out))

        def convert(source, target, *_args, **_kwargs):
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(str(source), encoding="utf-8")

        for keep, expected in ((True, ["a/x.pdf", "b/x.pdf"]), (False, ["x (2).pdf", "x.pdf"])):
            with self.subTest(keep_structure=keep):
                for pdf in list(out.rglob("*.pdf")):
                    pdf.unlink()
                self.app.preserve_subfolders.set(keep)
                with mock.patch.object(gui, "resolve_engine"), \
                     mock.patch.object(converter, "resolve_engine", return_value=converter.ENGINE_LIBREOFFICE), \
                     mock.patch.object(converter, "convert_one_file_with_timeout", side_effect=convert):
                    self.app.start_conversion()
                    self.wait_until(lambda: self.app.worker is None)
                self.assertEqual(sorted(p.relative_to(out).as_posix() for p in out.rglob("*.pdf")), expected)

    def test_convert_leaves_out_files_already_done(self):
        statuses = {name: self.make_pub(f"{name}.pub") for name in ("Done", "Failed", "Skipped", "Ready")}
        self.app.clear_files()
        for status, path in statuses.items():
            self.app.add_path(path)
            self.app.tree.set(converter.normalize_key(path), "status", status)

        def converted(answer=None, **kwargs):
            """The files a click on Convert would hand to the worker."""
            self.boxes.askyesno.reset_mock()
            self.boxes.askyesno.return_value = answer
            with mock.patch.object(gui, "resolve_engine"), mock.patch.object(gui, "ConversionWorker") as worker:
                worker.return_value.is_alive.return_value = False
                self.app.start_conversion(**kwargs)
                self.app._finish_ui()
            return worker.call_args.args[0] if worker.called else None

        self.assertEqual(converted(), [statuses["Failed"], statuses["Skipped"], statuses["Ready"]])
        self.boxes.askyesno.assert_not_called()
        done_key = converter.normalize_key(statuses["Done"])
        self.assertEqual(self.app.tree.set(done_key, "status"), "Done")

        # Retry passes its own files, and is not filtered.
        self.assertEqual(converted(files=[statuses["Done"]]), [statuses["Done"]])

        for path in statuses.values():
            self.app.tree.set(converter.normalize_key(path), "status", "Done")
        self.assertIsNone(converted(answer=False))
        self.assertEqual(self.app.tree.set(done_key, "status"), "Done")
        self.assertEqual(converted(answer=True), list(statuses.values()))

    def test_structure_option_only_applies_to_an_output_folder(self):
        for mode, state in (("same_folder", "disabled"), ("chosen_folder", "normal")):
            self.app.output_mode.set(mode)
            self.app._sync_output_controls()
            self.assertEqual(str(self.app.preserve_subfolders_chk.cget("state")), state)

    def test_add_folder_reopens_where_it_was_last_used(self):
        self.app.add_folder()
        self.finish_scan()
        self.app.add_folder()
        self.finish_scan()
        self.assertEqual(self.ask_folder.call_args.kwargs["initialdir"], str(self.source))

    def test_empty_folder_keeps_the_list(self):
        self.app.add_folder()
        self.finish_scan()
        self.assertEqual(self.app.files, [self.old])

    def test_unreadable_folder_keeps_the_list(self):
        with mock.patch.object(gui, "iter_pub_files", side_effect=PermissionError("denied")):
            self.app.add_folder()
            self.finish_scan()
        self.boxes.showerror.assert_called_once()
        self.assertEqual(self.app.files, [self.old])

    def test_cancel_works_while_the_folder_is_stuck(self):
        release = threading.Event()
        self.addCleanup(release.set)
        new = self.make_pub("new.pub")

        def stuck_scan(*_args, **_kwargs):
            release.wait(10)
            return iter([new])

        with mock.patch.object(gui, "iter_pub_files", side_effect=stuck_scan):
            self.app.add_folder()
            self.app.update()
            self.assertEqual(str(self.app.start_btn.cget("state")), "disabled")
            self.app.clear_files()  # refused while scanning
            self.app.cancel_scan()
            self.assertEqual(str(self.app.start_btn.cget("state")), "normal")
            release.set()
            time.sleep(0.2)
            self.app.update()

        self.assertEqual(self.app.files, [self.old])

    def test_result_of_a_cancelled_scan_is_ignored(self):
        scan = gui.FolderScan([self.source], True)
        self.app._finish_scan(scan, [(self.make_pub("new.pub"), self.source)], [])
        self.assertEqual(self.app.files, [self.old])

    def test_dropping_several_folders_and_a_file_adds_them_all(self):
        self.make_pub("a/x.pub"), self.make_pub("b/y.pub")
        extra = self.make_pub("extra.pub")
        self.app.add_paths([str(self.source / "a"), str(self.source / "b"), str(extra)])
        self.finish_scan()
        self.assertEqual(len(self.app.files), 4)
        self.assertEqual(self.app.status_text.get(), "Added 3 file(s).")


if __name__ == "__main__":
    unittest.main()
