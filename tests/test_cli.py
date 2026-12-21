import csv
import io
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import cli  # noqa: E402
import converter  # noqa: E402
from test_publisher_automation import FakePublisherFactory, FakePythonCom  # noqa: E402


class ParserTests(unittest.TestCase):
    def test_every_print_style_has_a_name(self):
        self.assertEqual(len(cli.PRINT_STYLE_NAMES), len(converter.PRINT_STYLE_CHOICES))
        self.assertEqual(
            cli.PRINT_STYLE_NAMES["booklet-side-fold"],
            converter.PB_PRINT_STYLE_BOOKLET_SIDE_FOLD,
        )

    def test_defaults_match_the_app(self):
        args = cli.build_parser().parse_args(["x.pub"])
        self.assertEqual(cli.INTENT_NAMES[args.intent], converter.PB_INTENT_PRINTING)
        self.assertEqual(
            cli.PRINT_STYLE_NAMES[args.print_style],
            converter.PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
        )
        self.assertEqual(args.timeout, 300)


class CollectFilesTests(unittest.TestCase):
    def test_expands_folders_and_dedupes(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            (root / "sub").mkdir()
            for name in ("a.pub", "sub/b.pub", "notes.txt"):
                (root / name).write_text("x", encoding="utf-8")

            warnings = []
            files, roots = cli.collect_files(
                [root, root / "a.pub", root / "notes.txt", root / "missing.pub"],
                recursive=True,
                warn=warnings.append,
            )

            self.assertEqual([f.name for f in files], ["a.pub", "b.pub"])
            self.assertEqual(roots[converter.normalize_key(root / "sub" / "b.pub")], root)
            self.assertEqual(len(warnings), 2)


class RunTests(unittest.TestCase):
    def setUp(self):
        self._originals = (converter.DispatchEx, converter.pythoncom, converter.publisher_installed)
        converter.DispatchEx = FakePublisherFactory()
        converter.pythoncom = FakePythonCom
        # Let the default --engine auto pick the (fake) Publisher.
        converter.publisher_installed = lambda: True

        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name).resolve()
        # Keep the log and conversion record out of the real app data folder.
        for name, value in (("app_data_dir", self.root / "appdata"), ("output_record_path", self.root / "appdata" / "r.sqlite3")):
            patcher = mock.patch.object(cli, name, return_value=value)
            patcher.start()
            self.addCleanup(patcher.stop)
        (self.root / "in" / "nested").mkdir(parents=True)
        for name in ("in/good.pub", "in/nested/also_good.pub", "in/bad.pub"):
            (self.root / name).write_text("x", encoding="utf-8")

    def tearDown(self):
        converter.DispatchEx, converter.pythoncom, converter.publisher_installed = self._originals
        self._tmp.cleanup()

    def run_cli(self, *argv):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = cli.run([str(a) for a in argv])
        return code, out.getvalue(), err.getvalue()

    def test_converts_folder_preserving_structure_and_writes_report(self):
        report = self.root / "report.csv"
        code, out, _ = self.run_cli(
            self.root / "in", "-o", self.root / "out", "-r", "--report", report, "--reuse-publisher"
        )

        self.assertEqual(code, 1)  # bad.pub fails
        self.assertTrue((self.root / "out" / "good.pdf").exists())
        self.assertTrue((self.root / "out" / "nested" / "also_good.pdf").exists())
        self.assertIn("Finished: 2 succeeded, 1 failed, 0 skipped.", out)

        with open(report, encoding="utf-8-sig", newline="") as handle:
            rows = {Path(r["source"]).name: r for r in csv.DictReader(handle)}

        self.assertEqual(rows["good.pub"]["status"], converter.STATUS_DONE)
        self.assertEqual(rows["bad.pub"]["status"], converter.STATUS_FAILED)
        self.assertIn("could not export", rows["bad.pub"]["error"])

    def test_flat_output_and_success_exit_code(self):
        code, _, _ = self.run_cli(self.root / "in" / "good.pub", "-o", self.root / "flat", "--flat", "-q")

        self.assertEqual(code, 0)
        self.assertTrue((self.root / "flat" / "good.pdf").exists())

    def test_beside_source_by_default(self):
        code, _, _ = self.run_cli(self.root / "in" / "good.pub")

        self.assertEqual(code, 0)
        self.assertTrue((self.root / "in" / "good.pdf").exists())

    def test_no_input_files_is_a_usage_error(self):
        code, _, err = self.run_cli(self.root / "nothing-here")

        self.assertEqual(code, 2)
        self.assertIn("No .pub files", err)

    def test_quiet_mode_prints_failures(self):
        code, out, err = self.run_cli(self.root / "in" / "bad.pub", "-q")

        self.assertEqual(code, 1)
        self.assertIn("FAILED", err)
        self.assertNotIn("[1/1]", out)


class EntryPointTests(unittest.TestCase):
    def test_version(self):
        import main
        from version import APP_VERSION

        out = io.StringIO()
        with redirect_stdout(out):
            self.assertEqual(main.main(["--version"]), 0)
        self.assertEqual(out.getvalue().strip(), APP_VERSION)


if __name__ == "__main__":
    unittest.main()
