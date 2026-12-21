# Project Structure

How the code is organized and how a conversion flows through it. For what the
app does and how to use it, see [README.md](README.md); for how it got here,
see [DEV_HISTORY.md](DEV_HISTORY.md).

## Layout

```
pub_to_pdf_convert/
├── main.py                     Entry point: opens the GUI or runs the CLI
├── gui.py                      Tkinter desktop interface
├── cli.py                      "convert" command-line interface
├── converter.py                All conversion logic (no GUI dependencies)
├── app_settings.py             App data folder and saved-settings validation
├── version.py                  APP_VERSION
│
├── tests/                      unittest suite (see "Tests" below)
│
├── build_exe.bat               Sets up .venv, runs the tests, builds the EXE
├── pub_to_pdf_convert.spec     PyInstaller options (single source of truth)
├── requirements.txt            Runtime and build dependencies
├── .github/workflows/
│   ├── tests.yml               Tests on Linux and Windows, plus real LibreOffice
│   └── build.yml               Builds the EXE; publishes a release on v* tags
│
├── README.md                   User guide
├── STRUCTURE.md                This file
├── DEV_HISTORY.md              Development history and design decisions
└── LICENSE                     MIT
```

`.venv/`, `build/`, `dist/` and `Release/*.exe` are generated and not tracked.
An optional `icon.ico` in the project folder is picked up by the build.

## How the modules depend on each other

```
main.py ──┬── gui.py ──┐
          └── cli.py ──┼── app_settings.py ── converter.py
                       ├── converter.py
                       └── version.py
```

- `main.py` imports `gui` or `cli` only when needed, so the command line never
  loads tkinter.
- `converter.py` imports no other project module. It treats `pywin32` as
  optional, so it can be imported and tested on any OS.

## Inside `converter.py`

| Area | Main names | Purpose |
|---|---|---|
| Options | `ConversionSettings`, `INTENT_CHOICES`, `PRINT_STYLE_CHOICES`, `PB_*` | Settings for a batch, and Publisher's constants |
| Outcomes | `STATUS_*` | Final status of each file |
| Finding files | `iter_pub_files` | Folder scan; skips lock files and unreadable subfolders |
| Output paths | `expected_pdf_path`, `target_pdf_path`, `make_unique_path` | Where a PDF goes, and how name clashes are resolved |
| Skip existing | `OutputRecord`, `FileStamp` | Remembers which `.pub` each PDF came from, and whether either has changed |
| Reports | `write_report`, `ReportWriter` | CSV written all at once (GUI) or row by row (CLI) |
| Safe writing | `write_pdf_atomically`, `partial_pdf_path` | Export to a temporary file, then move it into place |
| Publisher engine | `start_publisher_tracked`, `convert_with_app`, `convert_one_file` | COM automation of Microsoft Publisher |
| Publisher reuse | `PublisherSession`, `_SessionThread` | Keeps one Publisher running across files |
| LibreOffice engine | `find_soffice`, `convert_with_libreoffice` | Runs headless `soffice` |
| Choosing an engine | `resolve_engine`, `ENGINE_*` | Turns "auto" into an installed engine |
| Timeout and Stop | `convert_one_file_with_timeout` | Abandons a stuck or cancelled file |
| Batch | `ConversionWorker` | Background thread that converts a list of files |

## How a conversion runs

1. The GUI or CLI collects `.pub` files, remembering the folder each came from
   so subfolders can be recreated in the output.
2. It builds a `ConversionSettings` and starts a `ConversionWorker` thread.
3. The worker calls `resolve_engine`, then for each file:
   1. waits while paused, and stops if cancelled;
   2. with "skip existing" on, skips the file if an earlier run already made
      its PDF and it hasn't changed since (`_find_existing_pdf`; when unsure,
      it converts);
   3. picks the output path with `target_pdf_path`;
   4. calls `convert_one_file_with_timeout`, which uses LibreOffice, a reused
      Publisher, or a fresh Publisher;
   5. reports the result.
4. Either engine writes to `~<name>.partial.pdf` beside the target. Only a
   complete, non-empty file replaces the real PDF.

### Threads and messages

The worker never touches the interface. It puts tuples on a queue, which the
GUI drains on a timer (`_drain_ui_queue`) and the CLI reads in a loop (`run`).

| Message | Meaning |
|---|---|
| `("progress_setup", total)` | The batch is starting |
| `("file_status", source, status)` | A file's status changed |
| `("result", source, status, output, error)` | A file finished |
| `("progress", files_finished)` | Files finished so far |
| `("log", text)` | A line for the user |
| `("debug", traceback)` | Error detail for the log file |
| `("fatal", message)` | The batch could not start |
| `("done", succeeded, failed, cancelled)` | The batch ended |

The GUI's folder scans (`FolderScan`) use the same queue, with one message of
their own: `("scan_done", scan, found, errors)`. Only one scan runs at a time,
the list is locked meanwhile, and the result of a cancelled scan is ignored.

Pause and Stop go the other way, as `threading.Event` objects given to the
worker. COM objects belong to the thread that created them, so all calls to one
Publisher instance happen on one thread.

## Files created at run time

| What | Where |
|---|---|
| Settings and log | `%LOCALAPPDATA%\pub_to_pdf_convert\` on Windows, `~/pub_to_pdf_convert/` elsewhere: `settings.json`, `log.txt`, `log.txt.old` |
| Record of converted files | `converted.sqlite3` in the same folder |
| LibreOffice profile | `pub_to_pdf_convert_libreoffice_profile_<pid>` in the system temp folder (not cleaned up automatically) |
| Unfinished PDF | `~<name>.partial.pdf` beside the target; removed when the file finishes or fails |

## Tests

Run everything with `python -m unittest discover -s tests`. No Publisher,
LibreOffice or tkinter is needed; the GUI tests are skipped without a display.

| File | Covers |
|---|---|
| `test_conversion_logic.py` | Output paths, worker flow, timeouts, safe writing, folder scans |
| `test_publisher_automation.py` | The Publisher path, using a fake COM object |
| `test_libreoffice.py` | The LibreOffice engine, using `fake_soffice.py` |
| `test_libreoffice_integration.py` | A real LibreOffice; skipped if not installed |
| `test_cli.py` | Command-line options, output and exit codes |
| `test_app_settings.py` | Validation of saved settings |
| `test_bulk_conversion.py` | "Skip existing", folder scans, and adding folders in the GUI |
| `test_review_fixes.py` | Regressions from the December 2026 review |

Only the window size, adding folders and converting them are tested in `gui.py`, and real Publisher conversions can
only be checked by hand on Windows.

## Where to make common changes

- **Add a conversion option:** add a field to `ConversionSettings` and use it in
  `converter.py`; add the flag in `cli.py` (`build_parser` and `run`); add the
  control in `gui.py` (`__init__`, `_build_ui` and `current_settings`). To
  remember it between launches, add it to `SETTINGS_VALIDATORS` under the same
  name as the GUI variable.
- **Add a worker message:** emit it in `ConversionWorker` and handle it in both
  `gui._drain_ui_queue` and `cli.run`.
- **Add an optional package loaded with `importlib`:** list it in the `.spec`
  hidden imports, or the EXE will silently leave it out.
- **Change how the EXE is built:** edit `pub_to_pdf_convert.spec`, not
  `build_exe.bat`.
