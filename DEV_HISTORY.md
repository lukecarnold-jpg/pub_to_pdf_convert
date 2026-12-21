# Development History

A chronological record of how this project evolved, derived from the git log.
Commit hashes are short-form and refer to `main`.

## 2026-06-03 — Initial build

- `e670cfa`, `9267dc8` (Push 1) — Repository created and the first working
  version of `main.py` committed: a single-file Tkinter GUI (~1,275 lines)
  that drives Microsoft Publisher through late-bound COM automation
  (`pywin32`) to export `.pub` files to PDF, with manual file selection,
  bulk folder conversion, and a background worker thread.
- `b44e8f3` (Push 2) — Fixed lint errors and warnings from the initial push.
- `5fd4a12`–`80005ac` (Push 3–8) — Added `README.md` and `build_exe.bat`,
  then iterated on both (output directory handling, `PyInstaller` hidden
  imports) to get a reliable one-file EXE build.
- `ee38dfb`–`5561c9b` (Push 9–11) — More build-script and README passes;
  README gained full build/usage instructions.
- `e5198b7` (Push 12) — Further README/build script cleanup.
- `53dcd0d` → `4dbd2e1` (Push 13, 16) — Renamed `main.py` to
  `pub_to_pdf_gui.py` and then reverted the rename shortly after.
- `d2c607e`–`9ca415b` (Push 14–17) — Continued build-script iteration.
- `5c3b418` (Push 18) — Error correction.
- `df33142` (Push 19) — First confirmed successful end-to-end test of the
  build.
- `1c98133` (Push 20) — README update.

## 2026-06-05 — Feature expansion

- `0f066e7` (Push 21) — The largest early feature push (+291 lines net):
  - Added the `ToolTip` class for hover help on controls.
  - Added pause/resume support (`toggle_pause`, pause/cancel events on the
    worker thread).
  - Added sortable columns on the file list (`_sort_treeview`).
  - Added `format_time` for elapsed/ETA display during conversion.
  - Added `resource_path` for locating bundled resources (e.g. `icon.ico`)
    correctly both when run from source and when frozen by PyInstaller.
  - Added "open output folder when finished" (`_open_output_folder`).
- `a01befa` (Push 22) — README and `main.py` touch-ups.
- `9321b3b` (Push 23) — Fixed an import error introduced by the Push 21
  changes.

## 2026-06-10 — Windows 11 UI overhaul

- `c34dce8` (Push 24) — Added `WINDOWS11_UI_UPGRADE.md` describing a planned
  Fluent Design refresh, and added `ttkbootstrap` as a dependency.
- `49fd8ea` (Push 25) — Wired in `ttkbootstrap` for the Windows 11 look
  (dark theme, Segoe UI typography, themed buttons), with a guarded import
  and graceful fallback to plain `ttk` if the package isn't installed.
- `9ed5e28` (Push 26) — Adjusted tooltip background/foreground colors so
  they stay readable against both the light and dark system color schemes.
- `6e742ce` (Push 27) — Introduced `apply_sv_ttk_theme` / `get_sv_ttk_theme`
  wrapper functions so the optional `sv_ttk` fallback theme is only used
  through calls guarded with `getattr`/`callable` checks — avoids a hard
  crash if an installed `sv_ttk` version doesn't expose the expected API.

## 2026-06-13 to 2026-06-19 — Bug fixes and first test suite

- `b36c763` (Push 28) — Committed PyInstaller's `build/` output directory
  into the repository (in hindsight, this bloated the repo with generated
  binaries — see Maintenance below).
- `86cd690` (Push 29) — `add_path()` gained a `source_root` parameter so
  bulk folder conversions correctly track each file's originating root,
  fixing subfolder-structure preservation for nested bulk conversions.
  Also added `tests/test_conversion_logic.py`, the project's first
  automated test suite: four `unittest` cases covering
  `target_pdf_path()` (subfolder preservation, unique-filename generation)
  and `ConversionWorker` (successful run, pre-cancelled run), all runnable
  without Windows or Publisher installed.

## 2026-09-18 — Maintenance

- `eec7475` — Removed `build/`, `dist/`, and `Release/pub_to_pdf_convert.exe`
  from git tracking (they were already covered by `.gitignore` but had been
  committed before those rules existed, adding tens of megabytes of
  regenerable binaries to every clone). Also added
  `PublisherPdfGui.report_callback_exception`, so an uncaught exception
  inside a Tkinter callback is logged to the in-app Log panel and shown in
  a dialog instead of disappearing silently — the packaged EXE is built
  with `--windowed`, so it has no console for Tkinter's default
  stderr-traceback behavior.
- `2c3baf8` — Added a per-file conversion timeout
  (`convert_one_file_with_timeout()`). Publisher can block indefinitely on
  a modal dialog (a corrupted or password-protected file, for example)
  even with `DisplayAlerts` disabled, which previously froze the entire
  batch. Each file now converts on its own thread with a configurable
  timeout (default 300s, 0 disables it); on timeout, the stuck `MSPUB.EXE`
  process is identified and force-closed so the batch can move on, and the
  file is reported as "Timed out" rather than hanging the app.
- `8476fdf` — A grouped follow-up pass:
  - Added `.github/workflows/tests.yml`, running the existing unit test
    suite on every push/PR across Linux and Windows, Python 3.11/3.12.
  - Tightened `requirements.txt` from open-ended `>=` to `~=`
    compatible-release pins for `ttkbootstrap`, `sv-ttk`, and
    `pyinstaller` (left `pywin32` as `>=`, since its build-number
    versioning isn't semver).
  - Added `APP_VERSION`, shown in the window title, so a bug report can be
    tied to a specific build.
  - Added a persistent, rotating log file and settings-remembering (last
    used output folder, intent, print style, timeout, etc.), stored per
    user under `app_data_dir()` (`%LOCALAPPDATA%\pub_to_pdf_convert` on
    Windows) so history and preferences survive restarts.
  - Added a "Retry failed" button that re-runs conversion for just the
    files marked Failed/Timed out in the last run, instead of requiring
    the whole batch to be re-queued.

## 2026-10-08 to 2026-10-09 — Review fixes, restructure, CLI, LibreOffice

Work on the `review-improvements` branch following a full project review.

- `318344d` — Bug fixes and reliability:
  - PDFs are exported to a temporary `~<name>.partial.pdf` and moved into
    place only once complete (`write_pdf_atomically()`), so a failed export
    can no longer delete an existing PDF when overwriting, or leave a
    truncated one behind.
  - Saved settings are validated on load (`sanitize_settings()`), so a
    renamed option label can't crash a later conversion.
  - Theme colors are read from the active ttk theme (`theme_colors()`)
    instead of creating a second Tk root per tooltip or hard-coding a dark
    palette; the starting theme follows the Windows light/dark setting.
  - Stop now abandons the current file immediately (force-closing
    Publisher), closing mid-batch offers to stop and close, unreadable
    subfolders are skipped instead of aborting scans, tracebacks always go
    to the log file, and the elapsed time/ETA tick every second.
- `8461c97` — Split the ~2,200-line `main.py` into `converter.py` (no GUI
  dependencies), `app_settings.py`, `gui.py` and `version.py`, leaving
  `main.py` as the entry point; tests no longer need tkinter. The `.spec`
  file became the single build configuration (it was previously
  overwritten by `build_exe.bat`'s command-line flags), UPX was disabled to
  reduce antivirus false positives, and pushing a `v*` tag now publishes a
  GitHub Release. `WINDOWS11_UI_UPGRADE.md` was retired.
- `c7e8d1d` — New features:
  - `convert` command-line mode with a CSV `--report` and scripting exit
    codes; files dropped on the EXE open the app with them queued.
  - Optional Publisher reuse across a batch (`PublisherSession`), restarted
    after any failure and every 25 files.
  - A PDF column, double-click to open a PDF, a Save report button, and
    optional drag and drop (`tkinterdnd2`).
  - Fixed a long-standing packaging bug: `ttkbootstrap`/`sv_ttk` were
    loaded via `importlib`, which PyInstaller can't see, so the shipped EXE
    never contained them and always fell back to plain Tk styling. They are
    now hidden imports, and CI fails if they go missing.
  - Tests gained a fake Publisher COM object, covering the conversion path
    itself for the first time.
- `7753ac4` — LibreOffice fallback engine. With Publisher retired, an
  Automatic/Publisher/LibreOffice converter choice was added; LibreOffice
  runs headless with a dedicated profile and honors the same timeout, Stop
  and safe-write behavior. A new CI job tests it against a real
  LibreOffice.

- `07aca64` — Hardened `build_exe.bat`: it stops on failed installs, checks the
  Python version and optional packages, runs the tests before building, and
  confirms the EXE exists afterwards. `.gitattributes` keeps `.bat` files CRLF.

## 2026-12-21 — License and second review

Work on the `improve-build-script` branch (pull request #2).

- `82c7d4b` — Added the MIT License.
- `bf71100` — Fixes and features from the review:
  - A timeout or Stop could force-close a Publisher window the user had opened
    themselves. Only processes that appear while the app is starting its own
    Publisher are now candidates (`start_publisher_tracked()`).
  - `Document.Close` was called with an argument, but Microsoft documents
    none. It is now called without one, and a reused Publisher is restarted if
    a document won't close.
  - Re-running a batch with overwrite on no longer adds another numbered copy
    each time when two files share a name.
  - The CLI returns a failing exit code for unreadable inputs or an unwritable
    report, writes the report row by row (`ReportWriter`), and saves
    tracebacks to the log file.
  - Added "skip existing" (`--skip-existing` and a GUI checkbox) for re-running
    an archive.
  - Stopping a retry keeps the remaining files marked Failed, so they can be
    retried again.
  - **Add folder** and drag and drop scan in the background. Bulk loading still
    scans on the UI thread.
  - Each running copy of the app uses its own LibreOffice profile, and a
    failure to disable macros is logged.
  - Double-clicking a column header no longer opens a PDF, and the GUI rejects
    timeouts over an hour.
  - Added `tests/test_review_fixes.py`.
- `62533a2` — Updated the README, limited `pywin32` to Windows in
  `requirements.txt`, and added Python 3.14 to the test matrix.
- `a3d789c` — Added `STRUCTURE.md`, describing the code layout and conversion flow.

## 2026-12-21 — Releases v1.2.0 to v1.4.0

The first published releases. v1.3.0 and v1.4.0 are full releases, and v1.4.0 is
the latest; the others are pre-releases.

### v1.2.0 (pre-release)

- The license and review work above (pull requests #1 to #3).
- Its "skip existing" option could miss files; see v1.2.1.

### v1.2.1 (pre-release)

- `5377bca` — Fixes to bulk conversion (pull request #5):
  - "Skip existing" could silently miss a file: when two files with the same
    name went to one folder, the second was taken as already converted. The app
    now records which `.pub` each PDF came from (`OutputRecord`), and converts
    whenever it can't be sure.
  - Bulk loading scans in the background, can be cancelled, and keeps the
    current list unless the scan finds files.
  - Added `tests/test_bulk_conversion.py`, with the first GUI tests, and stopped
    the CLI tests writing to the real app data folder.
- `5ab55cd` — The window opens wide enough to show every option, and the
  Publisher-only options moved beside the converter menu.

### v1.2.2 (pre-release)

- `99799a7` — The window's height is fitted to its content and the screen, and
  only the file list and log shrink when space is short (pull request #7).
  Before, the progress bar and log could be hidden at the opening size, and the
  Convert button too on a 768-pixel-high screen.

### v1.3.0

Both changes are from pull request #8.

- `b9e2719` — The "Manual file selection" and "Bulk folder conversion" sections
  became one **Files to convert** section. **Add folder** now covers bulk
  loading, and adds to the list instead of replacing it. "Keep subfolder
  structure" moved beside the output folder. "Load and convert now" and the
  separate bulk folder boxes were removed.
- `84e5ba6` — **Convert to PDF** leaves out files already marked Done, and asks
  before converting again if every file is done.

v1.3.0 was built as a pre-release and made a full release the same day, before
any recorded test with real Publisher. Its release notes say so.

### v1.4.0

- `3a5162b` — "Skip existing" converts a `.pub` again if it has changed since its PDF was
  made. The record of converted files now also stores the size and modified time
  of both files. The old PDF is replaced only if the app made it and it hasn't
  been touched since; otherwise the new one gets a numbered name (pull request
  #11).

Like v1.3.0, v1.4.0 was built as a pre-release and then made a full release
before any recorded test with real Publisher. Its release notes say so.

### Still to check on Windows with real Publisher

- The process tracking and the `Close` change.
- Reuse mode. Microsoft's reference says `Open` works only in a new Publisher
  instance, and that closing the active publication in the current instance
  causes an error, so it may not work as intended.
- The v1.3.0 window layout, which has only been measured, not looked at.

## Notable design decisions

A few choices recur throughout the history above and are worth calling out
for future contributors:

- **Late-bound COM, no generated type library.** Publisher is automated via
  `win32com.client.DispatchEx("Publisher.Application")` with hard-coded
  constants (see the `PB_*` constants near the top of `converter.py`) rather than
  `makepy`-generated bindings, so the app doesn't depend on a matching
  Publisher type library being registered on the target machine.
- **One Publisher process per file, by default.** `convert_one_file()`
  launches and quits a fresh `Publisher.Application` instance for every
  `.pub` file. This is slower but contains COM/document corruption to a
  single file instead of risking the rest of the batch. Reusing one
  instance (`PublisherSession`) is opt-in, and even then the instance is
  discarded after any failure, or if a document won't close.
- **Never write the target PDF directly.** Every engine exports to a
  temporary file beside the target and only an `os.replace()` of a
  complete, non-empty PDF touches the real path.
- **Conversion logic has no GUI dependencies.** `converter.py` imports
  neither tkinter nor (when absent) pywin32, so the CLI and the test suite
  use it directly, on any OS.
- **Worker thread + queue, not direct UI calls.** `ConversionWorker` runs on
  a background `threading.Thread` and only ever communicates with the GUI
  by pushing tuples onto a `queue.Queue`, drained on the Tk main loop via
  `after()`. This keeps all Tkinter widget access on the main thread.
- **Optional theming dependencies.** `ttkbootstrap`, `sv_ttk` and
  `tkinterdnd2` are imported defensively (`try`/`except ImportError`) so
  the app still runs with stock `ttk` styling (and no drag and drop) if
  they're missing. Because they're imported via `importlib`, they must be
  listed as hidden imports in the `.spec`.
