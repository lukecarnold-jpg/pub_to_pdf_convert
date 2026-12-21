# Publisher to PDF Converter

[![Tests](https://github.com/lukecarnold-jpg/pub_to_pdf_convert/actions/workflows/tests.yml/badge.svg)](https://github.com/lukecarnold-jpg/pub_to_pdf_convert/actions/workflows/tests.yml)

A desktop and command-line tool that converts Microsoft Publisher `.pub` files into `.pdf` files — one at a time or whole archives at once.

Microsoft ended support for Publisher in October 2026, so `.pub` files are becoming hard to open. This tool converts them to PDF while you still can: with Microsoft Publisher itself for the most faithful results, or with free LibreOffice on machines that no longer have Publisher.

### Conversion engines

| Engine | Needs | Fidelity | Notes |
|---|---|---|---|
| **Microsoft Publisher** | Windows + Publisher | Exact — Publisher's own PDF export | Supports every option. |
| **LibreOffice** | [LibreOffice](https://www.libreoffice.org/) (free; Windows, macOS, Linux) | Good for most documents; complex layouts may differ | Ignores quality intent, print style and the document-properties setting. |

The default, **Automatic**, uses Publisher when it's installed and LibreOffice otherwise. If LibreOffice is installed somewhere unusual, set the `PUB2PDF_SOFFICE` environment variable to the path of its `soffice` program.

## Features

- Convert individual `.pub` files or entire folders.
- Include subfolders when adding folders.
- Save PDFs beside each `.pub` file or in a chosen output folder.
- Keep each added folder's subfolder structure in the output folder.
- Sort the file list by clicking on the column headers.
- Overwrite existing PDFs, automatically create unique filenames, or skip files whose PDF is already there and up to date (`--skip-existing`, or the **Skip files with an up-to-date PDF** option). The app remembers which `.pub` each PDF came from, so files that share a name are never mistaken for one another; if it can't tell, it converts the file again under a new name.
- With the skip option on, a `.pub` that has changed since is converted again and its old PDF is replaced. If that PDF may have been edited, or wasn't recorded by this app, it is kept and the new one gets a numbered name.
- Choose PDF quality intent and Publisher print style.
- Optionally generate PDF/A-compliant output.
- Optionally show the Publisher window during conversion.
- Per-file conversion timeout: if a file gets stuck (e.g. Publisher is blocked on a dialog), it is automatically force-closed and marked failed so the rest of the batch keeps going instead of freezing.
- Track conversion progress with a detailed progress bar, percentage, elapsed time, and ETA.
- Pause and resume batch conversions at any time. **Stop** abandons the current file immediately instead of waiting for it to finish, and closing the window mid-batch offers to stop and close.
- Optionally open the output folder automatically when the conversion finishes.
- Helpful tooltips on UI options for better usability.
- Modern Windows 11 Fluent Design theme support via `ttkbootstrap` (with graceful fallback to `sv-ttk`). Includes Unicode icon buttons, improved typography, and runtime theme switching.
- Manage the queue easily with **Remove selected** and **Clear list** options.
- **Retry failed** re-runs conversion only for files that failed or timed out in the last batch.
- **Reuse Publisher between files** keeps one Publisher running for the whole batch instead of starting it per file — much faster for large batches. Publisher is restarted automatically after any failure and every 25 files.
- Drag and drop `.pub` files or folders onto the file list, or onto the EXE itself.
- The **PDF** column shows where each file was saved (or why it failed); double-click a converted file to open its PDF.
- **Save report** exports a CSV of every file's status, PDF path and error.
- A [command-line mode](#command-line) for scripts, scheduled tasks and large archive runs.
- Remembers your last-used settings (output folder, quality intent, print style, timeout, etc.) between launches.
- Keeps a persistent log file across sessions, in addition to the in-app log panel. Error tracebacks are always written to the log file to help with bug reports.
- Can be built as a standalone, portable Windows app (no Python installation required).

## Requirements

**To run the portable app:**
- Windows
- Microsoft Publisher **or** LibreOffice installed

**To run from source or build the executable:**
- Python 3.11+ (tested with Python 3.14)
- `pywin32` package (Windows, for the Publisher engine; from source, the LibreOffice engine also runs on macOS and Linux)
- `ttkbootstrap>=1.6.1` (for modern Windows 11 UI theme)
- `sv-ttk` package (optional fallback theme)
- `tkinterdnd2` (optional, for drag and drop)
- `tkinter` (included with standard Python installs on Windows)

## Installation

```powershell
cd path\to\pub_to_pdf_convert
python -m pip install pywin32 ttkbootstrap sv-ttk tkinterdnd2
```

## Usage

Run the GUI application with:

```powershell
python main.py
```

### Workflow

1. Add files with **Add .pub files**, or whole folders with **Add folder**. **Include subfolders** searches inside them too. Folders are scanned in the background, and **Cancel scan** stops a scan.
2. Choose where PDF files should be saved:
   - Beside each `.pub` file
   - In an output folder. **Keep subfolder structure** recreates the subfolders of each folder you added; turn it off to put every PDF directly in the output folder.
3. Select desired output options (converter, quality, print style, PDF/A, etc.).
4. Check **Open folder when finished** if you want to automatically view the results.
5. Click **Convert to PDF** to start. Files already marked **Done** are left out, so you can add more and click it again. If every file is done, the app offers to convert them all again, for example with different options. You can Pause/Resume or Stop the conversion at any time.
6. Use the **🌓 Theme** button to cycle available themes (`darkly`, `flatly`, `litera`, `minty`, `solar`, `superhero`) when `ttkbootstrap` is active, or switch light/dark mode when `sv-ttk` is active.

### Command line

The same converter runs without the window, using the `convert` command:

```powershell
pub_to_pdf_convert.exe convert C:\Archive\Publisher -r -o C:\Archive\PDF --reuse-publisher --report C:\Archive\report.csv
```

(From source, use `python main.py convert ...`.)

- Inputs can be any mix of `.pub` files and folders. `-r` includes subfolders.
- With `-o`/`--output`, PDFs go to that folder, recreating the input folders' subfolder structure (`--flat` puts them all at the top level). Without it, each PDF is saved beside its `.pub`.
- `--engine {auto,publisher,libreoffice}` picks the converter (default `auto`).
- Other options mirror the app: `--overwrite`, `--skip-existing`, `--intent {printing,commercial,standard,minimum}`, `--print-style` (e.g. `booklet-side-fold`), `--pdfa`, `--no-document-properties`, `--timeout SECONDS`, `--reuse-publisher`, `--show-publisher`, `-q`/`--quiet`. Run `convert --help` for the full list.
- `--report FILE.csv` writes each file's status, PDF path and error as each file finishes, so a stopped run still leaves a report.
- Exit code: `0` every file converted or skipped; `1` some files failed, an input could not be read (for example a mistyped folder), or the report could not be written; `2` usage error (e.g. no `.pub` files found, or the report can't be created); `130` stopped with Ctrl+C.

The EXE is a windowed app, so an interactive Command Prompt or PowerShell returns to the prompt immediately while output keeps printing. Batch files and Task Scheduler wait for it to finish. To wait interactively and get the exit code, use `start /wait pub_to_pdf_convert.exe convert ...` (Command Prompt) or `Start-Process -Wait` (PowerShell).

### Theme troubleshooting

- The app works without either theme package; it then uses standard Tk styling.
- If the modern theme doesn't appear, check that `ttkbootstrap` is installed (`py -m pip show ttkbootstrap`) and restart the app. If it fails to install, run `py -m pip install --upgrade pip setuptools` and try again.

## Building the Portable App (EXE)

A standalone, portable Windows executable can be created using `pyinstaller`. This bundles the Python environment and all dependencies into a single `.exe` file.

> **Tip:** If you place an `icon.ico` file in the source directory before building, it will automatically be used for the executable file and the application window.

1. Install build dependencies:

```powershell
py -m pip install -r requirements.txt
```

2. Build the executable:

```powershell
build_exe.bat
```

All PyInstaller options (bundled data, hidden imports, icon, UPX off) live in `pub_to_pdf_convert.spec`; `build_exe.bat` and CI both build from it, so change build settings there.

3. After the build finishes, the executable will be available at:

```powershell
path\to\pub_to_pdf_convert\Release\pub_to_pdf_convert.exe
```

The build script automatically creates the output directory if it does not exist.

You can override the output directory with either:

```powershell
set PUB2PDF_DIST=C:\Dev
build_exe.bat
```

or:

```powershell
build_exe.bat C:\Dev
```

> The generated `.exe` remains in the selected output directory after the build completes, so you can copy it to removable storage or a USB drive.

### Notes for the EXE

- The exe must be run on Windows.
- Microsoft Publisher or LibreOffice must be installed on the target machine.
- The target machine does not need Python installed; the bundled executable includes the built-in Python environment.
- The build should be performed on the same platform/architecture as the target machine.
- **Note:** During the build process, PyInstaller creates a `warn-pub_to_pdf_convert.txt` file listing missing modules. This is normal behavior due to conditional cross-platform imports in Python's standard libraries and can be safely ignored.

### CI builds

`.github/workflows/build.yml` runs `build_exe.bat` on a Windows GitHub Actions runner on every push to `main` (and on demand via **Run workflow**), smoke-tests that the resulting EXE launches without crashing, and uploads it as a downloadable build artifact from the workflow run.

To publish a release, push a version tag:

```powershell
git tag v1.2.0
git push origin v1.2.0
```

The workflow stamps the tag's version into the build (so the window title matches) and attaches the EXE to a GitHub Release with auto-generated notes. It can't exercise actual Publisher-to-PDF conversion, since Microsoft Publisher isn't available on hosted runners — that still needs to be verified manually on a Windows machine with Publisher installed.

## Notes

- The Publisher engine uses late-bound COM automation through `pywin32`. The LibreOffice engine runs `soffice --headless --convert-to pdf` with its own dedicated LibreOffice profile, so it works even while you have LibreOffice open.
- Files added one at a time have no folder structure to keep, so their PDFs go directly in the output folder.
- If overwriting is disabled, duplicate output filenames are made unique automatically.
- Settings and the persistent log file are stored per-user under `%LOCALAPPDATA%\pub_to_pdf_convert\` (`settings.json` and `log.txt`, rotated to `log.txt.old` once it exceeds 2 MB). `converted.sqlite3`, in the same folder, records which `.pub` each PDF came from and when both were last changed; deleting it is safe.

## Files

- `main.py` — entry point.
- `converter.py` — conversion logic: Publisher COM automation, output paths, safe export, timeout/cancel handling, and the batch worker. No GUI dependencies.
- `gui.py` — the Tkinter desktop interface.
- `cli.py` — the `convert` command-line interface.
- `app_settings.py` — per-user app data location and validation of remembered settings.
- `version.py` — the app version (set from the tag on release builds).
- `pub_to_pdf_convert.spec` — PyInstaller build configuration.
- `tests/` — unit tests for the conversion logic, worker and settings, runnable on any OS without Publisher or tkinter (`python -m unittest discover -s tests`).
- `.github/workflows/tests.yml` — CI workflow that runs the test suite on every push and pull request.
- `STRUCTURE.md` — how the code is organized and how a conversion flows through it.
- `DEV_HISTORY.md` — a chronological record of the project's development history.

## License

Released under the [MIT License](LICENSE).
