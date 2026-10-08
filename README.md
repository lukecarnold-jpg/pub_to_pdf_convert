# Publisher to PDF Converter

[![Tests](https://github.com/lukecarnold-jpg/pub_to_pdf_convert/actions/workflows/tests.yml/badge.svg)](https://github.com/lukecarnold-jpg/pub_to_pdf_convert/actions/workflows/tests.yml)

A Windows desktop tool that converts Microsoft Publisher `.pub` files into `.pdf` files using Publisher COM automation.

## Features

- Convert individual `.pub` files or entire folders.
- Include subfolders when adding folders or loading bulk source folders.
- Save PDFs beside each `.pub` file or in a chosen output folder.
- Preserve subfolder structure for bulk folder conversion.
- Sort the file list by clicking on the column headers.
- Overwrite existing PDFs or automatically create unique filenames. Each PDF is written to a temporary file first and only moved into place once it's complete, so a failed conversion never destroys an existing PDF or leaves a half-written one behind.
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
- Remembers your last-used settings (output folder, quality intent, print style, timeout, etc.) between launches.
- Keeps a persistent log file across sessions, in addition to the in-app log panel. Error tracebacks are always written to the log file to help with bug reports.
- Can be built as a standalone, portable Windows app (no Python installation required).

## Requirements

**To run the portable app:**
- Windows
- Microsoft Publisher installed

**To run from source or build the executable:**
- Python 3.11+ (tested with Python 3.14)
- `pywin32` package
- `ttkbootstrap>=1.6.1` (for modern Windows 11 UI theme)
- `sv-ttk` package (optional fallback theme)
- `tkinter` (included with standard Python installs on Windows)

## Installation

```powershell
cd path\to\pub_to_pdf_convert
python -m pip install pywin32 ttkbootstrap sv-ttk
```

## Usage

Run the GUI application with:

```powershell
python main.py
```

### Workflow

1. Add individual Publisher files with **Add .pub files**.
2. Or add a folder of files with **Add folder** and enable **Include subfolders**.
3. Choose where PDF files should be saved:
   - Beside each `.pub` file
   - In a single output folder
4. Optionally load a bulk source folder and output folder for batch conversion.
5. Select desired output options (quality, print style, PDF/A, etc.).
6. Check **Open folder when finished** if you want to automatically view the results.
7. Click **Convert to PDF** to start. You can Pause/Resume or Stop the conversion at any time.
8. Use the **🌓 Theme** button to cycle available themes (`darkly`, `flatly`, `litera`, `minty`, `solar`, `superhero`) when `ttkbootstrap` is active, or switch light/dark mode when `sv-ttk` is active.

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
- Microsoft Publisher must be installed on the target machine.
- The target machine does not need Python installed; the bundled executable includes the built-in Python environment.
- The build should be performed on the same platform/architecture as the target machine.
- **Note:** During the build process, PyInstaller creates a `warn-pub_to_pdf_convert.txt` file listing missing modules. This is normal behavior due to conditional cross-platform imports in Python's standard libraries and can be safely ignored.

### CI builds

`.github/workflows/build.yml` runs `build_exe.bat` on a Windows GitHub Actions runner on every push to `main` (and on demand via **Run workflow**), smoke-tests that the resulting EXE launches without crashing, and uploads it as a downloadable build artifact from the workflow run. It can't exercise actual Publisher-to-PDF conversion, since Microsoft Publisher isn't available on hosted runners — that still needs to be verified manually on a Windows machine with Publisher installed.

## Notes

- The app uses late-bound COM automation through `pywin32`, so Publisher must be installed and accessible on the system.
- Bulk mode can preserve the original folder hierarchy inside the chosen output folder.
- If overwriting is disabled, duplicate output filenames are made unique automatically.
- Settings and the persistent log file are stored per-user under `%LOCALAPPDATA%\pub_to_pdf_convert\` (`settings.json` and `log.txt`, rotated to `log.txt.old` once it exceeds 2 MB).

## Files

- `main.py` — main application script and GUI implementation.
- `tests/test_conversion_logic.py` — unit tests for the conversion logic and worker, runnable on any OS without Publisher installed (`python -m unittest discover -s tests`).
- `.github/workflows/tests.yml` — CI workflow that runs the test suite on every push and pull request.
- `DEV_HISTORY.md` — a chronological record of the project's development history.
