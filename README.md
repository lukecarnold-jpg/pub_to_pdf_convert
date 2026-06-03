# Publisher to PDF Converter

A Windows desktop tool that converts Microsoft Publisher `.pub` files into `.pdf` files using Publisher COM automation.

## Features

- Convert individual `.pub` files or entire folders.
- Include subfolders when adding folders or loading bulk source folders.
- Save PDFs beside each `.pub` file or in a chosen output folder.
- Preserve subfolder structure for bulk folder conversion.
- Overwrite existing PDFs or automatically create unique filenames.
- Choose PDF quality intent and Publisher print style.
- Optionally generate PDF/A-compliant output.
- Optionally show the Publisher window during conversion.
- Can be built as a standalone, portable Windows app (no Python installation required).

## Requirements

**To run the portable app:**
- Windows
- Microsoft Publisher installed

**To run from source or build the executable:**
- Python 3.11+ (tested with Python 3.14)
- `pywin32` package
- `tkinter` (included with standard Python installs on Windows)

## Installation

```powershell
cd C:\Users\lukec\PycharmProjects\Pub_to_pdf\pub_to_pdf_convert
py -m pip install pywin32
```

## Usage

Run the GUI application with:

```powershell
py main.py
```

### Workflow

1. Add individual Publisher files with **Add .pub files**.
2. Or add a folder of files with **Add folder** and enable **Include subfolders**.
3. Choose where PDF files should be saved:
   - Beside each `.pub` file
   - In a single output folder
4. Optionally load a bulk source folder and output folder for batch conversion.
5. Click **Convert to PDF** to start.

## Building the Portable App (EXE)

A standalone, portable Windows executable can be created using `pyinstaller`. This bundles the Python environment and all dependencies into a single `.exe` file.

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
C:\Dev\pub_to_pdf_convert.exe
```

The build script will also create `C:\Dev` if it does not already exist.

> The generated `.exe` remains in `C:\Dev` after the build completes, so you can copy it to removable storage or a USB drive.

### Notes for the EXE

- The exe must be run on Windows.
- Microsoft Publisher must be installed on the target machine.
- The target machine does not need Python installed; the bundled executable includes the built-in Python environment.
- The build should be performed on the same platform/architecture as the target machine.

## Notes

- The app uses late-bound COM automation through `pywin32`, so Publisher must be installed and accessible on the system.
- Bulk mode can preserve the original folder hierarchy inside the chosen output folder.
- If overwriting is disabled, duplicate output filenames are made unique automatically.

## File

- `main.py` — main application script and GUI implementation.
