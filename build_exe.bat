@echo off
setlocal

REM Usage: build_exe.bat [output folder]
REM The output folder defaults to %PUB2PDF_DIST%, then to .\Release.

REM Resolve the output folder before changing directory, so a relative
REM path is taken relative to where the script was run from.
set "DIST_DIR="
if not "%~1"=="" set "DIST_DIR=%~f1"
if not defined DIST_DIR set "DIST_DIR=%PUB2PDF_DIST%"

set "SCRIPT_NAME=%~nx0"
cd /d "%~dp0"
if not defined DIST_DIR set "DIST_DIR=%CD%\Release"

set "VENV_PY=.venv\Scripts\python.exe"

if not exist "%VENV_PY%" (
    if exist .venv (
        echo ERROR: .venv exists but has no Python in it - it may be broken.
        echo Delete the .venv folder and run this script again.
        goto :fail
    )
    echo Creating virtual environment...
    python -m venv .venv 2>nul
    if errorlevel 1 (
        echo 'python' not found in PATH. Falling back to Windows 'py' launcher...
        py -3 -m venv .venv
    )
)

if not exist "%VENV_PY%" (
    echo ERROR: Could not create virtual environment. Please ensure Python 3.11+ is installed.
    goto :fail
)

"%VENV_PY%" -c "import sys; sys.exit(sys.version_info < (3, 11))"
if errorlevel 1 (
    echo ERROR: Python 3.11 or newer is required. The virtual environment uses:
    "%VENV_PY%" --version
    echo Delete the .venv folder and run this script with a newer Python on PATH.
    goto :fail
)

echo Updating pip...
"%VENV_PY%" -m pip install --upgrade --disable-pip-version-check pip
if errorlevel 1 (
    echo ERROR: Could not update pip.
    goto :fail
)

echo Installing build dependencies...
"%VENV_PY%" -m pip install --upgrade --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
    echo ERROR: Could not install the packages in requirements.txt.
    goto :fail
)

echo.
echo Testing imports...
REM gui.py loads the theme and drag-and-drop packages optionally, so a
REM missing one would not stop the build - it would just silently degrade
REM the EXE. Check them all here.
"%VENV_PY%" -c "import tkinter, pythoncom, pywintypes, win32com.client, ttkbootstrap, sv_ttk, tkinterdnd2; print('Imports OK')"
if errorlevel 1 (
    echo ERROR: Import test failed.
    goto :fail
)

echo.
echo Running tests...
"%VENV_PY%" -m unittest discover -s tests
if errorlevel 1 (
    echo ERROR: Tests failed.
    goto :fail
)

echo.
echo Building portable single-file EXE...
if not exist "%DIST_DIR%" mkdir "%DIST_DIR%"
REM All build options live in pub_to_pdf_convert.spec.
"%VENV_PY%" -m PyInstaller --noconfirm --clean --distpath "%DIST_DIR%" pub_to_pdf_convert.spec
if errorlevel 1 (
    echo.
    echo ERROR: PyInstaller build failed.
    goto :fail
)

if not exist "%DIST_DIR%\pub_to_pdf_convert.exe" (
    echo.
    echo ERROR: PyInstaller finished but the EXE was not found in "%DIST_DIR%".
    goto :fail
)

echo.
echo Build complete.
echo Your portable app is here:
echo %DIST_DIR%\pub_to_pdf_convert.exe
echo.
call :pause_if_double_clicked
exit /b 0

:fail
call :pause_if_double_clicked
exit /b 1

REM When the script is double-clicked in Explorer, keep the window open so
REM the result can be read. Skipped in CI and when run from a terminal.
:pause_if_double_clicked
if defined CI exit /b 0
echo %CMDCMDLINE% | find /i "%SCRIPT_NAME%" >nul && pause
exit /b 0
