@echo off
setlocal

cd /d "%~dp0"

set "DIST_DIR=%~1"
if "%DIST_DIR%"=="" set "DIST_DIR=%PUB2PDF_DIST%"
if "%DIST_DIR%"=="" set "DIST_DIR=%CD%\Release"

echo Creating virtual environment...
if not exist .venv (
    python -m venv .venv 2>nul
    if errorlevel 1 (
        echo 'python' not found in PATH. Falling back to Windows 'py' launcher...
        py -3 -m venv .venv
    )
)

if not exist .venv (
    echo ERROR: Could not create virtual environment. Please ensure Python is installed.
    exit /b 1
)

echo Activating virtual environment...
call .venv\Scripts\activate.bat

echo Updating pip...
python -m pip install --upgrade pip

echo Installing build dependencies...
python -m pip install --upgrade -r requirements.txt

echo.
echo Testing imports...
python -c "import tkinter; import pythoncom; import pywintypes; import win32com.client; print('Imports OK')"
if errorlevel 1 (
    echo Import test failed.
    exit /b 1
)

echo.
echo Building portable single-file EXE...
if not exist "%DIST_DIR%" (
    mkdir "%DIST_DIR%"
)
REM All build options live in pub_to_pdf_convert.spec.
python -m PyInstaller --noconfirm --clean --distpath "%DIST_DIR%" pub_to_pdf_convert.spec

if errorlevel 1 (
    echo.
    echo ERROR: PyInstaller build failed.
    exit /b 1
)

echo.
echo Build complete.
echo Your portable app is here:
echo %DIST_DIR%\pub_to_pdf_convert.exe
echo.