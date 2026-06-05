@echo off
setlocal

cd /d "%~dp0"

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
    pause
    exit /b 1
)

echo Activating virtual environment...
call .venv\Scripts\activate.bat

echo Updating pip...
python -m pip install --upgrade pip

echo Installing build dependencies...
python -m pip install --upgrade pyinstaller pywin32 sv-ttk

echo.
echo Testing imports...
python -c "import tkinter; import pythoncom; import pywintypes; import win32com.client; print('Imports OK')"
if errorlevel 1 (
    echo Import test failed.
    pause
    exit /b 1
)

echo.
set "ICON_ARGS="
if exist "icon.ico" (
    set "ICON_ARGS=--icon icon.ico --add-data icon.ico;."
)

echo Building portable single-file EXE...
python -m PyInstaller --noconfirm --clean --windowed --onefile --name pub_to_pdf_convert %ICON_ARGS% --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32com.client --hidden-import win32com.client.dynamic --collect-submodules win32com --collect-data sv_ttk main.py

if errorlevel 1 (
    echo.
    echo ERROR: PyInstaller build failed.
    pause
    exit /b 1
)

if not exist "Release" (
    mkdir "Release"
)
copy /Y "dist\pub_to_pdf_convert.exe" "Release\pub_to_pdf_convert.exe"

if not exist "Release\pub_to_pdf_convert.exe" (
    echo.
    echo ERROR: The executable could not be placed in the Release folder. Check your Antivirus.
    pause
    exit /b 1
)

echo.
echo Build complete.
echo Your portable app is here:
echo Release\pub_to_pdf_convert.exe
echo.
pause