@echo off
setlocal

cd /d "%~dp0"

echo Creating virtual environment...
if not exist .venv (
    python -m venv .venv
)

echo Activating virtual environment...
call .venv\Scripts\activate.bat

echo Updating pip...
python -m pip install --upgrade pip

echo Installing build dependencies...
python -m pip install --upgrade pyinstaller pywin32

echo.
echo Testing imports...
python -c "import tkinter; import pythoncom; import pywintypes; import win32com.client; print('Imports OK')"
if errorlevel 1 (
    echo Import test failed.
    pause
    exit /b 1
)

echo.
echo Building portable folder EXE...
python -m PyInstaller --noconfirm --clean --windowed --onedir --name PublisherToPDF --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32com.client --hidden-import win32com.client.dynamic --collect-submodules win32com pub_to_pdf_gui.py

echo.
echo Build complete.
echo Your portable app is here:
echo dist\PublisherToPDF\PublisherToPDF.exe
echo.
echo Copy or zip the whole dist\PublisherToPDF folder.
echo.
pause