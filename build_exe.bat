@echo off
setlocal

:: Ensure the script runs in the project directory (fixes issues if run as Administrator)
cd /d "%~dp0"

echo Installing build dependencies...
:: Using 'python' instead of 'py' ensures compatibility with virtual environments and portable Python distributions
python -m pip install --upgrade pyinstaller

echo Building portable executable...

set "OUTPUT_DIR=%~dp0Release"
if not exist "%OUTPUT_DIR%" (
    echo Creating Release folder...
    mkdir "%OUTPUT_DIR%"
)

:: Build into the default 'dist' folder on a single line to prevent hidden trailing-space errors
python -m pyinstaller --onefile --windowed --noconfirm --clean --name pub_to_pdf_convert --hidden-import=pythoncom --hidden-import=pywintypes --hidden-import=win32com --hidden-import=win32com.client main.py

if %ERRORLEVEL% neq 0 (
    echo Build failed.
    exit /b %ERRORLEVEL%
)

echo Copying executable to Release folder...
copy /Y "dist\pub_to_pdf_convert.exe" "%OUTPUT_DIR%\pub_to_pdf_convert.exe"

if not exist "%OUTPUT_DIR%\pub_to_pdf_convert.exe" (
    echo ERROR: The executable was built but could not be placed in the Release folder.
    echo Please check if Windows Defender or your Antivirus quarantined the file.
    exit /b 1
)

echo Build complete.
echo Output executable is ready at: %OUTPUT_DIR%\pub_to_pdf_convert.exe
endlocal
