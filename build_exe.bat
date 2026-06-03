@echo off
setlocal

:: Ensure the script runs in the project directory (fixes issues if run as Administrator)
cd /d "%~dp0"

echo Installing build dependencies...
py -m pip install --upgrade pyinstaller

echo Building portable executable...
if not exist "C:\Dev" (
    echo Creating output folder C:\Dev...
    mkdir "C:\Dev"
)

:: Build into the default 'dist' folder on a single line to prevent hidden trailing-space errors
py -m pyinstaller --onefile --windowed --noconfirm --clean --name pub_to_pdf_convert --hidden-import=pythoncom --hidden-import=pywintypes --hidden-import=win32com --hidden-import=win32com.client main.py

if %ERRORLEVEL% neq 0 (
    echo Build failed.
    exit /b %ERRORLEVEL%
)

echo Copying executable to C:\Dev...
copy /Y "dist\pub_to_pdf_convert.exe" "C:\Dev\pub_to_pdf_convert.exe"

if not exist "C:\Dev\pub_to_pdf_convert.exe" (
    echo ERROR: The executable was built but could not be placed in C:\Dev.
    echo Please check if Windows Defender or your Antivirus quarantined the file.
    exit /b 1
)

echo Build complete.
echo Output executable: C:\Dev\pub_to_pdf_convert.exe
endlocal
