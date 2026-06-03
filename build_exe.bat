@echo off
setlocal

echo Installing build dependencies...
py -m pip install --upgrade pyinstaller

echo Building portable executable...
if not exist "C:\Dev" (
    echo Creating output folder C:\Dev...
    mkdir "C:\Dev"
)
py -m pyinstaller --onefile --windowed --noconfirm --clean \
    --name pub_to_pdf_convert \
    --distpath C:\Dev \
    --hidden-import=pythoncom \
    --hidden-import=pywintypes \
    --hidden-import=win32com \
    --hidden-import=win32com.client \
    main.py

if %ERRORLEVEL% neq 0 (
    echo Build failed.
    exit /b %ERRORLEVEL%
)

echo Build complete.
echo Output executable: C:\Dev\pub_to_pdf_convert.exe
endlocal
