@echo off
cd /d "%~dp0"
echo Building PDFUnlocker.exe ...
".venv\Scripts\python.exe" scripts\generate_icon.py
".venv\Scripts\python.exe" -m PyInstaller --clean --noconfirm pdf_unlocker.spec
if %errorlevel% equ 0 (
    echo Build succeeded: %cd%\dist\PDFUnlocker.exe
) else (
    echo Build failed. Please check the errors above.
)
pause
