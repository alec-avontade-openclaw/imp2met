@echo off
REM ============================================================
REM  IMP2MET — Imperial→Metric Converter Installer (Windows)
REM  Run once: Double-click install.bat
REM  Then run: Double-click start.bat (opens web app)
REM ============================================================

echo.
echo   IMP2MET - Imperial to Metric Converter
echo   ======================================
echo   One-time setup. Takes ~30 seconds.
echo.

REM Check Python
python --version >nul 2>&1
if %errorlevel% equ 0 (
    for /f "tokens=2 delims= " %%v in ('python --version 2^>^&1') do echo   [OK] Python %%v found
) else (
    echo   [FAIL] Python 3.8+ is required.
    echo   Download from: https://python.org
    echo   IMPORTANT: Check "Add Python to PATH" during install.
    pause
    exit /b 1
)

echo.
echo   Installing dependencies...
python -m pip install flask openpyxl python-docx pandas --quiet

if %errorlevel% equ 0 (
    echo   [OK] Packages installed
) else (
    echo   [WARN] Auto-install failed. Run manually:
    echo          pip install flask openpyxl python-docx pandas
)

echo.
echo   Checking PDF support (optional)...
where pdftotext >nul 2>&1
if %errorlevel% equ 0 (
    echo   [OK] PDF support ready
) else (
    echo   [INFO] PDF support needs 'pdftotext'
    echo   Download: https://github.com/oschwartz10612/poppler-windows/releases
)

echo.
echo   ========================================
echo   Setup complete!
echo.
echo   To start the app:
echo.
echo     Double-click start.bat
echo.
echo   Your browser will open. Drop any file
echo   to convert imperial - metric instantly.
echo.
echo   Or use the command line:
echo     python imp2met.py filename.xlsx
echo.
echo   Full guide: QUICKSTART.md
echo   ========================================
pause
