@echo off
REM ============================================================
REM  IMP2MET — One-Click Launcher (Windows)
REM ============================================================
REM  Opens the web app in your browser.
REM  First run: install.bat (one-time setup)
REM  Then:      Double-click start.bat
REM
REM  If you prefer the command line:
REM    python imp2met.py yourfile.xlsx
REM ============================================================

cd /d "%~dp0"

echo.
echo   IMP2MET - Imperial to Metric Converter
echo   ======================================
echo.
echo   Starting web interface...
echo.

REM Find a free port
set PORT=8090
:CHECK_PORT
netstat -an | find ":%PORT% " >nul
if %errorlevel% equ 0 (
    set /a PORT=%PORT%+1
    goto CHECK_PORT
)

start http://localhost:%PORT%

echo.
echo   App is starting...
echo   Your browser should open shortly to:
echo.
echo      http://localhost:%PORT%
echo.
echo   If it doesn't open, paste that address into your browser.
echo   Press Ctrl+C or close this window to stop.
echo.

python webapp\app.py
pause
