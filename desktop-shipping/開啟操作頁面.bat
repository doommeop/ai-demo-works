@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8

echo ==================================================
echo  Coffee Shipping Helper - Web UI
echo  Demo work (c) Beida Digital Studio
echo ==================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] First run: creating Python environment...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Python not found. Please install Python 3.10+ first.
        goto :end
    )
    echo       Installing required packages...
    ".venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
    ".venv\Scripts\python.exe" -m pip install --quiet -r requirements.txt
) else (
    echo [1/2] Python environment ready.
)

echo [2/2] Starting local page at http://127.0.0.1:8765/
echo       (Close this window or press Ctrl+C to stop)
echo.
".venv\Scripts\python.exe" app.py
set CODE=%errorlevel%
echo.
echo Server stopped. Exit code: %CODE%

:end
if "%~1"=="" pause
endlocal
