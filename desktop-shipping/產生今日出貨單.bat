@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8

echo ==================================================
echo  Coffee Shop Shipping Helper  ^|  示範作品 · 北大數位工作室
echo ==================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/3] First run: creating Python environment...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Python not found. Please install Python 3.10+ first.
        goto :end
    )
    echo       Installing required packages...
    ".venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
    ".venv\Scripts\python.exe" -m pip install --quiet -r requirements.txt
    if not exist "orders\官網訂單.csv" (
        echo [2/3] No demo orders found, generating sample data...
        ".venv\Scripts\python.exe" 產生示範資料.py
    )
) else (
    echo [2/3] Python environment ready.
)

echo [3/3] Reading orders and building today's sheets...
echo.
".venv\Scripts\python.exe" shipping_helper.py
set CODE=%errorlevel%
echo.

if "%CODE%"=="0" (
    echo [DONE] Check the output folder for today's Excel and PDF.
) else (
    echo [WARN] Something went wrong. See the messages above.
)

:end
rem Double-click: keep the window open. Called with an argument: exit immediately.
if "%~1"=="" pause
endlocal
