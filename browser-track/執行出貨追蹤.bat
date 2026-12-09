@echo off
setlocal
chcp 65001 >nul
title Shipment Tracker - Beida Digital Studio
cd /d "%~dp0"
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"

echo ============================================================
echo   Shipment Tracker - Demo by Beida Digital Studio
echo ============================================================
echo.

set "VENV=%USERPROFILE%\omb-shipment-tool\venv"

if not exist "%VENV%\Scripts\python.exe" (
    echo [First run] Creating Python environment, about 1-3 minutes...
    py -3 -m venv "%VENV%" 2>nul
    if not exist "%VENV%\Scripts\python.exe" (
        python -m venv "%VENV%"
    )
    if not exist "%VENV%\Scripts\python.exe" (
        echo.
        echo Failed to create the Python environment.
        echo Please install Python 3.10 or newer from https://www.python.org/downloads/
        echo Remember to check "Add python.exe to PATH" during installation.
        echo.
        pause
        exit /b 1
    )
    echo Installing required packages...
    "%VENV%\Scripts\python.exe" -m pip install --upgrade pip
    "%VENV%\Scripts\python.exe" -m pip install playwright openpyxl
)

if not exist "%VENV%\Scripts\python.exe" (
    echo Python environment not found. Please unzip the whole folder again.
    pause
    exit /b 1
)

echo.
echo Querying carrier websites. Please keep this window open...
echo.
"%VENV%\Scripts\python.exe" shipment_tracker.py

echo.
echo ============================================================
echo   Done. The Excel file is in the "產出" folder.
echo ============================================================
pause
