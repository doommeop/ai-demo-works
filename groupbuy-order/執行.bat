@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

python --version >nul 2>&1
if errorlevel 1 goto nopython

python -c "import openpyxl, PIL" >nul 2>&1
if errorlevel 1 goto nolib

python parse_orders.py
echo.
echo Done. See the xlsx and the two png files in this folder.
goto end

:nopython
echo.
echo Python not found. Install Python 3.10+ and tick "Add to PATH".
goto end

:nolib
echo.
echo Missing packages. Run this once in this folder:
echo     pip install openpyxl pillow
goto end

:end
echo.
pause
