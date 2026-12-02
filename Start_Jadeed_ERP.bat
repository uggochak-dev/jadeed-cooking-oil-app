@echo off
title Jadeed Cooking Oil ERP - Setup & Launcher (Windows 10)
echo ============================================================
echo   JADEED COOKING OIL - ACCOUNTS & INVENTORY SOFTWARE
echo ============================================================
echo.
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed on this Windows 10 PC!
    echo Please download Python 3.11+ from https://www.python.org/downloads/
    echo IMPORTANT: Check "Add Python to PATH" during installation.
    pause
    exit /b
)
echo [1/2] Checking chart library (matplotlib)...
pip install matplotlib --quiet
echo [2/2] Launching Jadeed Cooking Oil ERP Software...
start "" pythonw "%~dp0Jadeed_Oil_ERP.py"
exit
