@echo off
title Excel Agent — Setup
color 0A
echo.
echo ============================================
echo    Excel Agent — First Time Setup
echo ============================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not installed!
    echo.
    echo Please install Python from: https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during install.
    echo.
    pause
    exit /b
)

echo [1/3] Python found. Installing required libraries...
echo.
pip install pandas openpyxl xlrd --quiet --upgrade

if errorlevel 1 (
    echo.
    echo [ERROR] Failed to install libraries. Check your internet connection.
    pause
    exit /b
)

echo.
echo [2/3] Libraries installed successfully.
echo.
echo [3/3] Creating desktop shortcut...

:: Create shortcut on desktop
set SCRIPT_DIR=%~dp0
set DESKTOP=%USERPROFILE%\Desktop
set SHORTCUT=%DESKTOP%\Excel Agent.bat

echo @echo off > "%SHORTCUT%"
echo cd /d "%SCRIPT_DIR%" >> "%SHORTCUT%"
echo python excel_agent.py >> "%SHORTCUT%"

echo.
echo ============================================
echo    Setup Complete!
echo ============================================
echo.
echo A shortcut "Excel Agent" has been created on your Desktop.
echo Double-click it anytime to launch the app.
echo.
echo Launching the app now...
echo.
timeout /t 2 >nul
python "%SCRIPT_DIR%excel_agent.py"
