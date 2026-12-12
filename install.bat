@echo off
chcp 65001 >nul
title Install Requirements - X to PDF & Word

echo [1/3] Checking Python installation...
set "PY_CMD="
where py >nul 2>&1 && set "PY_CMD=py"
if not defined PY_CMD (
    where python >nul 2>&1 && set "PY_CMD=python"
)

if not defined PY_CMD (
    echo Python not found. Installing Python 3.12 via winget...
    winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
    if errorlevel 1 (
        echo Failed to install Python automatically. Please install Python from https://www.python.org/downloads/
        pause
        exit /b 1
    )
    set "PATH=%LOCALAPPDATA%\Programs\Python\Python312;%LOCALAPPDATA%\Programs\Python\Python312\Scripts;%PATH%"
    set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
)

echo [2/3] Installing Python libraries...
%PY_CMD% -m pip install --upgrade pip
%PY_CMD% -m pip install -r requirements.txt

echo [3/3] Installing Chromium engine for PDF rendering...
%PY_CMD% -m playwright install chromium

echo.
echo Installation completed successfully! You can now run run.bat.
pause