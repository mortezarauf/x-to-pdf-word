@echo off
chcp 65001 >nul
title X to PDF & Word
cd /d "%~dp0"

set "PY_CMD="
where py >nul 2>&1 && set "PY_CMD=py"
if not defined PY_CMD (
    where python >nul 2>&1 && set "PY_CMD=python"
)
if not defined PY_CMD (
    if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
        set "PY_CMD=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    )
)

if not defined PY_CMD (
    echo Python not found! Please run install.bat first.
    pause
    exit /b 1
)

echo Starting X to PDF & Word...
start /b cmd /c "timeout /t 3 /nobreak >nul && start http://localhost:8501"
%PY_CMD% -m streamlit run app.py --server.port 8501 --server.headless true
pause