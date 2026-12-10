@echo off
setlocal
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"

rem Prefer venv python if present, otherwise fall back to python on PATH
if exist "env\Scripts\python.exe" (
    set "PYEXE=env\Scripts\python.exe"
) else (
    set "PYEXE=python"
)

"%PYEXE%" run_app.py

if errorlevel 1 (
    echo.
    echo [ERROR] Exited with an error. See the messages above for details.
    pause
)

endlocal
