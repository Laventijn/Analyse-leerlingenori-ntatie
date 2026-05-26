@echo off
setlocal

cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo FOUT: virtuele omgeving niet gevonden.
    echo Voer eerst install.ps1 uit om .venv aan te maken.
    echo.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" -u "analyse_orientering.py"

echo.
pause
