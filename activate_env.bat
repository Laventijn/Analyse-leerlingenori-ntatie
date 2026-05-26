@echo off
setlocal

cd /d "%~dp0"

if not exist ".venv\Scripts\activate.bat" (
    echo FOUT: virtuele omgeving niet gevonden.
    echo Voer eerst install.ps1 uit om .venv aan te maken.
    echo.
    pause
    exit /b 1
)

endlocal
call ".venv\Scripts\activate.bat"

echo.
echo Virtuele omgeving geactiveerd.
echo Projectmap: %cd%
echo.

cmd /k
