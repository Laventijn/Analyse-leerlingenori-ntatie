# ============================================================
#  install.ps1 — Opzet analyse-omgeving oriënteringsonderzoek
#  Gebruik: rechtsklik → "Run with PowerShell"
#           of in VS Code terminal: .\install.ps1
# ============================================================

$ErrorActionPreference = "Stop"
$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$VenvDir    = Join-Path $ProjectDir ".venv"

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Installatie analyse-omgeving" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# ── 1. Python controleren ────────────────────────────────────
Write-Host "1. Python controleren..." -ForegroundColor Yellow

$PythonCmd = $null
foreach ($cmd in @("python", "python3", "py")) {
    try {
        $version = & $cmd --version 2>&1
        if ($version -match "Python 3\.") {
            $PythonCmd = $cmd
            Write-Host "   OK  $version gevonden via '$cmd'" -ForegroundColor Green
            break
        }
    } catch { }
}

if (-not $PythonCmd) {
    Write-Host ""
    Write-Host "   FOUT: Python 3 niet gevonden op dit systeem." -ForegroundColor Red
    Write-Host "   Installeer Python via https://www.python.org/downloads/" -ForegroundColor Red
    Write-Host "   Zorg dat je 'Add Python to PATH' aanvinkt tijdens installatie." -ForegroundColor Red
    Write-Host ""
    Read-Host "Druk Enter om te sluiten"
    exit 1
}

# ── 2. Venv aanmaken of hergebruiken ─────────────────────────
Write-Host ""
Write-Host "2. Virtuele omgeving (.venv)..." -ForegroundColor Yellow

if (Test-Path $VenvDir) {
    Write-Host "   OK  .venv bestaat al — wordt hergebruikt." -ForegroundColor Green
} else {
    Write-Host "   Aanmaken..." -ForegroundColor Gray
    & $PythonCmd -m venv $VenvDir
    Write-Host "   OK  .venv aangemaakt in $VenvDir" -ForegroundColor Green
}

# ── 3. Pip updaten ───────────────────────────────────────────
Write-Host ""
Write-Host "3. Pip updaten..." -ForegroundColor Yellow
$PythonExe = Join-Path $VenvDir "Scripts\python.exe"
& $PythonExe -m pip install --upgrade pip --quiet
Write-Host "   OK  pip up-to-date." -ForegroundColor Green

# ── 4. Packages installeren ──────────────────────────────────
Write-Host ""
Write-Host "4. Packages installeren..." -ForegroundColor Yellow

$packages = @("pandas", "openpyxl", "matplotlib", "xlrd")

foreach ($pkg in $packages) {
    $installed = & $PythonExe -m pip show $pkg 2>&1
    if ($installed -match "Name:") {
        $version_line = ($installed | Select-String "Version:").ToString().Trim()
        Write-Host "   OK  $pkg al aanwezig ($version_line)" -ForegroundColor Green
    } else {
        Write-Host "   Installeren: $pkg ..." -ForegroundColor Gray
        & $PythonExe -m pip install $pkg --quiet
        Write-Host "   OK  $pkg geïnstalleerd." -ForegroundColor Green
    }
}

# ── 5. requirements.txt wegschrijven ─────────────────────────
Write-Host ""
Write-Host "5. requirements.txt bijwerken..." -ForegroundColor Yellow
$ReqFile = Join-Path $ProjectDir "requirements.txt"
& $PythonExe -m pip freeze | Out-File -FilePath $ReqFile -Encoding UTF8
Write-Host "   OK  $ReqFile bijgewerkt." -ForegroundColor Green

# ── Klaar ────────────────────────────────────────────────────
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Installatie voltooid!" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Volgende stappen:" -ForegroundColor White
Write-Host "  • Dubbelklik activate_env.bat   om de omgeving te activeren" -ForegroundColor Gray
Write-Host "  • Dubbelklik run_analyse.bat     om de analyse te runnen" -ForegroundColor Gray
Write-Host "  • Of in VS Code terminal:  .venv\Scripts\activate" -ForegroundColor Gray
Write-Host ""
Read-Host "Druk Enter om te sluiten"
