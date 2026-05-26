# ============================================================
#  git_init.ps1 — GitHub repo voorbereiden
#  Gebruik: in VS Code terminal: .\git_init.ps1
#
#  Vereist: Git geïnstalleerd + GitHub account
#  Na dit script: maak een LEGE repo aan op github.com
#  en plak de remote URL hieronder in bij stap 4.
# ============================================================

$ErrorActionPreference = "Stop"
$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  GitHub repo voorbereiden" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# ── 1. Git controleren ───────────────────────────────────────
Write-Host "1. Git controleren..." -ForegroundColor Yellow
try {
    $gitVersion = git --version 2>&1
    Write-Host "   OK  $gitVersion" -ForegroundColor Green
} catch {
    Write-Host "   FOUT: Git niet gevonden." -ForegroundColor Red
    Write-Host "   Installeer Git via https://git-scm.com/download/win" -ForegroundColor Red
    Read-Host "Druk Enter om te sluiten"
    exit 1
}

# ── 2. .gitignore aanmaken ───────────────────────────────────
Write-Host ""
Write-Host "2. .gitignore aanmaken..." -ForegroundColor Yellow
$GitIgnore = Join-Path $ProjectDir ".gitignore"

$GitIgnoreContent = @"
# Virtuele omgeving
.venv/
__pycache__/
*.pyc
*.pyo

# Data — NIET op GitHub zetten (privacy)
*.xlsx
*.xls
*.csv
data/

# Gegenereerde output (optioneel: verwijder onderstaande regels
# als je de output WEL wil bijhouden in Git)
orientering_analyse.xlsx
*.png

# VS Code
.vscode/
*.code-workspace

# Windows
Thumbs.db
desktop.ini

# MacOS (voor de zekerheid)
.DS_Store
"@

Set-Content -Path $GitIgnore -Value $GitIgnoreContent -Encoding UTF8
Write-Host "   OK  .gitignore aangemaakt (data + venv uitgesloten)." -ForegroundColor Green

# ── 3. README.md aanmaken ────────────────────────────────────
Write-Host ""
Write-Host "3. README.md aanmaken..." -ForegroundColor Yellow
$ReadMe = Join-Path $ProjectDir "README.md"

$ReadMeContent = @"
# Oriënteringsonderzoek leerlingen — Campus Gent

Analyse van leerlingtrajecten (FMG / HSG / FDW) om te toetsen of adviezen
van de delibererende klassenraad overeenstemmen met latere studieresultaten.

## Hypotheses

| # | Hypothese |
|---|-----------|
| H1 | Opstroom leerlingen (2TOP, B-stroom) slagen in 3e jaar Dubbele Finaliteit (HSG) |
| H2 | 2A leerlingen met B-attest slagen in 3e jaar Dubbele Finaliteit (HSG) |
| H3 | 2A leerlingen met A/B-attest slagen in 3e jaar Doorstroom Finaliteit (FDW) |
| H4 | Advies negeren van de Delibererende Klassenraad (VA) leidt tot falen |

## Projectstructuur

``````
analyse_orientering.py   Hoofdscript — voert analyse uit
install.ps1              Installeert Python-omgeving en packages
activate_env.bat         Opent terminal met .venv geactiveerd
run_analyse.bat          Runt de analyse (activeert .venv automatisch)
git_push.bat             Pusht wijzigingen naar GitHub
requirements.txt         Python packages (gegenereerd door install.ps1)
``````

## Gebruik

### Eerste keer instellen

``````powershell
# 1. Dubbelklik install.ps1 (of in VS Code terminal):
.\install.ps1

# 2. Pas het pad naar het bronbestand aan in analyse_orientering.py:
INPUT_FILE = r"C:\pad\naar\Evolutie_lln_campus_-_manipulatie.xlsx"
``````

### Analyse runnen

``````bat
# Dubbelklik run_analyse.bat
# Of in terminal (na activatie):
python analyse_orientering.py
``````

### Output

- ``orientering_analyse.xlsx`` — rapport met tabblad per hypothese
- ``h1_opstroom_df.png`` t.e.m. ``h4_advies_va.png`` — grafieken

## Data

De brondata (Smartschool-export) staat **niet** in deze repository (privacy).
Neem contact op met de schoolbeheerder voor toegang.

## Technische vereisten

- Python 3.9+
- pandas, openpyxl, matplotlib (zie requirements.txt)

---
*Analyse uitgevoerd in het kader van oriënteringsbeleid — Stedelijk Onderwijs Gent*
"@

Set-Content -Path $ReadMe -Value $ReadMeContent -Encoding UTF8
Write-Host "   OK  README.md aangemaakt." -ForegroundColor Green

# ── 4. Git initialiseren ─────────────────────────────────────
Write-Host ""
Write-Host "4. Git repo initialiseren..." -ForegroundColor Yellow

Set-Location $ProjectDir

if (Test-Path ".git") {
    Write-Host "   OK  Git repo bestaat al — sla init over." -ForegroundColor Green
} else {
    git init
    Write-Host "   OK  Git repo geïnitialiseerd." -ForegroundColor Green
}

# ── 5. Eerste commit ─────────────────────────────────────────
Write-Host ""
Write-Host "5. Eerste commit aanmaken..." -ForegroundColor Yellow

git add .
git commit -m "init: projectopzet analyse oriënteringsonderzoek"
Write-Host "   OK  Eerste commit aangemaakt." -ForegroundColor Green

# ── 6. Remote instellen ──────────────────────────────────────
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  VOLGENDE STAP: remote koppelen" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "1. Ga naar https://github.com/new" -ForegroundColor White
Write-Host "2. Maak een LEGE publieke repo aan (geen README, geen .gitignore)" -ForegroundColor White
Write-Host "3. Kopieer de repo-URL (bv. https://github.com/jouw-naam/repo-naam.git)" -ForegroundColor White
Write-Host "4. Plak de URL hieronder en druk Enter:" -ForegroundColor White
Write-Host ""

$RemoteUrl = Read-Host "GitHub repo URL"

if ($RemoteUrl -match "https://github.com/.+/.+\.git") {
    git remote add origin $RemoteUrl
    git branch -M main
    git push -u origin main
    Write-Host ""
    Write-Host "   OK  Repo gekoppeld en gepusht naar GitHub!" -ForegroundColor Green
    Write-Host "   Bekijk op: $($RemoteUrl -replace '\.git$', '')" -ForegroundColor Cyan
} else {
    Write-Host ""
    Write-Host "   URL niet herkend. Voer daarna handmatig uit:" -ForegroundColor Yellow
    Write-Host "   git remote add origin <URL>" -ForegroundColor Gray
    Write-Host "   git branch -M main" -ForegroundColor Gray
    Write-Host "   git push -u origin main" -ForegroundColor Gray
}

Write-Host ""
Read-Host "Druk Enter om te sluiten"
