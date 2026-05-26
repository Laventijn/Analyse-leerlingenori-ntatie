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

```
analyse_orientering.py   Hoofdscript — voert analyse uit
install.ps1              Installeert Python-omgeving en packages
activate_env.bat         Opent terminal met .venv geactiveerd
run_analyse.bat          Runt de analyse (activeert .venv automatisch)
git_push.bat             Pusht wijzigingen naar GitHub
requirements.txt         Python packages (gegenereerd door install.ps1)
```

## Gebruik

### Eerste keer instellen

```powershell
# 1. Dubbelklik install.ps1 (of in VS Code terminal):
.\install.ps1

# 2. Pas het pad naar het bronbestand aan in analyse_orientering.py:
INPUT_FILE = r"C:\pad\naar\Evolutie_lln_campus_-_manipulatie.xlsx"
```

### Analyse runnen

```bat
# Dubbelklik run_analyse.bat
# Of in terminal (na activatie):
python analyse_orientering.py
```

### Output

- `orientering_analyse.xlsx` — rapport met tabblad per hypothese
- `h1_opstroom_df.png` t.e.m. `h4_advies_va.png` — grafieken

## Data

De brondata (Smartschool-export) staat **niet** in deze repository (privacy).
Neem contact op met de schoolbeheerder voor toegang.

## Technische vereisten

- Python 3.9+
- pandas, openpyxl, matplotlib (zie requirements.txt)

---
*Analyse uitgevoerd in het kader van oriënteringsbeleid — Stedelijk Onderwijs Gent*
