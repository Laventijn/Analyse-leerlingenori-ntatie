"""
Analyse: Oriëntering leerlingen campus FMG / HSG / FDW
Hypotheses:
  H1 — Opstroom lln (2TOP) slagen in 3e jaar DF (HSG)
  H2 — 2A lln met B-attest slagen in 3e jaar DF (HSG)
  H3 — 2A lln met A/B-attest slagen in doorstroom finaliteit (FDW)
  H4 — Advies negeren (VA) leidt tot falen in volgend jaar

Gebruik:
  python analyse_orientering.py

Output:
  - orientering_analyse.xlsx   (tabblad per hypothese + samenvatting)
  - h1_opstroom_df.png
  - h2_2a_b_attest_df.png
  - h3_2a_doorstroom.png
  - h4_advies_va.png
"""

import os
import re
import sys
import pandas as pd
import matplotlib
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

# ─────────────────────────────────────────────
# CONFIGURATIE — pas deze paden aan indien nodig
# ─────────────────────────────────────────────

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
DATA_FILE_TXT = os.path.join(BASE_DIR, "data_file.txt")
RESULT_DIR = os.path.join(BASE_DIR, "resultaat")

SCHOLEN     = ["FMG", "HSG", "FDW"]

# Kleuren (huisstijl-neutraal)
KLEUR_A     = "#2E7D6B"   # groen  — geslaagd
KLEUR_B     = "#E8A838"   # oranje — beperkt attest
KLEUR_C     = "#C0392B"   # rood   — niet geslaagd
KLEUR_VA    = "#8E44AD"   # paars  — vrijwillig anders
KLEUR_GRIJS = "#7F8C8D"   # grijs  — vergelijkingsgroep

matplotlib.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.titlesize": 13,
    "axes.labelsize": 11,
})

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def lees_input_file():
    """
    Leest het pad naar het bronbestand uit data_file.txt.
    Relatieve paden worden geïnterpreteerd vanaf de projectmap.
    """
    if not os.path.exists(DATA_FILE_TXT):
        print(f"FOUT: configuratiebestand niet gevonden: {DATA_FILE_TXT}")
        print("Maak data_file.txt aan met daarin het pad naar het Excelbestand.")
        sys.exit(1)

    with open(DATA_FILE_TXT, "r", encoding="utf-8") as f:
        regels = [
            regel.strip()
            for regel in f
            if regel.strip() and not regel.strip().startswith("#")
        ]

    if not regels:
        print(f"FOUT: geen databestand ingevuld in {DATA_FILE_TXT}")
        sys.exit(1)

    pad = os.path.expandvars(os.path.expanduser(regels[0]))
    if not os.path.isabs(pad):
        pad = os.path.join(BASE_DIR, pad)

    return os.path.normpath(pad)


def bepaal_resultaat_versie():
    """Bepaalt de volgende vrije outputversie in de resultaatmap."""
    os.makedirs(RESULT_DIR, exist_ok=True)

    hoogste = 0
    patroon = re.compile(r"_v(\d+)\.")
    for naam in os.listdir(RESULT_DIR):
        match = patroon.search(naam)
        if match:
            hoogste = max(hoogste, int(match.group(1)))

    nummer = hoogste + 1
    return f"v{nummer}", nummer


def jaar_int(jaar_str):
    """'2023-2024' → 2023"""
    return int(str(jaar_str)[:4])


def koppel_trajecten(basis_df, doel_df, basis_cols, doel_cols, max_gap=3):
    """
    Koppelt leerlingen uit basis_df aan hun volgende passage in doel_df.
    Neemt de vroegst beschikbare koppeling (kleinste positieve jaar-gap).
    """
    b = basis_df[basis_cols].copy()
    b.columns = ["Leerling", "Jaar_basis"] + [f"basis_{c}" for c in basis_cols[2:]]
    b["jaar_int_b"] = b["Jaar_basis"].apply(jaar_int)

    d = doel_df[doel_cols].copy()
    d.columns = ["Leerling", "Jaar_doel"] + [f"doel_{c}" for c in doel_cols[2:]]
    d["jaar_int_d"] = d["Jaar_doel"].apply(jaar_int)

    merged = pd.merge(b, d, on="Leerling")
    merged["gap"] = merged["jaar_int_d"] - merged["jaar_int_b"]
    merged = merged[(merged["gap"] > 0) & (merged["gap"] <= max_gap)]
    merged = merged.sort_values("gap").drop_duplicates(
        subset=["Leerling", "Jaar_basis"], keep="first"
    )
    return merged


def slagingstabel(df, groep_col, att_col, label_map=None):
    """
    Geeft per groep: n, A, B, C, pct_A terug als DataFrame.
    Filtert rijen waar att_col in [A, B, C].
    """
    df = df[df[att_col].isin(["A", "B", "C"])].copy()
    result = (
        df.groupby(groep_col)
        .apply(lambda g: pd.Series({
            "Aantal leerlingen": len(g),
            "A-attest": int((g[att_col] == "A").sum()),
            "B-attest": int((g[att_col] == "B").sum()),
            "C-attest": int((g[att_col] == "C").sum()),
            "% geslaagd (A)": round((g[att_col] == "A").mean() * 100, 1),
        }))
        .reset_index()
    )
    if label_map:
        result[groep_col] = result[groep_col].map(label_map).fillna(result[groep_col])
    return result


def bar_chart_pct(ax, groepen, percenten, aantallen, kleuren, titel, ylabel=None):
    """Tekent een horizontale staafgrafiek met percentage + n."""
    bars = ax.barh(groepen, percenten, color=kleuren, height=0.5)
    ax.set_xlim(0, 110)
    ax.set_xlabel("% A-attest")
    if ylabel:
        ax.set_ylabel(ylabel)
    ax.set_title(titel, fontweight="bold", pad=10)
    for bar, pct, n in zip(bars, percenten, aantallen):
        ax.text(
            pct + 1.5, bar.get_y() + bar.get_height() / 2,
            f"{pct}%  (n={n})",
            va="center", ha="left", fontsize=10,
        )
    ax.axvline(x=70, color="#BDC3C7", linewidth=1, linestyle="--")
    ax.text(70.5, -0.7, "70%", fontsize=8, color="#7F8C8D")


# ─────────────────────────────────────────────
# DATA LADEN
# ─────────────────────────────────────────────

def laad_data(pad):
    if not os.path.exists(pad):
        print(f"FOUT: bestand niet gevonden: {pad}")
        print(f"Pas het pad aan in {DATA_FILE_TXT}.")
        sys.exit(1)
    df = pd.read_excel(pad)
    df = df[df["School"].isin(SCHOLEN)].copy()
    print(f"Data geladen: {len(df)} rijen ({', '.join(SCHOLEN)})")
    return df


# ─────────────────────────────────────────────
# H1 — Opstroom (2TOP) → 3e jaar DF (HSG)
# ─────────────────────────────────────────────

def analyse_h1(df):
    """
    Leerlingen die 2TOP volgden op FMG en daarna in het 3e jaar DF terechtkwamen op HSG.
    Vergelijkt hun A-attest in leerjaar 3 per attest behaald in 2TOP.
    """
    top2 = df[
        (df["Leerjaar"] == 2) &
        (df["Richting"].str.contains("TOP", na=False))
    ]
    hsg3 = df[(df["School"] == "HSG") & (df["Leerjaar"] == 3)]

    gekoppeld = koppel_trajecten(
        top2, hsg3,
        ["Leerling", "Schooljaar", "Richting", "Att einde"],
        ["Leerling", "Schooljaar", "Richting", "Att einde"],
    )
    gekoppeld = gekoppeld.rename(columns={
        "basis_Att einde": "Att_2TOP",
        "doel_Att einde":  "Att_HSG3",
        "basis_Richting":  "Richting_2TOP",
        "doel_Richting":   "Richting_HSG3",
    })

    tabel = slagingstabel(
        gekoppeld, "Att_2TOP", "Att_HSG3",
        label_map={"A": "A-attest 2TOP", "B": "B-attest 2TOP", "C": "C-attest 2TOP"},
    )
    tabel.insert(0, "Hypothese", "H1")
    tabel.insert(1, "Beschrijving", "Opstroom 2TOP → 3e jaar DF (HSG)")

    # Detailtabel: per richting DF
    detail = slagingstabel(gekoppeld, "Richting_HSG3", "Att_HSG3")
    detail.insert(0, "Hypothese", "H1 — detail per DF-richting")

    return tabel, detail, gekoppeld


# ─────────────────────────────────────────────
# H2 — 2A met B-attest → 3e jaar DF (HSG)
# ─────────────────────────────────────────────

def analyse_h2(df):
    """
    Leerlingen die 2A volgden op FMG (A-stroom) en daarna in leerjaar 3 DF op HSG zaten.
    Vergelijkt A/B-attest uit 2A met slagen in leerjaar 3 DF.
    """
    a2 = df[
        (df["School"] == "FMG") &
        (df["Leerjaar"] == 2) &
        (~df["Richting"].str.contains("TOP", na=False))
    ]
    hsg3 = df[(df["School"] == "HSG") & (df["Leerjaar"] == 3)]

    gekoppeld = koppel_trajecten(
        a2, hsg3,
        ["Leerling", "Schooljaar", "Att einde", "Richting"],
        ["Leerling", "Schooljaar", "Att einde", "Richting"],
    )
    gekoppeld = gekoppeld.rename(columns={
        "basis_Att einde": "Att_2A",
        "doel_Att einde":  "Att_HSG3",
        "basis_Richting":  "Richting_2A",
        "doel_Richting":   "Richting_HSG3",
    })

    tabel = slagingstabel(
        gekoppeld, "Att_2A", "Att_HSG3",
        label_map={"A": "A-attest 2A", "B": "B-attest 2A", "C": "C-attest 2A"},
    )
    tabel.insert(0, "Hypothese", "H2")
    tabel.insert(1, "Beschrijving", "2A-stroom → 3e jaar DF (HSG)")

    return tabel, gekoppeld


# ─────────────────────────────────────────────
# H3 — 2A A/B-attest → Doorstroom finaliteit (FDW)
# ─────────────────────────────────────────────

def analyse_h3(df):
    """
    Leerlingen die 2A volgden op FMG en daarna naar FDW (doorstroom / ASO) gingen.
    Vergelijkt A/B-attest uit 2A met slagen in leerjaar 3 FDW.
    """
    a2 = df[
        (df["School"] == "FMG") &
        (df["Leerjaar"] == 2) &
        (~df["Richting"].str.contains("TOP", na=False))
    ]
    fdw3 = df[(df["School"] == "FDW") & (df["Leerjaar"] == 3)]

    gekoppeld = koppel_trajecten(
        a2, fdw3,
        ["Leerling", "Schooljaar", "Att einde", "Richting"],
        ["Leerling", "Schooljaar", "Att einde", "Richting"],
    )
    gekoppeld = gekoppeld.rename(columns={
        "basis_Att einde": "Att_2A",
        "doel_Att einde":  "Att_FDW3",
        "basis_Richting":  "Richting_2A",
        "doel_Richting":   "Richting_FDW3",
    })
    gekoppeld_ab = gekoppeld[gekoppeld["Att_2A"].isin(["A", "B"])]

    tabel = slagingstabel(
        gekoppeld_ab, "Att_2A", "Att_FDW3",
        label_map={"A": "A-attest 2A", "B": "B-attest 2A"},
    )
    tabel.insert(0, "Hypothese", "H3")
    tabel.insert(1, "Beschrijving", "2A A/B-attest → Doorstroom finaliteit (FDW)")

    # Detail per 2A-richting
    detail = slagingstabel(gekoppeld_ab, "Richting_2A", "Att_FDW3")
    detail.insert(0, "Hypothese", "H3 — detail per 2A-richting")

    return tabel, detail, gekoppeld_ab


# ─────────────────────────────────────────────
# H4 — Advies VA → slagingsrate volgend jaar
# ─────────────────────────────────────────────

def analyse_h4(df):
    """
    Leerlingen die Advies=VA hadden (vrijwillig anders dan advies klassenraad).
    Vergelijkt slagingsrate (A-attest) in het volgende schooljaar met leerlingen
    die Advies=? hadden (geen VA-markering).
    Scope: alle scholen, alle leerjaren.
    Opmerking: VA-kolom bestaat vanaf 2023-2024 in FMG; eerder voor HSG/FDW.
    """
    df_copy = df.copy()
    df_copy["jaar_int"] = df_copy["Schooljaar"].apply(jaar_int)

    def groep_koppelen(advies_filter):
        basis = df_copy[df_copy["Advies"] == advies_filter][
            ["Leerling", "Schooljaar", "Leerjaar", "School", "Att einde", "jaar_int"]
        ].copy()
        basis.columns = ["Leerling", "Jaar_b", "Lj_b", "School_b", "Att_b", "jaar_int_b"]

        doel = df_copy[["Leerling", "Schooljaar", "Leerjaar", "School", "Att einde", "jaar_int"]].copy()
        doel.columns = ["Leerling", "Jaar_d", "Lj_d", "School_d", "Att_d", "jaar_int_d"]

        m = pd.merge(basis, doel, on="Leerling")
        m = m[m["jaar_int_d"] == m["jaar_int_b"] + 1]
        m = m[m["Att_d"].isin(["A", "B", "C"])]
        m = m.drop_duplicates(subset=["Leerling", "Jaar_b"])
        return m

    va  = groep_koppelen("VA")
    nva = groep_koppelen("?")

    rijen = []
    for label, subset in [("VA (advies genegeerd)", va), ("Geen VA (advies gevolgd)", nva)]:
        n = len(subset)
        a = int((subset["Att_d"] == "A").sum())
        b = int((subset["Att_d"] == "B").sum())
        c = int((subset["Att_d"] == "C").sum())
        rijen.append({
            "Groep":               label,
            "Aantal leerlingen":   n,
            "A-attest":            a,
            "B-attest":            b,
            "C-attest":            c,
            "% geslaagd (A)":      round(a / n * 100, 1) if n else 0,
        })

    tabel = pd.DataFrame(rijen)
    tabel.insert(0, "Hypothese", "H4")
    tabel.insert(1, "Beschrijving", "Advies VA vs. geen VA → slagingsrate volgend jaar")

    # Detail per school
    va_school  = slagingstabel(va,  "School_b", "Att_d")
    nva_school = slagingstabel(nva, "School_b", "Att_d")
    va_school["Groep"]  = "VA"
    nva_school["Groep"] = "Geen VA"
    detail = pd.concat([va_school, nva_school], ignore_index=True)
    detail.insert(0, "Hypothese", "H4 — detail per school")

    return tabel, detail, va, nva


# ─────────────────────────────────────────────
# GRAFIEKEN (PNG)
# ─────────────────────────────────────────────

def maak_png_h1(tabel, pad):
    fig, ax = plt.subplots(figsize=(8, 4))
    rijen = tabel[tabel["Att_2TOP"].isin(["A-attest 2TOP", "B-attest 2TOP", "C-attest 2TOP"])]
    kleuren = [KLEUR_A, KLEUR_B, KLEUR_C]
    bar_chart_pct(
        ax,
        rijen["Att_2TOP"].tolist(),
        rijen["% geslaagd (A)"].tolist(),
        rijen["Aantal leerlingen"].tolist(),
        kleuren,
        "H1 — Slagingsrate in 3e jaar DF (HSG)\nnaar attest behaald in 2TOP (B-stroom FMG)",
    )
    plt.tight_layout()
    fig.savefig(pad, dpi=150, bbox_inches="tight")
    plt.close(fig)
    print(f"  Opgeslagen: {pad}")


def maak_png_h2(tabel, pad):
    fig, ax = plt.subplots(figsize=(8, 4))
    rijen = tabel[tabel["Att_2A"].str.contains("attest 2A", na=False)]
    kleuren = [KLEUR_A if "A-" in g else KLEUR_B if "B-" in g else KLEUR_C
               for g in rijen["Att_2A"]]
    bar_chart_pct(
        ax,
        rijen["Att_2A"].tolist(),
        rijen["% geslaagd (A)"].tolist(),
        rijen["Aantal leerlingen"].tolist(),
        kleuren,
        "H2 — Slagingsrate in 3e jaar DF (HSG)\nnaar attest behaald in 2A (A-stroom FMG)",
    )
    plt.tight_layout()
    fig.savefig(pad, dpi=150, bbox_inches="tight")
    plt.close(fig)
    print(f"  Opgeslagen: {pad}")


def maak_png_h3(tabel, pad):
    fig, ax = plt.subplots(figsize=(8, 4))
    rijen = tabel[tabel["Att_2A"].str.contains("attest 2A", na=False)]
    kleuren = [KLEUR_A if "A-" in g else KLEUR_B for g in rijen["Att_2A"]]
    bar_chart_pct(
        ax,
        rijen["Att_2A"].tolist(),
        rijen["% geslaagd (A)"].tolist(),
        rijen["Aantal leerlingen"].tolist(),
        kleuren,
        "H3 — Slagingsrate in 3e jaar Doorstroom (FDW)\nnaar attest behaald in 2A (A-stroom FMG)",
    )
    plt.tight_layout()
    fig.savefig(pad, dpi=150, bbox_inches="tight")
    plt.close(fig)
    print(f"  Opgeslagen: {pad}")


def maak_png_h4(tabel, pad):
    fig, ax = plt.subplots(figsize=(8, 4))
    kleuren = [KLEUR_VA, KLEUR_GRIJS]
    bar_chart_pct(
        ax,
        tabel["Groep"].tolist(),
        tabel["% geslaagd (A)"].tolist(),
        tabel["Aantal leerlingen"].tolist(),
        kleuren,
        "H4 — Slagingsrate volgend jaar\nVA (advies genegeerd) vs. geen VA",
    )
    plt.tight_layout()
    fig.savefig(pad, dpi=150, bbox_inches="tight")
    plt.close(fig)
    print(f"  Opgeslagen: {pad}")


# ─────────────────────────────────────────────
# EXCEL OPMAAK HELPERS
# ─────────────────────────────────────────────

HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
SUBHEAD_FILL  = PatternFill("solid", fgColor="2E7D6B")
ALT_FILL      = PatternFill("solid", fgColor="EBF3FB")
HEADER_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
SUBHEAD_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
BODY_FONT     = Font(name="Calibri", size=10)
TITLE_FONT    = Font(name="Calibri", bold=True, size=13)
THIN          = Side(border_style="thin", color="B0B0B0")
BORDER        = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT          = Alignment(horizontal="left",   vertical="center", wrap_text=True)


def stijl_header_rij(ws, rij, kolommen):
    for col in range(1, kolommen + 1):
        cel = ws.cell(row=rij, column=col)
        cel.fill   = HEADER_FILL
        cel.font   = HEADER_FONT
        cel.border = BORDER
        cel.alignment = CENTER


def stijl_data_rij(ws, rij, kolommen, alt=False):
    fill = ALT_FILL if alt else PatternFill("solid", fgColor="FFFFFF")
    for col in range(1, kolommen + 1):
        cel = ws.cell(row=rij, column=col)
        cel.fill   = fill
        cel.font   = BODY_FONT
        cel.border = BORDER
        cel.alignment = CENTER if col > 1 else LEFT


def schrijf_tabel(ws, tabel, start_rij, titel=None):
    """Schrijft een DataFrame naar het werkblad met opmaak."""
    rij = start_rij

    if titel:
        ws.cell(row=rij, column=1, value=titel).font = Font(name="Calibri", bold=True, size=11, color="1F4E79")
        rij += 1

    # Kolomhoofden
    for col_idx, kol_naam in enumerate(tabel.columns, 1):
        ws.cell(row=rij, column=col_idx, value=kol_naam)
    stijl_header_rij(ws, rij, len(tabel.columns))
    rij += 1

    # Data
    for i, (_, rij_data) in enumerate(tabel.iterrows()):
        for col_idx, waarde in enumerate(rij_data, 1):
            ws.cell(row=rij, column=col_idx, value=waarde)
        stijl_data_rij(ws, rij, len(tabel.columns), alt=(i % 2 == 1))
        rij += 1

    # Kolombreedtes
    for col_idx, kol_naam in enumerate(tabel.columns, 1):
        breedte = max(len(str(kol_naam)), tabel.iloc[:, col_idx - 1].astype(str).str.len().max())
        ws.column_dimensions[get_column_letter(col_idx)].width = min(breedte + 4, 40)

    return rij + 1


def voeg_excel_grafiek_toe(ws, tabel, data_start_rij, grafiek_rij, titel, pct_col_idx, n_col_idx, label_col_idx):
    """Voegt een staafgrafiek toe aan het werkblad."""
    n_rijen = len(tabel)
    grafiek = BarChart()
    grafiek.type   = "bar"
    grafiek.title  = titel
    grafiek.y_axis.title = ""
    grafiek.x_axis.title = "% A-attest"
    grafiek.style  = 10
    grafiek.width  = 18
    grafiek.height = 10

    data_ref = Reference(ws,
        min_col=pct_col_idx, min_row=data_start_rij - 1,
        max_col=pct_col_idx, max_row=data_start_rij + n_rijen - 1)
    cats_ref = Reference(ws,
        min_col=label_col_idx, min_row=data_start_rij,
        max_row=data_start_rij + n_rijen - 1)

    grafiek.add_data(data_ref, titles_from_data=True)
    grafiek.set_categories(cats_ref)
    grafiek.series[0].graphicalProperties.solidFill = "2E7D6B"

    ws.add_chart(grafiek, f"A{grafiek_rij}")


# ─────────────────────────────────────────────
# EXCEL SCHRIJVEN
# ─────────────────────────────────────────────

def bouw_samenvatting(ws, resultaten):
    """Tabblad 0: overzichtstabel alle hypotheses."""
    ws.title = "Samenvatting"
    ws.sheet_view.showGridLines = False

    ws.cell(row=1, column=1, value="Analyse — Oriëntering leerlingen campus").font = TITLE_FONT
    ws.cell(row=2, column=1, value="Scholen: FMG · HSG · FDW  |  Periode: 2019–2026").font = Font(name="Calibri", size=10, color="7F7F7F")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[3].height = 6

    headers = ["Hypothese", "Beschrijving", "Groep", "n", "A-attest", "% geslaagd (A)", "Conclusie"]
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=4, column=col_idx, value=h)
    stijl_header_rij(ws, 4, len(headers))

    conclusies = {
        "H1": lambda pct, n: "Bevestigd" if pct >= 60 and n >= 10 else "Onvoldoende data" if n < 10 else "Niet bevestigd",
        "H2": lambda pct, n: "Bevestigd (A-attest)" if pct >= 70 else "Gedeeltelijk",
        "H3": lambda pct, n: "Niet bevestigd" if pct < 40 else "Bevestigd",
        "H4": lambda pct, n: "Nauwelijks verschil" if abs(pct) < 5 else "VA heeft lagere slagingsrate" if pct < 0 else "VA heeft hogere slagingsrate",
    }

    rij = 5
    for h_key, tabel in resultaten.items():
        for i, (_, row_data) in enumerate(tabel.iterrows()):
            groep = row_data.get("Att_2TOP") or row_data.get("Att_2A") or row_data.get("Groep", "")
            n     = int(row_data.get("Aantal leerlingen", 0))
            a     = int(row_data.get("A-attest", 0))
            pct   = float(row_data.get("% geslaagd (A)", 0))
            desc  = row_data.get("Beschrijving", "")
            concl = conclusies.get(h_key, lambda p, n: "")(pct, n)

            ws.cell(row=rij, column=1, value=h_key)
            ws.cell(row=rij, column=2, value=desc)
            ws.cell(row=rij, column=3, value=str(groep))
            ws.cell(row=rij, column=4, value=n)
            ws.cell(row=rij, column=5, value=a)
            ws.cell(row=rij, column=6, value=pct)
            ws.cell(row=rij, column=7, value=concl)
            stijl_data_rij(ws, rij, len(headers), alt=(i % 2 == 1))
            rij += 1

    for col_idx, breedte in zip(range(1, 8), [8, 38, 22, 8, 10, 16, 28]):
        ws.column_dimensions[get_column_letter(col_idx)].width = breedte


def schrijf_excel(output_pad, h1_tabel, h1_detail, h2_tabel, h3_tabel, h3_detail, h4_tabel, h4_detail,
                  png_h1, png_h2, png_h3, png_h4):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage

    wb = Workbook()
    ws_sam = wb.active

    # Samenvatting
    h1_voor_sam = h1_tabel.rename(columns={"Att_2TOP": "Att_2TOP"})
    h2_voor_sam = h2_tabel.rename(columns={"Att_2A": "Att_2A"})
    h3_voor_sam = h3_tabel.rename(columns={"Att_2A": "Att_2A"})
    bouw_samenvatting(ws_sam, {
        "H1": h1_tabel,
        "H2": h2_tabel,
        "H3": h3_tabel,
        "H4": h4_tabel,
    })

    def nieuw_blad(naam):
        ws = wb.create_sheet(naam)
        ws.sheet_view.showGridLines = False
        return ws

    # ── H1 ──
    ws1 = nieuw_blad("H1 — Opstroom → DF")
    ws1.cell(row=1, column=1, value="H1 — Slagen opstroom leerlingen (2TOP) in 3e jaar Dubbele Finaliteit (HSG)").font = TITLE_FONT
    ws1.cell(row=2, column=1, value="Leerlingen die 2TOP (B-stroom FMG) volgden en daarna naar HSG leerjaar 3 stroomden.").font = Font(name="Calibri", size=10, color="555555")
    tabel_einde = schrijf_tabel(ws1, h1_tabel.drop(columns=["Hypothese", "Beschrijving"]), start_rij=4, titel="Slagingsrate per attest behaald in 2TOP")
    schrijf_tabel(ws1, h1_detail.drop(columns=["Hypothese"]), start_rij=tabel_einde + 1, titel="Detail: slagingsrate per DF-richting (HSG leerjaar 3)")
    if os.path.exists(png_h1):
        img = XLImage(png_h1)
        img.width, img.height = 520, 270
        ws1.add_image(img, f"A{tabel_einde + len(h1_detail) + 6}")

    # ── H2 ──
    ws2 = nieuw_blad("H2 — 2A B-attest → DF")
    ws2.cell(row=1, column=1, value="H2 — Slagen 2A leerlingen (A-stroom) met B-attest in 3e jaar Dubbele Finaliteit (HSG)").font = TITLE_FONT
    ws2.cell(row=2, column=1, value="Leerlingen die 2A (A-stroom FMG) volgden en daarna naar HSG leerjaar 3 gingen.").font = Font(name="Calibri", size=10, color="555555")
    tabel_einde2 = schrijf_tabel(ws2, h2_tabel.drop(columns=["Hypothese", "Beschrijving"]), start_rij=4, titel="Slagingsrate per attest behaald in 2A")
    if os.path.exists(png_h2):
        img = XLImage(png_h2)
        img.width, img.height = 520, 270
        ws2.add_image(img, f"A{tabel_einde2 + 2}")

    # ── H3 ──
    ws3 = nieuw_blad("H3 — 2A → Doorstroom FDW")
    ws3.cell(row=1, column=1, value="H3 — Slagen 2A leerlingen (A/B-attest) in 3e jaar Doorstroom Finaliteit (FDW)").font = TITLE_FONT
    ws3.cell(row=2, column=1, value="Leerlingen die 2A (A-stroom FMG) volgden en daarna naar FDW leerjaar 3 gingen.").font = Font(name="Calibri", size=10, color="555555")
    tabel_einde3 = schrijf_tabel(ws3, h3_tabel.drop(columns=["Hypothese", "Beschrijving"]), start_rij=4, titel="Slagingsrate per attest behaald in 2A")
    schrijf_tabel(ws3, h3_detail.drop(columns=["Hypothese"]), start_rij=tabel_einde3 + 1, titel="Detail: slagingsrate per 2A-richting")
    if os.path.exists(png_h3):
        img = XLImage(png_h3)
        img.width, img.height = 520, 270
        ws3.add_image(img, f"A{tabel_einde3 + len(h3_detail) + 6}")

    # ── H4 ──
    ws4 = nieuw_blad("H4 — Advies VA")
    ws4.cell(row=1, column=1, value="H4 — Slagingsrate bij leerlingen die advies negeerden (VA) vs. geen VA").font = TITLE_FONT
    ws4.cell(row=2, column=1, value="Koppeling: Advies=VA in jaar N → attest in jaar N+1. Alle scholen en leerjaren.").font = Font(name="Calibri", size=10, color="555555")
    ws4.cell(row=3, column=1, value="⚠ Opgelet: VA-registratie is pas volledig aanwezig vanaf schooljaar 2023-2024 (FMG). Resultaten met voorzichtigheid interpreteren.").font = Font(name="Calibri", size=10, color="C0392B", italic=True)
    tabel_einde4 = schrijf_tabel(ws4, h4_tabel.drop(columns=["Hypothese", "Beschrijving"]), start_rij=5, titel="VA vs. geen VA — slagingsrate volgend jaar")
    schrijf_tabel(ws4, h4_detail.drop(columns=["Hypothese"]), start_rij=tabel_einde4 + 1, titel="Detail per school")
    if os.path.exists(png_h4):
        img = XLImage(png_h4)
        img.width, img.height = 520, 270
        ws4.add_image(img, f"A{tabel_einde4 + len(h4_detail) + 6}")

    wb.save(output_pad)
    print(f"\nExcel opgeslagen: {output_pad}")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    print("=" * 55)
    print("  Analyse oriëntering leerlingen — campus Gent")
    print("=" * 55)

    input_file = lees_input_file()
    resultaat_versie, _ = bepaal_resultaat_versie()

    output_xlsx = os.path.join(RESULT_DIR, f"orientering_analyse_{resultaat_versie}.xlsx")

    print(f"Databestand: {input_file}")
    print(f"Resultaatmap: {RESULT_DIR}")
    print(f"Resultaatversie: {resultaat_versie}")

    df = laad_data(input_file)

    print("\n[H1] Opstroom (2TOP) → 3e jaar DF (HSG)...")
    h1_tabel, h1_detail, _ = analyse_h1(df)

    print("[H2] 2A → 3e jaar DF (HSG)...")
    h2_tabel, _ = analyse_h2(df)

    print("[H3] 2A → Doorstroom FDW...")
    h3_tabel, h3_detail, _ = analyse_h3(df)

    print("[H4] Advies VA → slagingsrate volgend jaar...")
    h4_tabel, h4_detail, _, _ = analyse_h4(df)

    # Tussentijdse resultaten tonen
    print("\n─── Resultaten ───")
    for titel, tabel in [("H1", h1_tabel), ("H2", h2_tabel), ("H3", h3_tabel), ("H4", h4_tabel)]:
        print(f"\n{titel}:")
        print(tabel.to_string(index=False))

    # PNG's
    print("\nGrafieken genereren...")
    pad_h1 = os.path.join(RESULT_DIR, f"h1_opstroom_df_{resultaat_versie}.png")
    pad_h2 = os.path.join(RESULT_DIR, f"h2_2a_b_attest_df_{resultaat_versie}.png")
    pad_h3 = os.path.join(RESULT_DIR, f"h3_2a_doorstroom_{resultaat_versie}.png")
    pad_h4 = os.path.join(RESULT_DIR, f"h4_advies_va_{resultaat_versie}.png")
    maak_png_h1(h1_tabel, pad_h1)
    maak_png_h2(h2_tabel, pad_h2)
    maak_png_h3(h3_tabel, pad_h3)
    maak_png_h4(h4_tabel, pad_h4)

    # Excel
    print("\nExcel-rapport opbouwen...")
    schrijf_excel(
        output_xlsx,
        h1_tabel, h1_detail,
        h2_tabel,
        h3_tabel, h3_detail,
        h4_tabel, h4_detail,
        pad_h1, pad_h2, pad_h3, pad_h4,
    )

    print("\nKlaar. Output:")
    print(f"  Versie: {resultaat_versie}")
    print(f"  📊 {output_xlsx}")
    for png in [pad_h1, pad_h2, pad_h3, pad_h4]:
        if os.path.exists(png):
            print(f"  🖼  {png}")
    print()


if __name__ == "__main__":
    main()
