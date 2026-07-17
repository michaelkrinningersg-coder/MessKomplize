"""Stammdaten-Katalog: Reagenzien, Methoden, Geraetemodelle, Bereiche.

Startpunkt fuers Balancing. Hier erweitern wir spaeter das Angebot
(neue Methoden, Hersteller, Verbrauchsmaterial).
"""

from __future__ import annotations

from typing import Dict, List

from .models import Reagenz, Methode, GeraetModell, Bereich


# ---------------------------------------------------------------------------
# Reagenzien
# ---------------------------------------------------------------------------
REAGENZIEN: Dict[str, Reagenz] = {
    r.id: r for r in [
        Reagenz("hno3",      "Salpetersaeure (HNO3)",   "mL", 0.08),
        Reagenz("hno3_supra","Salpetersaeure suprapur", "mL", 0.35, premium=True),
        Reagenz("hcl",       "Salzsaeure (HCl)",        "mL", 0.06),
        Reagenz("argon",     "Argon (Gas)",             "L",  0.02),
        Reagenz("helium",    "Helium (Gas)",            "L",  0.15),
        Reagenz("acn",       "Acetonitril",             "mL", 0.12),
        Reagenz("kalstd",    "Kalibrierstandard",       "mL", 0.90),
        Reagenz("kalstd_zrm","Standard (zertifiziert)", "mL", 2.50, premium=True),
    ]
}


# ---------------------------------------------------------------------------
# Methoden (Verfahren)
# ---------------------------------------------------------------------------
METHODEN: Dict[str, Methode] = {
    m.id: m for m in [
        Methode(
            id="aufschluss", name="Mikrowellenaufschluss", kategorie="Vorbereitung",
            geraetetyp="Aufschluss", basiszeit_min=25, basisqualitaet_faktor=1.0,
            reagenzien={"hno3": 8.0, "hcl": 2.0},
        ),
        Methode(
            id="icpms_metalle", name="Schwermetalle (ICP-MS)", kategorie="Messung",
            geraetetyp="ICP-MS", basiszeit_min=6, basisqualitaet_faktor=1.05,
            reagenzien={"argon": 12.0, "kalstd": 0.5},
        ),
        Methode(
            id="icpoes_metalle", name="Metalle (ICP-OES)", kategorie="Messung",
            geraetetyp="ICP-OES", basiszeit_min=4, basisqualitaet_faktor=0.95,
            reagenzien={"argon": 10.0, "kalstd": 0.4},
        ),
        Methode(
            id="gcms_org", name="Organische Spuren (GC-MS)", kategorie="Messung",
            geraetetyp="GC-MS", basiszeit_min=18, basisqualitaet_faktor=1.05,
            reagenzien={"helium": 3.0, "acn": 5.0, "kalstd": 0.6},
        ),
        Methode(
            id="hplc_org", name="Organik (HPLC)", kategorie="Messung",
            geraetetyp="HPLC", basiszeit_min=15, basisqualitaet_faktor=1.0,
            reagenzien={"acn": 8.0, "kalstd": 0.5},
        ),
        Methode(
            id="titration", name="Titration", kategorie="Messung",
            geraetetyp="Titrator", basiszeit_min=10, basisqualitaet_faktor=0.9,
            reagenzien={"hcl": 4.0},
        ),
    ]
}


# ---------------------------------------------------------------------------
# Geraetemodelle (Katalog zum Kaufen)
# ---------------------------------------------------------------------------
GERAETE_KATALOG: Dict[str, GeraetModell] = {
    g.id: g for g in [
        # --- Vorbereitung ---
        GeraetModell("auf_basic", "AufschlussStar 100", "GenericLab", "Aufschluss",
                     6_000, qualitaets_faktor=0.98, verbrauchs_faktor=1.10,
                     tempo_faktor=1.15, zuverlaessigkeit=0.7, wartungskosten=8,
                     reparaturkosten=800, reparaturdauer_tage=2),
        GeraetModell("auf_pro", "AufschlussStar Pro-X", "Milleston", "Aufschluss",
                     14_000, qualitaets_faktor=1.05, verbrauchs_faktor=0.90,
                     tempo_faktor=0.85, zuverlaessigkeit=0.9, wartungskosten=14,
                     reparaturkosten=1_500, reparaturdauer_tage=2),

        # --- ICP-MS ---
        GeraetModell("icpms_basic", "IonScan 200", "GenericLab", "ICP-MS",
                     45_000, qualitaets_faktor=1.00, verbrauchs_faktor=1.00,
                     tempo_faktor=1.00, zuverlaessigkeit=0.75, wartungskosten=25,
                     reparaturkosten=3_500, reparaturdauer_tage=3),
        # Premium: hoeherer Verbrauch, aber deutlich hoehere Qualitaet (GDD 3.2)
        GeraetModell("icpms_prem", "IonScan Ultra HR", "Agiletron", "ICP-MS",
                     95_000, qualitaets_faktor=1.30, verbrauchs_faktor=1.25,
                     tempo_faktor=0.80, zuverlaessigkeit=0.92, wartungskosten=40,
                     reparaturkosten=6_000, reparaturdauer_tage=3),

        # --- ICP-OES ---
        GeraetModell("icpoes_basic", "OptiPlasma 5", "GenericLab", "ICP-OES",
                     32_000, qualitaets_faktor=0.98, verbrauchs_faktor=1.00,
                     tempo_faktor=1.00, zuverlaessigkeit=0.8, wartungskosten=20,
                     reparaturkosten=2_500, reparaturdauer_tage=2),

        # --- GC-MS ---
        GeraetModell("gcms_basic", "OrgaTrace GC", "GenericLab", "GC-MS",
                     55_000, qualitaets_faktor=1.00, verbrauchs_faktor=1.00,
                     tempo_faktor=1.00, zuverlaessigkeit=0.75, wartungskosten=28,
                     reparaturkosten=4_000, reparaturdauer_tage=3),

        # --- HPLC ---
        GeraetModell("hplc_basic", "LiquidPro 1200", "GenericLab", "HPLC",
                     38_000, qualitaets_faktor=1.00, verbrauchs_faktor=1.00,
                     tempo_faktor=1.00, zuverlaessigkeit=0.82, wartungskosten=18,
                     reparaturkosten=2_800, reparaturdauer_tage=2),

        # --- Titrator ---
        GeraetModell("titr_basic", "TitroMat 30", "GenericLab", "Titrator",
                     8_000, qualitaets_faktor=0.95, verbrauchs_faktor=1.00,
                     tempo_faktor=1.00, zuverlaessigkeit=0.9, wartungskosten=6,
                     reparaturkosten=700, reparaturdauer_tage=1),
    ]
}


# ---------------------------------------------------------------------------
# Labor-Bereiche (zum Bauen/Freischalten)
# ---------------------------------------------------------------------------
BEREICHE_KATALOG: Dict[str, dict] = {
    "start":       {"name": "Startlabor",        "slots": 3, "baukosten": 0,      "monatsmiete": 400},
    "messtechnik": {"name": "Messtechnik-Halle", "slots": 4, "baukosten": 20_000, "monatsmiete": 900},
    "spuren":      {"name": "Spurenanalytik",    "slots": 3, "baukosten": 35_000, "monatsmiete": 1_400},
}


def methode(methode_id: str) -> Methode:
    return METHODEN[methode_id]


def geraet_modell(modell_id: str) -> GeraetModell:
    return GERAETE_KATALOG[modell_id]


def reagenz(reagenz_id: str) -> Reagenz:
    return REAGENZIEN[reagenz_id]


def kaufbare_geraete_fuer(typ: str) -> List[GeraetModell]:
    return [g for g in GERAETE_KATALOG.values() if g.typ == typ]
