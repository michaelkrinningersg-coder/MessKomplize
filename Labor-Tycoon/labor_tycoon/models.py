"""Datenmodelle fuer Labor-Tycoon.

Bewusst als schlanke dataclasses gehalten und JSON-serialisierbar
(to_dict/from_dict), damit Speicherstaende einfach bleiben (analog LabDoku).
"""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Dict, List, Optional


# ---------------------------------------------------------------------------
# Katalog-/Stammdaten (unveraenderlich zur Laufzeit)
# ---------------------------------------------------------------------------

@dataclass
class Reagenz:
    """Ein Verbrauchsstoff: Saeure, Gas, Loesungsmittel, Standard, ..."""
    id: str
    name: str
    einheit: str            # z.B. "mL", "L", "Stk"
    preis_pro_einheit: float
    premium: bool = False   # Premium-Qualitaet -> Qualitaetsbonus


@dataclass
class Methode:
    """Ein analytisches Verfahren (Vorbereitung/Extraktion/Messung)."""
    id: str
    name: str
    kategorie: str                      # "Vorbereitung" | "Extraktion" | "Messung"
    geraetetyp: str                     # benoetigter Geraetetyp
    basiszeit_min: float                # Minuten pro Probe (unoptimiert)
    basisqualitaet_faktor: float        # Basisguete der Methode
    reagenzien: Dict[str, float] = field(default_factory=dict)  # reagenz_id -> Menge/Probe


@dataclass
class GeraetModell:
    """Ein kaufbares Geraetemodell im Katalog."""
    id: str
    name: str
    hersteller: str
    typ: str                    # z.B. "ICP-MS", "GC-MS", "Aufschluss"
    preis: float
    qualitaets_faktor: float    # >1 hebt Qualitaet
    verbrauchs_faktor: float    # >1 = mehr Reagenzien (Premium-Geraete duerfen das!)
    tempo_faktor: float         # <1 = schneller pro Probe
    zuverlaessigkeit: float     # 0..1, hoeher = weniger Ausfaelle
    wartungskosten: float       # pro Tag
    reparaturkosten: float
    reparaturdauer_tage: int


# ---------------------------------------------------------------------------
# Laufzeit-Objekte (veraenderlich, Teil des Spielstands)
# ---------------------------------------------------------------------------

@dataclass
class Geraet:
    """Instanz eines gekauften Geraets im Labor."""
    instanz_id: str
    modell_id: str
    typ: str
    zustand: float = 100.0          # 0..100
    status: str = "bereit"          # "bereit" | "defekt" | "wartung"
    reparatur_verbleibend: int = 0  # Tage bis Reparatur fertig
    bereich_id: Optional[str] = None


@dataclass
class Mitarbeiter:
    """Ein Teammitglied."""
    id: str
    name: str
    rolle: str                      # "Laborant" | "Techniker" | "Analytiker" | "Leitung"
    skill: int = 1                  # Skill-Level (steigt durch Schulung/Erfahrung)
    spezialisierung: Optional[str] = None  # Methoden-/Geraetetyp-Affinitaet
    gehalt: float = 120.0           # pro Tag
    moral: int = 80                 # 0..100
    in_schulung_tage: int = 0


@dataclass
class Bereich:
    """Ein Labor-Bereich (Slot-Gruppe fuer Geraete)."""
    id: str
    name: str
    slots: int                      # Anzahl Geraeteplaetze
    monatsmiete: float = 0.0


@dataclass
class Auftrag:
    """Ein Kundenauftrag."""
    id: str
    kunde: str
    methode_id: str
    proben: int
    preis: float                    # vereinbarter 100%-Erloes
    deadline_tag: int               # Spieltag, an dem faellig
    mindestqualitaet: float = 0.0
    # Laufzeitfelder:
    status: str = "offen"           # "offen" | "laufend" | "fertig" | "storniert"
    geraet_id: Optional[str] = None
    mitarbeiter_id: Optional[str] = None
    proben_erledigt: int = 0
    premium_reagenzien: bool = False
    ergebnis_qualitaet: Optional[float] = None
    ergebnis_erloes: Optional[float] = None
    abgeschlossen_tag: Optional[int] = None


@dataclass
class Lagerposten:
    """Bestand eines Reagenz im Lager."""
    reagenz_id: str
    menge: float


# ---------------------------------------------------------------------------
# Gesamter Spielstand
# ---------------------------------------------------------------------------

@dataclass
class Spielstand:
    tag: int = 1
    kapital: float = 0.0
    ruf: int = 0
    tage_insolvent: int = 0
    geraete: List[Geraet] = field(default_factory=list)
    mitarbeiter: List[Mitarbeiter] = field(default_factory=list)
    bereiche: List[Bereich] = field(default_factory=list)
    lager: List[Lagerposten] = field(default_factory=list)
    markt: List[Auftrag] = field(default_factory=list)      # verfuegbare Auftraege
    auftraege: List[Auftrag] = field(default_factory=list)  # angenommene Auftraege
    methoden_optimierung: Dict[str, int] = field(default_factory=dict)  # methode_id -> level
    log: List[str] = field(default_factory=list)
    game_over: bool = False

    # ---- Serialisierung -------------------------------------------------
    def to_dict(self) -> dict:
        d = asdict(self)
        return d

    @classmethod
    def from_dict(cls, d: dict) -> "Spielstand":
        return cls(
            tag=d.get("tag", 1),
            kapital=d.get("kapital", 0.0),
            ruf=d.get("ruf", 0),
            tage_insolvent=d.get("tage_insolvent", 0),
            geraete=[Geraet(**g) for g in d.get("geraete", [])],
            mitarbeiter=[Mitarbeiter(**m) for m in d.get("mitarbeiter", [])],
            bereiche=[Bereich(**b) for b in d.get("bereiche", [])],
            lager=[Lagerposten(**l) for l in d.get("lager", [])],
            markt=[Auftrag(**a) for a in d.get("markt", [])],
            auftraege=[Auftrag(**a) for a in d.get("auftraege", [])],
            methoden_optimierung=d.get("methoden_optimierung", {}),
            log=d.get("log", []),
            game_over=d.get("game_over", False),
        )
