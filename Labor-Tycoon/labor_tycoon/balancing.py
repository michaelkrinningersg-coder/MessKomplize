"""Zentrale Stellschrauben fuer das Balancing.

Alle spielbestimmenden Konstanten und Formeln liegen hier, damit wir beim
Feintuning nur an einer Stelle drehen muessen (siehe GDD, Abschnitt 4 & 9).
"""

from __future__ import annotations

# --- Startbedingungen ---
STARTKAPITAL = 50_000.0
START_RUF = 40                      # 0..100
INSOLVENZ_TOLERANZ_TAGE = 5        # so viele Tage darf Kapital < 0 sein

# --- Qualitaet / Erloes ---
QUALITAET_MIN = 0
QUALITAET_MAX = 200
QUALITAET_BASIS = 100.0            # entspricht "vollem" Erloes

# Bonus-Gewichte (fliessen in Q = 100 * geraet * (1 + summe_boni) ...)
SKILL_BONUS_PRO_LEVEL = 0.04      # je Skill-Punkt
OPTIMIERUNG_BONUS_PRO_LEVEL = 0.05
REAGENZ_PREMIUM_BONUS = 0.10      # Premium-Reagenzien

# Malusse
UEBERLAST_MALUS = 25.0            # Qualitaetsabzug bei Ueberlast
ZUSTAND_MALUS_FAKTOR = 0.5        # (100 - zustand) * faktor -> Abzug

# --- Deadlines ---
DEADLINE_MALUS_PRO_TAG = 0.10     # 10 % Erloesabzug je Tag Verspaetung

# --- Verbrauch / Zeit Reduktion ---
SCHULUNG_REDUKTION_PRO_LEVEL = 0.03   # senkt Zeit & Verbrauch
OPTIMIERUNG_REDUKTION_PRO_LEVEL = 0.04

# --- Geraete-Ausfaelle ---
AUSFALL_BASIS_WAHRSCHEINLICHKEIT = 0.02   # pro Tag bei perfektem Zustand
TOTALAUSFALL_ANTEIL = 0.10                # Anteil der Ausfaelle, die total sind
ZUSTAND_VERSCHLEISS_PRO_PROBE = 0.15      # Zustandsabbau je verarbeiteter Probe

# --- Reputation ---
RUF_GEWINN_PRO_GUTEM_AUFTRAG = 2
RUF_VERLUST_PRO_DEADLINE = 3
RUF_VERLUST_STORNO = 8


def clamp(wert: float, minimum: float, maximum: float) -> float:
    return max(minimum, min(maximum, wert))


def analysenzeit_pro_probe(basiszeit: float, tempo_faktor: float,
                           schulung_level: int, optimierung_level: int) -> float:
    """Minuten pro Probe (GDD 4)."""
    schulung = min(0.6, schulung_level * SCHULUNG_REDUKTION_PRO_LEVEL)
    opt = min(0.6, optimierung_level * OPTIMIERUNG_REDUKTION_PRO_LEVEL)
    return basiszeit * tempo_faktor * (1 - schulung) * (1 - opt)


def verbrauch_pro_probe(basisverbrauch: float, verbrauchs_faktor: float,
                        schulung_level: int, optimierung_level: int) -> float:
    """Reagenzienmenge pro Probe (GDD 4)."""
    schulung = min(0.6, schulung_level * SCHULUNG_REDUKTION_PRO_LEVEL)
    opt = min(0.6, optimierung_level * OPTIMIERUNG_REDUKTION_PRO_LEVEL)
    return basisverbrauch * verbrauchs_faktor * (1 - schulung) * (1 - opt)


def berechne_qualitaet(qualitaets_faktor: float, skill_level: int,
                       optimierung_level: int, premium_reagenzien: bool,
                       ueberlast: bool, zustand: float) -> float:
    """Ergebnisqualitaet 0..200 (GDD 3.2 / 4)."""
    boni = (skill_level * SKILL_BONUS_PRO_LEVEL
            + optimierung_level * OPTIMIERUNG_BONUS_PRO_LEVEL
            + (REAGENZ_PREMIUM_BONUS if premium_reagenzien else 0.0))
    q = QUALITAET_BASIS * qualitaets_faktor * (1 + boni)
    if ueberlast:
        q -= UEBERLAST_MALUS
    q -= (100 - zustand) * ZUSTAND_MALUS_FAKTOR
    return clamp(q, QUALITAET_MIN, QUALITAET_MAX)


def berechne_erloes(preis: float, qualitaet: float, tage_zu_spaet: int) -> float:
    """Erloes = Preis * clamp(Q/100,0,2) * deadline_faktor (GDD 4)."""
    q_faktor = clamp(qualitaet / 100.0, 0.0, 2.0)
    if tage_zu_spaet <= 0:
        deadline_faktor = 1.0
    else:
        deadline_faktor = max(0.0, 1 - DEADLINE_MALUS_PRO_TAG * tage_zu_spaet)
    return preis * q_faktor * deadline_faktor


def ausfall_wahrscheinlichkeit(zuverlaessigkeit: float, zustand: float) -> float:
    """Tagesausfallwahrscheinlichkeit eines Geraets (GDD 3.4)."""
    # schlechter Zustand & geringe Zuverlaessigkeit erhoehen das Risiko
    zustand_faktor = 1 + (100 - zustand) / 50.0
    return AUSFALL_BASIS_WAHRSCHEINLICHKEIT / max(0.1, zuverlaessigkeit) * zustand_faktor
