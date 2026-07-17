"""Spiel-Engine: Aufbau eines neuen Spiels, Aktionen und Tages-Tick.

Die Engine kapselt die gesamte Regel-Logik und ist bewusst UI-unabhaengig,
damit sie auch headless getestet werden kann (siehe selftest.py).
"""

from __future__ import annotations

import random
from typing import List, Optional

from . import balancing as bal
from . import catalog as cat
from .models import (
    Spielstand, Geraet, Mitarbeiter, Bereich, Auftrag, Lagerposten,
)


# ---------------------------------------------------------------------------
# Hilfen
# ---------------------------------------------------------------------------
_id_zaehler = {"wert": 0}


def _neue_id(prefix: str) -> str:
    _id_zaehler["wert"] += 1
    return f"{prefix}{_id_zaehler['wert']:04d}"


class Engine:
    """Kapselt einen Spielstand und die darauf ausfuehrbaren Aktionen."""

    def __init__(self, stand: Spielstand, rng: Optional[random.Random] = None):
        self.stand = stand
        self.rng = rng or random.Random()

    # -- Log --------------------------------------------------------------
    def log(self, text: str) -> None:
        self.stand.log.append(f"Tag {self.stand.tag}: {text}")
        # Log nicht unbegrenzt wachsen lassen
        if len(self.stand.log) > 500:
            self.stand.log = self.stand.log[-500:]

    # ------------------------------------------------------------------
    # Neues Spiel
    # ------------------------------------------------------------------
    @classmethod
    def neues_spiel(cls, seed: Optional[int] = None) -> "Engine":
        rng = random.Random(seed)
        stand = Spielstand(
            tag=1,
            kapital=bal.STARTKAPITAL,
            ruf=bal.START_RUF,
        )
        eng = cls(stand, rng)

        # Startbereich
        b = cat.BEREICHE_KATALOG["start"]
        stand.bereiche.append(Bereich(id="start", name=b["name"], slots=b["slots"],
                                      monatsmiete=b["monatsmiete"]))

        # Startgeraete: einfacher Aufschluss + einfaches ICP-OES
        eng._geraet_hinzufuegen("auf_basic", "start", kostenlos=True)
        eng._geraet_hinzufuegen("icpoes_basic", "start", kostenlos=True)

        # Startpersonal
        stand.mitarbeiter.append(Mitarbeiter(
            id=_neue_id("mit"), name="Alex Berger", rolle="Analytiker",
            skill=3, spezialisierung="ICP-OES", gehalt=160))
        stand.mitarbeiter.append(Mitarbeiter(
            id=_neue_id("mit"), name="Sam Weiss", rolle="Laborant",
            skill=1, gehalt=110))

        # Start-Lager
        for rid, menge in [("hno3", 2000), ("hcl", 1000), ("argon", 3000),
                           ("kalstd", 200)]:
            stand.lager.append(Lagerposten(reagenz_id=rid, menge=menge))

        # Erste Auftraege im Markt
        eng._markt_auffuellen(anzahl=4)
        eng.log("Neues Labor gegruendet. Viel Erfolg!")
        return eng

    # ------------------------------------------------------------------
    # Lager-Helfer
    # ------------------------------------------------------------------
    def _lagerposten(self, reagenz_id: str) -> Lagerposten:
        for p in self.stand.lager:
            if p.reagenz_id == reagenz_id:
                return p
        p = Lagerposten(reagenz_id=reagenz_id, menge=0.0)
        self.stand.lager.append(p)
        return p

    def bestand(self, reagenz_id: str) -> float:
        return self._lagerposten(reagenz_id).menge

    def reagenzien_kaufen(self, reagenz_id: str, menge: float) -> bool:
        r = cat.reagenz(reagenz_id)
        kosten = r.preis_pro_einheit * menge
        if kosten > self.stand.kapital:
            self.log(f"Kauf {r.name} fehlgeschlagen: zu wenig Kapital.")
            return False
        self.stand.kapital -= kosten
        self._lagerposten(reagenz_id).menge += menge
        self.log(f"{menge:g} {r.einheit} {r.name} gekauft ({kosten:.0f} EUR).")
        return True

    # ------------------------------------------------------------------
    # Geraete
    # ------------------------------------------------------------------
    def _freie_slots(self, bereich_id: str) -> int:
        bereich = next((b for b in self.stand.bereiche if b.id == bereich_id), None)
        if not bereich:
            return 0
        belegt = sum(1 for g in self.stand.geraete if g.bereich_id == bereich_id)
        return bereich.slots - belegt

    def _geraet_hinzufuegen(self, modell_id: str, bereich_id: str,
                            kostenlos: bool = False) -> Optional[Geraet]:
        modell = cat.geraet_modell(modell_id)
        if self._freie_slots(bereich_id) <= 0:
            self.log(f"Kein freier Platz fuer {modell.name} in Bereich {bereich_id}.")
            return None
        if not kostenlos:
            if modell.preis > self.stand.kapital:
                self.log(f"Kauf {modell.name} fehlgeschlagen: zu wenig Kapital.")
                return None
            self.stand.kapital -= modell.preis
            self.log(f"{modell.name} gekauft ({modell.preis:.0f} EUR).")
        g = Geraet(instanz_id=_neue_id("ger"), modell_id=modell_id,
                   typ=modell.typ, bereich_id=bereich_id)
        self.stand.geraete.append(g)
        return g

    def geraet_kaufen(self, modell_id: str, bereich_id: str) -> Optional[Geraet]:
        return self._geraet_hinzufuegen(modell_id, bereich_id, kostenlos=False)

    def geraet_reparieren(self, instanz_id: str) -> bool:
        g = self._geraet(instanz_id)
        if not g or g.status != "defekt":
            return False
        modell = cat.geraet_modell(g.modell_id)
        if modell.reparaturkosten > self.stand.kapital:
            self.log("Reparatur nicht bezahlbar.")
            return False
        self.stand.kapital -= modell.reparaturkosten
        g.status = "wartung"
        g.reparatur_verbleibend = modell.reparaturdauer_tage
        self.log(f"Reparatur {modell.name} beauftragt ({modell.reparaturkosten:.0f} EUR, "
                 f"{modell.reparaturdauer_tage} Tage).")
        return True

    def _geraet(self, instanz_id: str) -> Optional[Geraet]:
        return next((g for g in self.stand.geraete if g.instanz_id == instanz_id), None)

    # ------------------------------------------------------------------
    # Personal
    # ------------------------------------------------------------------
    def mitarbeiter_einstellen(self, name: str, rolle: str, skill: int,
                               gehalt: float, spezialisierung: Optional[str] = None) -> Mitarbeiter:
        m = Mitarbeiter(id=_neue_id("mit"), name=name, rolle=rolle, skill=skill,
                        gehalt=gehalt, spezialisierung=spezialisierung)
        self.stand.mitarbeiter.append(m)
        self.log(f"{name} ({rolle}, Skill {skill}) eingestellt.")
        return m

    def mitarbeiter_schulen(self, mitarbeiter_id: str, kosten: float = 2000,
                            dauer_tage: int = 3) -> bool:
        m = next((x for x in self.stand.mitarbeiter if x.id == mitarbeiter_id), None)
        if not m or m.in_schulung_tage > 0:
            return False
        if kosten > self.stand.kapital:
            self.log("Schulung nicht bezahlbar.")
            return False
        self.stand.kapital -= kosten
        m.in_schulung_tage = dauer_tage
        self.log(f"{m.name} in Schulung ({dauer_tage} Tage, {kosten:.0f} EUR).")
        return True

    # ------------------------------------------------------------------
    # Bereiche / Ausbau
    # ------------------------------------------------------------------
    def bereich_bauen(self, katalog_id: str) -> bool:
        if any(b.id == katalog_id for b in self.stand.bereiche):
            return False
        info = cat.BEREICHE_KATALOG.get(katalog_id)
        if not info or info["baukosten"] > self.stand.kapital:
            self.log("Bereich nicht bezahlbar.")
            return False
        self.stand.kapital -= info["baukosten"]
        self.stand.bereiche.append(Bereich(id=katalog_id, name=info["name"],
                                           slots=info["slots"],
                                           monatsmiete=info["monatsmiete"]))
        self.log(f"Bereich '{info['name']}' gebaut ({info['baukosten']:.0f} EUR).")
        return True

    # ------------------------------------------------------------------
    # Methodenoptimierung
    # ------------------------------------------------------------------
    def methode_optimieren(self, methode_id: str, kosten: float = 3000) -> bool:
        if kosten > self.stand.kapital:
            self.log("Optimierung nicht bezahlbar.")
            return False
        self.stand.kapital -= kosten
        level = self.stand.methoden_optimierung.get(methode_id, 0) + 1
        self.stand.methoden_optimierung[methode_id] = level
        self.log(f"Methode '{cat.methode(methode_id).name}' optimiert -> Level {level}.")
        return True

    # ------------------------------------------------------------------
    # Auftrags-Markt
    # ------------------------------------------------------------------
    def _markt_auffuellen(self, anzahl: int = 1) -> None:
        kunden = ["Umweltamt", "PharmaTech", "AquaLabor", "FoodControl",
                  "GeoMinerals", "MediCare", "Stadtwerke", "AgriChem"]
        methoden_ids = list(cat.METHODEN.keys())
        for _ in range(anzahl):
            mid = self.rng.choice(methoden_ids)
            m = cat.methode(mid)
            proben = self.rng.randint(5, 40)
            # Preis grob an Aufwand koppeln
            basis = (m.basiszeit_min * 2.5 + 40) * proben
            preis = round(basis * self.rng.uniform(0.85, 1.3), -1)
            deadline = self.stand.tag + self.rng.randint(4, 14)
            mindest = self.rng.choice([0, 0, 0, 80, 100])
            self.stand.markt.append(Auftrag(
                id=_neue_id("auf"), kunde=self.rng.choice(kunden),
                methode_id=mid, proben=proben, preis=preis,
                deadline_tag=deadline, mindestqualitaet=mindest))

    def auftrag_annehmen(self, auftrag_id: str) -> Optional[Auftrag]:
        a = next((x for x in self.stand.markt if x.id == auftrag_id), None)
        if not a:
            return None
        self.stand.markt.remove(a)
        a.status = "offen"  # angenommen, aber noch nicht eingeplant
        self.stand.auftraege.append(a)
        self.log(f"Auftrag {a.id} ({cat.methode(a.methode_id).name}, "
                 f"{a.proben} Proben) angenommen.")
        return a

    def auftrag_einplanen(self, auftrag_id: str, geraet_id: str,
                          mitarbeiter_id: str, premium: bool = False) -> bool:
        a = next((x for x in self.stand.auftraege if x.id == auftrag_id), None)
        g = self._geraet(geraet_id)
        m = next((x for x in self.stand.mitarbeiter if x.id == mitarbeiter_id), None)
        if not (a and g and m) or a.status not in ("offen",):
            return False
        methode = cat.methode(a.methode_id)
        if g.typ != methode.geraetetyp:
            self.log(f"Geraet passt nicht zur Methode ({g.typ} != {methode.geraetetyp}).")
            return False
        a.geraet_id = geraet_id
        a.mitarbeiter_id = mitarbeiter_id
        a.premium_reagenzien = premium
        a.status = "laufend"
        self.log(f"Auftrag {a.id} eingeplant auf {g.instanz_id} / {m.name}.")
        return True

    # ------------------------------------------------------------------
    # TAGES-TICK
    # ------------------------------------------------------------------
    def tag_weiter(self) -> None:
        if self.stand.game_over:
            return
        self.stand.tag += 1

        self._reparaturen_fortschreiten()
        self._schulungen_fortschreiten()
        self._jobs_verarbeiten()
        self._ausfaelle_wuerfeln()
        self._faellige_auftraege_abrechnen()
        self._fixkosten_abziehen()
        self._markt_pflegen()
        self._insolvenz_pruefen()

    # -- Teilschritte -----------------------------------------------------
    def _reparaturen_fortschreiten(self) -> None:
        for g in self.stand.geraete:
            if g.status == "wartung" and g.reparatur_verbleibend > 0:
                g.reparatur_verbleibend -= 1
                if g.reparatur_verbleibend <= 0:
                    g.status = "bereit"
                    g.zustand = 100.0
                    self.log(f"Geraet {g.instanz_id} repariert und wieder bereit.")

    def _schulungen_fortschreiten(self) -> None:
        for m in self.stand.mitarbeiter:
            if m.in_schulung_tage > 0:
                m.in_schulung_tage -= 1
                if m.in_schulung_tage <= 0:
                    m.skill += 1
                    self.log(f"{m.name} hat Schulung beendet -> Skill {m.skill}.")

    def _schulung_level(self, mitarbeiter_id: Optional[str]) -> int:
        m = next((x for x in self.stand.mitarbeiter if x.id == mitarbeiter_id), None)
        return m.skill if m else 0

    def _jobs_verarbeiten(self) -> None:
        """Fuer jeden laufenden Auftrag: so viele Proben wie an einem Tag moeglich."""
        minuten_pro_tag = 8 * 60  # eine Schicht
        for a in self.stand.auftraege:
            if a.status != "laufend":
                continue
            g = self._geraet(a.geraet_id)
            if not g or g.status != "bereit":
                continue  # Geraet defekt/in Wartung -> Job pausiert
            methode = cat.methode(a.methode_id)
            opt = self.stand.methoden_optimierung.get(a.methode_id, 0)
            skill = self._schulung_level(a.mitarbeiter_id)
            modell = cat.geraet_modell(g.modell_id)

            zeit_pro_probe = bal.analysenzeit_pro_probe(
                methode.basiszeit_min, modell.tempo_faktor, skill, opt)
            if zeit_pro_probe <= 0:
                continue
            moeglich = int(minuten_pro_tag / zeit_pro_probe)
            rest = a.proben - a.proben_erledigt
            heute = max(0, min(moeglich, rest))

            # Reagenzien pruefen/verbrauchen (begrenzt heute ggf. weiter)
            heute = self._reagenzien_verbrauchen(a, methode, modell, skill, opt, heute)
            if heute <= 0:
                continue

            a.proben_erledigt += heute
            # Verschleiss
            g.zustand = max(0.0, g.zustand - heute * bal.ZUSTAND_VERSCHLEISS_PRO_PROBE)

            if a.proben_erledigt >= a.proben:
                self._auftrag_fertigstellen(a, g, modell, skill, opt)

    def _reagenzien_verbrauchen(self, a: Auftrag, methode, modell, skill, opt,
                                anzahl_proben: int) -> int:
        """Verbraucht Reagenzien fuer bis zu anzahl_proben; gibt tatsaechlich
        moegliche Probenzahl zurueck (limitiert durch Lagerbestand)."""
        if anzahl_proben <= 0:
            return 0
        # Wieviele Proben decken die Bestaende maximal?
        machbar = anzahl_proben
        for rid, basis in methode.reagenzien.items():
            pro_probe = bal.verbrauch_pro_probe(basis, modell.verbrauchs_faktor, skill, opt)
            if pro_probe <= 0:
                continue
            moeglich = int(self.bestand(rid) / pro_probe)
            machbar = min(machbar, moeglich)
        if machbar <= 0:
            self.log(f"Auftrag {a.id} pausiert: Reagenzien fehlen.")
            return 0
        # tatsaechlich abziehen
        for rid, basis in methode.reagenzien.items():
            pro_probe = bal.verbrauch_pro_probe(basis, modell.verbrauchs_faktor, skill, opt)
            self._lagerposten(rid).menge -= pro_probe * machbar
        return machbar

    def _auftrag_fertigstellen(self, a: Auftrag, g: Geraet, modell, skill, opt) -> None:
        ueberlast = self._ist_ueberlastet()
        q = bal.berechne_qualitaet(
            qualitaets_faktor=modell.qualitaets_faktor * cat.methode(a.methode_id).basisqualitaet_faktor,
            skill_level=skill, optimierung_level=opt,
            premium_reagenzien=a.premium_reagenzien,
            ueberlast=ueberlast, zustand=g.zustand)
        a.ergebnis_qualitaet = q
        a.status = "fertig"
        self.log(f"Auftrag {a.id} fertig: Qualitaet {q:.0f}. Warten auf Abrechnung.")

    def _ist_ueberlastet(self) -> bool:
        laufend = sum(1 for a in self.stand.auftraege if a.status == "laufend")
        # mehr laufende Jobs als (verfuegbare) Mitarbeiter -> Ueberlast
        verfuegbar = sum(1 for m in self.stand.mitarbeiter if m.in_schulung_tage <= 0)
        return laufend > max(1, verfuegbar)

    def _ausfaelle_wuerfeln(self) -> None:
        for g in self.stand.geraete:
            if g.status != "bereit":
                continue
            modell = cat.geraet_modell(g.modell_id)
            p = bal.ausfall_wahrscheinlichkeit(modell.zuverlaessigkeit, g.zustand)
            if self.rng.random() < p:
                if self.rng.random() < bal.TOTALAUSFALL_ANTEIL:
                    # Totalausfall -> Geraet verloren
                    self.stand.geraete.remove(g)
                    # laufende Jobs auf diesem Geraet entkoppeln
                    for a in self.stand.auftraege:
                        if a.geraet_id == g.instanz_id and a.status == "laufend":
                            a.status = "offen"
                            a.geraet_id = None
                    self.log(f"TOTALAUSFALL: {modell.name} ({g.instanz_id}) ist irreparabel "
                             f"defekt und muss neu angeschafft werden!")
                else:
                    g.status = "defekt"
                    self.log(f"Geraet {modell.name} ({g.instanz_id}) ist defekt. "
                             f"Reparatur noetig.")

    def _faellige_auftraege_abrechnen(self) -> None:
        for a in list(self.stand.auftraege):
            if a.status == "fertig":
                tage_zu_spaet = max(0, self.stand.tag - a.deadline_tag)
                q = a.ergebnis_qualitaet or 0.0
                if q < a.mindestqualitaet:
                    # Kunde lehnt ab
                    a.ergebnis_erloes = 0.0
                    a.status = "storniert"
                    self.stand.ruf = max(0, self.stand.ruf - bal.RUF_VERLUST_STORNO)
                    self.log(f"Auftrag {a.id} abgelehnt (Q {q:.0f} < Mindest "
                             f"{a.mindestqualitaet:.0f}). Reputationsschaden.")
                else:
                    erloes = bal.berechne_erloes(a.preis, q, tage_zu_spaet)
                    a.ergebnis_erloes = erloes
                    self.stand.kapital += erloes
                    a.abgeschlossen_tag = self.stand.tag
                    a.status = "abgerechnet"
                    if tage_zu_spaet > 0:
                        self.stand.ruf = max(0, self.stand.ruf - bal.RUF_VERLUST_PRO_DEADLINE)
                    if q >= 100:
                        self.stand.ruf = min(100, self.stand.ruf + bal.RUF_GEWINN_PRO_GUTEM_AUFTRAG)
                    self.log(f"Auftrag {a.id} abgerechnet: {erloes:.0f} EUR "
                             f"(Q {q:.0f}, {tage_zu_spaet} Tage zu spaet).")
            elif a.status in ("offen", "laufend") and self.stand.tag > a.deadline_tag + 5:
                # deutlich ueberfaellig und nicht fertig -> Storno
                a.status = "storniert"
                self.stand.ruf = max(0, self.stand.ruf - bal.RUF_VERLUST_STORNO)
                self.log(f"Auftrag {a.id} storniert (Deadline weit ueberschritten).")

    def _fixkosten_abziehen(self) -> None:
        gehaelter = sum(m.gehalt for m in self.stand.mitarbeiter)
        wartung = sum(cat.geraet_modell(g.modell_id).wartungskosten
                      for g in self.stand.geraete)
        # Miete anteilig pro Tag (Monatsmiete / 30)
        miete = sum(b.monatsmiete for b in self.stand.bereiche) / 30.0
        gesamt = gehaelter + wartung + miete
        self.stand.kapital -= gesamt

    def _markt_pflegen(self) -> None:
        # abgelaufene Marktauftraege entfernen
        self.stand.markt = [a for a in self.stand.markt
                            if a.deadline_tag > self.stand.tag]
        # gelegentlich neue Auftraege (mehr bei hohem Ruf)
        if self.rng.random() < 0.5 + self.stand.ruf / 300.0:
            self._markt_auffuellen(anzahl=self.rng.randint(1, 3))

    def _insolvenz_pruefen(self) -> None:
        if self.stand.kapital < 0:
            self.stand.tage_insolvent += 1
            if self.stand.tage_insolvent >= bal.INSOLVENZ_TOLERANZ_TAGE:
                self.stand.game_over = True
                self.log("INSOLVENZ! Das Labor ist zahlungsunfaehig. Game Over.")
        else:
            self.stand.tage_insolvent = 0
