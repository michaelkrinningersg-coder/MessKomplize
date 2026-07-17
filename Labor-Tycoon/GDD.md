# Labor-Tycoon — Game Design Document (GDD)

> Arbeitsstand: v0.1 (Grundgerüst) · Genre: Wirtschaftssimulation / Manager-Tycoon
> Vorbilder: Pizza Connection, Der Planer, Transport Tycoon
> Tech-Stack: Python 3 + tkinter/ttk, JSON-Speicherstände (analog MessKomplize / LabDoku)

---

## 1. Vision / Elevator Pitch

Du baust ein analytisches Labor auf und führst es vom Ein-Personen-Betrieb zum
akkreditierten Auftragslabor. Kunden schicken Aufträge mit definierter Analytik,
Deadline und Budget. Du entscheidest, welche Methoden du anbietest, welche Geräte
du kaufst, wie viele Mitarbeiter du beschäftigst und wie du Reagenzien-, Personal-
und Wartungskosten gegen die erzielte **Ergebnisqualität** ausbalancierst.

Der zentrale Spannungsbogen: **Qualität vs. Kosten vs. Zeit.**
Billig, schnell und gut — zwei davon gehen immer, alle drei fast nie.

---

## 2. Core Gameplay Loop

```
        ┌──────────────────────────────────────────────────────────┐
        │                                                          │
        ▼                                                          │
  Aufträge annehmen ──► Job planen (Methode/Gerät/Personal) ──► Zeit läuft
   (Preis, Deadline)         │                                    │
        ▲                    │  Reagenzienverbrauch               │
        │                    │  Geräteauslastung/Ausfälle         ▼
        │                    └──────────────────────────► Messung pro Probe
   Reputation                                                     │
   & Geld                                                         ▼
        │                                              Qualität 0–200 berechnen
        └───────────── Erlös (× Qualität, − Deadline-Malus) ◄─────┘
```

Ein „Tick" ist standardmäßig **1 Tag**. Innerhalb eines Tages werden alle
laufenden Jobs weiterverarbeitet, Reagenzien verbraucht, Ausfälle gewürfelt und
fällige Zahlungen verbucht.

---

## 3. Kernmechaniken

### 3.1 Aufträge (Orders)
Jeder Auftrag hat:
- **Kunde** (mit eigener Anspruchshaltung / Reputation-Gewicht)
- **Geforderte Methode(n)** (z. B. Schwermetalle per ICP-MS)
- **Probenzahl** (Messung erfolgt *pro Probe*)
- **Vereinbarter Preis** (der „100 %"-Erlös — Basis für die Qualitätsskala)
- **Deadline** (in Tagen)
- **Mindestqualität** (optional; Kunde akzeptiert unter Schwelle nicht)

Der Spieler kann Preise beim Annehmen verhandeln/festlegen (höherer Preis =
höhere Erwartung → strengere Qualitätsbewertung, Ausbaustufe).

### 3.2 Qualität (0–200) — Herzstück
Für jeden abgeschlossenen Auftrag wird eine Ergebnisqualität `Q` berechnet:

| Q     | Bedeutung                                             |
|-------|-------------------------------------------------------|
| 0     | Ergebnis unbrauchbar → **kein Erlös**                 |
| 100   | Solide → **voller vereinbarter Erlös**                |
| 200   | Exzellent → **doppelter Erlös**                       |

**Erlös = Preis × (Q / 100)**, begrenzt auf 0 … 2× Preis.

`Q` ergibt sich additiv/multiplikativ aus:
- **Gerätequalität** (Basis, herstellerabhängig) — teure Geräte anderer
  Hersteller heben die Basis deutlich
- **Mitarbeiter-Skill** (Erfahrung + Schulung)
- **Methoden-Optimierungslevel** (Ausbau der Methode)
- **Reagenzienqualität** (Standard vs. Premium-Chemikalien)
- **Malusse**: gehetzter Betrieb (Überlast), veraltetes/abgenutztes Gerät,
  fehlende Kalibrierung, Reagenzien fast leer

> Design-Reiz: Manche Premium-Geräte **erhöhen den Reagenzienverbrauch**, liefern
> aber eine so hohe Qualität, dass die Qualitätsschwelle für den Bonus-Erlös
> (Q > 100) sicher überschritten wird. Der Spieler wägt also ab:
> teurer im Betrieb, aber höhere Marge pro Auftrag.

### 3.3 Deadlines
- Rechtzeitig fertig → voller (qualitätsgewichteter) Erlös.
- Verspätet → **degressiver Malus** je Tag (z. B. −10 %/Tag) und
  **Reputationsverlust**.
- Stark verspätet / abgebrochen → Kunde storniert, Reputationsschaden,
  ggf. Vertragsstrafe.

### 3.4 Geräte (Equipment)
Gerätetypen decken die Analytik-Kette ab:
- **Vorbereitung** (z. B. Aufschluss/Digestion, Probenteilung)
- **Extraktion** (z. B. Fest-Flüssig, SPE)
- **Messung** (ICP-MS, ICP-OES, GC-MS, HPLC, IC, AAS, Titrator, Photometer)

Jedes Gerät hat Attribute:
- `qualitaets_faktor` — hebt/senkt Basisqualität
- `verbrauchs_faktor` — Reagenzienverbrauch (Premium kann > 1 sein!)
- `tempo_faktor` — Analysenzeit pro Probe
- `zuverlaessigkeit` — Ausfallwahrscheinlichkeit pro Tag
- `wartungskosten` / `reparaturkosten` / `reparaturdauer`
- `zustand` (0–100, sinkt mit Nutzung/Alter)

**Ausfälle:** Pro Tag wird abhängig von Zustand & Zuverlässigkeit ein Ausfall
gewürfelt. Folgen:
- **Defekt** → Ausfallzeit, Reparatur kostet Geld + Zeit; Reparatur muss
  „kommen" (Techniker-Anfahrt = Vorlaufzeit).
- **Totalausfall** → Gerät ist verloren, muss neu angeschafft werden.

Vorbeugende Wartung senkt die Ausfallrate (Kostentreiber vs. Risiko).

### 3.5 Reagenzien & Verbrauchsmaterial
- **Säuren** (HNO₃, HCl, …), **Gase** (Argon, Helium), Lösungsmittel,
  Kalibrierstandards, Verbrauchsmaterial.
- Jedes **Verfahren** hat einen definierten Reagenzien-**Verbrauch pro Probe**.
- Realer Verbrauch = Basisverbrauch × `verbrauchs_faktor(Gerät)`
  × (1 − Schulungsreduktion) × (1 − Methodenoptimierung).
- Leerer Lagerbestand → Job stoppt, bis nachgekauft wird (Lieferzeit).

### 3.6 Personal (Employees)
- Rollen: Laborant, Techniker, Analytiker, Laborleitung.
- Attribute: `skill`, `spezialisierung` (Methodenaffinität), `gehalt`, `moral`.
- **Schulung** kostet Geld + Zeit, erhöht Skill →
  - senkt Reagenzienverbrauch
  - erhöht Qualität
  - verkürzt Analysenzeit
- Überlastung senkt Moral → mehr Fehler (Qualitätsmalus) und Fluktuation.

### 3.7 Labor-Ausbau (Bereiche/Räume)
- Das Labor besteht aus **Bereichen** (Slots) für Geräte.
- Neue Bereiche kosten Geld (Bau/Miete) und schalten Kapazität frei
  (mehr Geräte, mehr parallele Jobs).
- Spätere Ausbaustufen: Reinraum, Spurenanalytik-Bereich, Lager, Büro.

### 3.8 Methodenoptimierung & Forschung
- Jede Methode hat ein **Optimierungslevel** (0…N).
- Investition in Optimierung (Geld + Zeit):
  - senkt Analysenzeit pro Probe
  - senkt Reagenzienverbrauch
  - hebt Basisqualität
- „Skill-Baum light": Freischalten neuer Methoden / Akkreditierungen.

---

## 4. Ökonomie-Modell (Formeln, v0.1)

**Analysenzeit pro Probe:**
```
t = methode.basiszeit × geraet.tempo_faktor
      × (1 − schulungs_reduktion) × (1 − optimierungs_reduktion)
```

**Reagenzienverbrauch pro Probe & Reagenz:**
```
v = methode.basisverbrauch × geraet.verbrauchs_faktor
      × (1 − schulungs_reduktion) × (1 − optimierungs_reduktion)
```

**Qualität pro Probe (dann gemittelt über den Auftrag):**
```
Q = clamp(
      100
      × geraet.qualitaets_faktor
      × (1 + skill_bonus + optimierungs_bonus + reagenz_bonus)
      − ueberlast_malus − zustand_malus,
      0, 200)
```

**Erlös eines Auftrags:**
```
erloes = preis × clamp(Q/100, 0, 2) × deadline_faktor
deadline_faktor = 1.0                      wenn rechtzeitig
                = max(0, 1 − 0.1 × tage_zu_spaet)   sonst
```

> Diese Formeln sind bewusst als **Stellschrauben** ausgelegt und liegen zentral
> in `labor_tycoon/balancing.py`, damit wir sie beim Balancing schnell drehen können.

---

## 5. Reputation
- Globaler Ruf (0–100) beeinflusst Auftragsvolumen, Preisspielraum und
  Kundenanspruch.
- Steigt durch Qualität über Erwartung + eingehaltene Deadlines.
- Sinkt durch Deadline-Verstöße, Stornos, Ausschuss (Q niedrig).

---

## 6. Fail-States & Endbedingungen
- **Insolvenz**: Kapital < 0 über X Tage → Game Over.
- Sandbox/Endless-Modus ohne harte Niederlage (für entspanntes Aufbauen).
- Optional: Kampagnen-Ziele („erreiche Ruf 80", „Jahresumsatz X").

---

## 7. UI-Aufbau (tkinter, wie MessKomplize/LabDoku)
Hauptfenster mit `ttk.Notebook` (Tabs):
1. **Dashboard** — Datum, Kapital, Ruf, laufende Jobs, Kennzahlen, „Tag weiter".
2. **Aufträge** — Markt (verfügbare Aufträge) + eigene laufende/erledigte Jobs.
3. **Geräte** — Bestand, Zustand, Ausfälle, Reparatur, Katalog/Kauf.
4. **Personal** — Team, Schulung, Einstellen.
5. **Lager** — Reagenzien-Bestände, Nachkauf.
6. **Labor** — Bereiche/Ausbau, Methodenoptimierung.

Wiederverwendung der MessKomplize-Bausteine: `RoundedButton`, `ToolTip`,
Farbschema, Icon-Handling.

---

## 8. Roadmap (Vorschlag)
- **M0 — Grundgerüst (dieser Stand):** Datenmodelle, Katalog, Engine mit
  Tages-Tick, Qualitäts-/Erlösberechnung, Save/Load, lauffähige tkinter-UI.
- **M1 — Spielbarkeit:** Auftrags-Generator, Job-Zuweisung UI, Ausfälle &
  Reparatur-Flow, Reagenzien-Nachkauf mit Lieferzeit.
- **M2 — Tiefe:** Personal-Schulung, Methodenoptimierung, Labor-Ausbau,
  Reputation.
- **M3 — Feinschliff:** Balancing, Tutorial, Events (Kontrolle/Audit,
  Eilaufträge), Sound/Grafik, Highscore.

---

## 9. Offene Design-Fragen (für unsere gemeinsame Ausarbeitung)
1. **Zeittakt**: Tag als kleinste Einheit — reicht das, oder wollen wir
   Stunden/Schichten (mehr Mikromanagement)?
2. **Parallelität**: Wie viele Jobs pro Gerät gleichzeitig? (Aktuell: 1 Gerät =
   1 Job-Slot, Probenzahl bestimmt Dauer.)
3. **Kalibrierung**: Eigene Mechanik (regelmäßig nötig, kostet Standards) oder
   in „Wartung" gebündelt?
4. **Akkreditierung**: Als Gate für Premium-Kunden/Preise?
5. **Schwierigkeitsgrad**: Startkapital, Ausfallraten, Marktdruck als Presets?
6. **Zufallsevents**: Behördenaudit, Reagenzien-Preisschock, Großauftrag?

> Diese Fragen arbeiten wir iterativ ab — jede Antwort wird direkt zu Balancing-
> Werten oder neuen Mechaniken im Code.
