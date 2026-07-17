# Labor-Tycoon 🧪

Eine Wirtschaftssimulation: Baue ein analytisches Labor auf, nimm Kundenaufträge
an, kaufe Geräte, stelle Personal ein, verwalte Reagenzien — und balanciere
**Qualität gegen Kosten gegen Zeit**.

> Genre: Manager/Tycoon (Vorbilder: Pizza Connection, Der Planer, Transport Tycoon)
> Tech-Stack: Python 3 + tkinter (analog **MessKomplize** und **LabDoku**)

## Schnellstart

```bash
cd Labor-Tycoon
python main.py            # startet die GUI
python main.py --selftest # spielt headless ein paar Runden (ohne GUI, für CI)
```

> Unter Linux ggf. tkinter nachinstallieren: `sudo apt install python3-tk`.
> Externe Abhängigkeiten gibt es keine (nur Standardbibliothek).

## Das Spielprinzip in Kürze

- **Aufträge** kommen von Kunden mit geforderter Methode, Probenzahl, Preis und
  Deadline.
- **Ergebnisqualität 0–200** bestimmt den Erlös:
  `Erlös = Preis × (Q/100)` — bei Q=100 voller Preis, Q=200 doppelt, Q=0 nichts.
- **Geräte** unterscheiden sich in Qualität, Reagenzienverbrauch, Tempo und
  Zuverlässigkeit. Premium-Geräte können *mehr* verbrauchen, liefern aber so hohe
  Qualität, dass sich der Bonus-Erlös lohnt.
- **Reagenzien** (Säuren, Gase, Standards) werden pro Probe verbraucht.
- **Schulung** und **Methodenoptimierung** senken Verbrauch & Analysenzeit und
  heben die Qualität.
- **Geräte fallen aus** — Reparatur kostet Geld und Zeit, Totalausfälle bedeuten
  Neuanschaffung.
- **Deadlines** verpassen kostet Erlös und Reputation.

## Projektstruktur

```
Labor-Tycoon/
├── main.py                     # Einstiegspunkt (GUI + --selftest)
├── GDD.md                      # Game Design Document (wächst mit uns)
├── requirements.txt
└── labor_tycoon/
    ├── balancing.py            # ZENTRALE Stellschrauben & Formeln
    ├── models.py               # Datenmodelle (dataclasses, JSON-serialisierbar)
    ├── catalog.py              # Stammdaten: Reagenzien, Methoden, Geräte, Bereiche
    ├── engine.py               # Spiellogik + Tages-Tick
    ├── persistence.py          # Speichern/Laden (JSON)
    ├── selftest.py             # Headless-Selbsttest
    └── ui/
        └── app.py              # tkinter-Oberfläche (Notebook mit Tabs)
```

## Nächste Schritte (siehe GDD, Abschnitt 8 & 9)

Der aktuelle Stand ist **M0 (Grundgerüst)**: Kernökonomie, Tick, Qualitäts-/
Erlösberechnung, Ausfälle, Save/Load und eine funktionsfähige UI stehen.
Als Nächstes bauen wir Spielbarkeit & Tiefe aus (Auftrags-Zuweisungs-Dialoge,
Reagenzien-Lieferzeiten, Reputation, Events). Die offenen Design-Fragen im GDD
(Zeittakt, Kalibrierung, Akkreditierung, Schwierigkeitsgrade) arbeiten wir
gemeinsam ab.
```
