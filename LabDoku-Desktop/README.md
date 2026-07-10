# LabDoku Desktop

Ein **Labor-Dokumentenmanagementsystem (DMS)** als lokale Windows-Desktop-App.
Portierung der Web-App [LabDoku](https://github.com/michaelkrinningersg-coder/LabDoku)
(React/Express) auf die bewährte **Tkinter-Architektur** von MessKomplize –
eine portable Anwendung, die ihre Daten neben sich in einer SQLite-Datei ablegt
und **ohne Installation, ohne Server und ohne Internet** läuft.

Gedacht für die kontrollierte Lenkung von Qualitätsdokumenten im Labor
(SOPs, Arbeitsanweisungen, QM-Dokumente) mit Freigabe-Workflow,
revisionssicherer Versionierung, Lesebestätigungen und unveränderlichem
Audit-Trail (angelehnt an GLP / FDA 21 CFR Part 11).

---

## Funktionsumfang

| Bereich | Funktionen |
|---|---|
| **Dokumente** | Registrieren mit PDF-Upload, Kategorie, Tags, Verantwortlichem, Pflichtlesern |
| **Versionierung** | Neue Version hochladen; genau **eine aktive Version**; alte Versionen bleiben revisionssicher erhalten |
| **Freigabe-Workflow** | Entwurf → In Prüfung → Freigegeben → Archiviert (mit Ablehnen/Entsperren) |
| **Periodische Review** | Automatische Berechnung des nächsten Prüfdatums; „Prüfung ohne Änderung" bestätigen; Überfälligkeits-Erkennung |
| **Lesebestätigungen** | Schulungsnachweis pro Pflichtleser **und Version** (neue Version = erneute Bestätigung nötig) |
| **Rollen** | *Mitarbeiter* (eingeschränkt) und *Laborleitung* (Vollzugriff) |
| **Audit-Trail** | Unveränderliches Protokoll aller Aktionen; CSV-Export |
| **Dashboard** | Kennzahlen, überfällige Reviews, ungelesene Pflicht-SOPs, neueste Updates, Kategorien |
| **Admin-Panel** | Stammdaten (Kategorien, Tags, Prüfintervalle) und Benutzerverwaltung |

---

## Schnellstart (Entwicklung)

Voraussetzung: Eine offizielle **Python-Installation ab 3.9** (unter Windows ist
`tkinter` dort bereits enthalten – nichts weiter zu installieren).

```bash
python labdoku.py
```

Beim ersten Start werden automatisch angelegt:
* die Datenbank `data/labdoku.db`
* der Upload-Ordner `data/uploads/`
* drei Beispiel-Benutzer (siehe unten)

### Anmeldung
Wie im Web-Original erfolgt die Anmeldung **ohne Passwort** durch Auswahl eines
Benutzers (Komfort-Login für den lokalen Laborbetrieb, keine kryptografische
Sicherheit). Vorangelegte Konten:

| Benutzer | Rolle |
|---|---|
| Administrator | Laborleitung |
| Michael Krinninger | Laborleitung |
| Amadou | Mitarbeiter |

---

## Windows-.exe bauen

Eine einzelne portable `LabDoku.exe` entsteht per PyInstaller:

```bash
pip install -r requirements.txt
pyinstaller --onefile --windowed --name LabDoku --icon=Icon.ico ^
  --add-data "Icon.png;." --add-data "Icon.ico;." labdoku.py
```

Alternativ baut der GitHub-Actions-Workflow
`.github/workflows/build-labdoku.yml` die EXE automatisch bei jedem Push und
stellt sie als Download-Artefakt bereit.

Die fertige `LabDoku.exe` kann einfach in einen Ordner kopiert und gestartet
werden – sie legt `data/` und `backup/` **neben sich** an.

---

## Datenablage & Mehrplatzbetrieb

Alle Daten liegen portabel neben der Anwendung:

```
LabDoku.exe  (oder labdoku.py)
├── data/
│   ├── labdoku.db          ← SQLite-Datenbank (alle Metadaten, Workflow, Audit)
│   └── uploads/            ← die hochgeladenen PDF-Dateien
└── backup/
    ├── labdoku_settings.json   ← Einstellungen
    └── audit_export_*.csv      ← optionale Exporte
```

**Für wenige Nutzer im gemeinsamen Labornetzwerk:** In
`backup/labdoku_settings.json` das Feld `data_dir` auf ein gemeinsames
Netzlaufwerk setzen, damit alle Arbeitsplätze auf dieselbe Datenbank zugreifen:

```json
{
  "data_dir": "\\\\SERVER\\Labor\\LabDoku\\data"
}
```

> Hinweis: SQLite ist für wenige gleichzeitige Nutzer bei überwiegend lesendem
> Zugriff gut geeignet (die App setzt `busy_timeout` für kurze Schreibsperren).
> Bei vielen parallelen Schreibzugriffen oder mehreren Standorten wäre ein
> echter Datenbankserver (z. B. PostgreSQL) die robustere Wahl – die
> Datenschicht (`db.py`) ist dafür bewusst gekapselt und ließe sich umstellen.

---

## Architektur (als Vorlage für weitere Apps)

Die App folgt demselben Muster wie MessKomplize und ist bewusst in klar
getrennte Bausteine zerlegt, damit sie als **Blaupause für weitere kleine
Labor-Desktop-Tools** dienen kann:

| Datei | Verantwortung | Wiederverwendbar? |
|---|---|---|
| `widgets.py` | `RoundedButton`, `ToolTip`, Icon-Handling, zentrales Farb-/Stilschema | **Ja, 1:1** – die gemeinsame „Handschrift" aller Apps |
| `config.py` | Automatische `runtime_dir`-Erkennung (Skript vs. .exe), Pfade, Einstellungen als JSON, Aufräumen alter Dateien | **Ja, generisch** |
| `db.py` | Komplette Persistenz + Fachlogik auf SQLite; **keinerlei GUI-Abhängigkeit** → eigenständig testbar | Muster übertragbar |
| `labdoku.py` | Die GUI: Login, Header, Tab-Navigation, alle Ansichten | fachspezifisch |

Grundprinzipien dieser Architektur:
1. **Portabel & serverlos** – die App legt alles neben sich ab, kein Installer.
2. **Automatische Umgebungserkennung** – funktioniert identisch als `.py`-Skript
   und als gepackte `.exe` (`getattr(sys, "frozen", False)`).
3. **Fachlogik von der GUI getrennt** – `db.py` lässt sich ohne Bildschirm
   automatisiert testen (siehe `test_db.py`).
4. **Ein einheitliches Design-System** (`widgets.py`) sorgt für den gleichen
   Look über alle Apps hinweg.

### Neues Tool auf dieser Basis starten
`widgets.py` und `config.py` kopieren, in `db.py` das eigene Datenmodell
definieren und in einer neuen `main.py` die GUI mit denselben Bausteinen
aufbauen.

---

## Tests

```bash
python test_db.py        # End-to-End-Test der Datenschicht (ohne GUI)
```

Der Test prüft Seed-Daten, Sichtbarkeitsregeln, den kompletten Workflow,
Versionierung, Lesebestätigungen, Löschschutz und den Audit-Trail.

---

## Unterschiede zum Web-Original (bewusst)

* **SQLite statt JSON-Datei** als Datenbank (robuster, mehrplatzfähiger).
* **PDF-Anzeige extern** – Dokumente öffnen im Standard-PDF-Programm des PCs
  (statt einer simulierten HTML-Vorschau).
* Nicht übernommen wurde ungenutzter Boilerplate-Code des Originals
  (Gemini/KI-Anbindung, DOCX-Extraktion, tote `document_types`/`subcategories`).
