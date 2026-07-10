"""
LabDoku Desktop - Konfiguration, Pfade & Settings
=================================================

Uebernimmt das bewaehrte Muster aus MessKomplize:
  * runtime_dir erkennt automatisch, ob die App als .exe (PyInstaller)
    oder als Python-Skript laeuft, und legt alle Daten *neben* der
    Anwendung ab - portabel und ohne Installation.
  * Einstellungen liegen als JSON in backup/labdoku_settings.json.
  * Die eigentliche Datenbank + hochgeladene PDFs liegen in data/.

Verzeichnislayout (neben der App):
    data/labdoku.db          - SQLite-Datenbank
    data/uploads/            - hochgeladene PDF-Dateien
    backup/labdoku_settings.json  - Benutzereinstellungen
    backup/audit_export_*.csv     - optionale Exporte

Der data/-Pfad ist standardmaessig lokal, laesst sich aber ueber die
Einstellungen auf ein gemeinsames Netzlaufwerk umbiegen, damit mehrere
Arbeitsplaetze im Labor auf dieselbe Datenbank zugreifen.
"""

import os
import sys
import json
import glob
import time


def get_runtime_dir():
    """Ordner der Anwendung: bei .exe der Ordner der exe, sonst der
    Ordner dieses Skripts."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


class Config:
    """Haelt alle Pfade und die (persistenten) Benutzereinstellungen."""

    SETTINGS_FILENAME = "labdoku_settings.json"

    DEFAULTS = {
        # Ablageort der Daten. Leer = Standard (data/ neben der App).
        # Fuer den Mehrplatzbetrieb hier einen Netzwerkpfad eintragen,
        # z. B. "\\\\SERVER\\Labor\\LabDoku\\data".
        "data_dir": "",
        # Zuletzt angemeldeter Benutzer (Login-Komfort, keine Sicherheit).
        "last_user_email": "",
        # Automatisch alte Audit-CSV-Exporte (>90 Tage) aufraeumen.
        "clean_old_exports": True,
    }

    def __init__(self):
        self.runtime_dir = get_runtime_dir()
        self.settings_dir = os.path.join(self.runtime_dir, "backup")
        self.settings_path = os.path.join(self.settings_dir, self.SETTINGS_FILENAME)
        self.settings = dict(self.DEFAULTS)
        self.load()

    # --- Abgeleitete Pfade ------------------------------------------------
    @property
    def data_dir(self):
        custom = (self.settings.get("data_dir") or "").strip()
        if custom:
            return custom
        return os.path.join(self.runtime_dir, "data")

    @property
    def db_path(self):
        return os.path.join(self.data_dir, "labdoku.db")

    @property
    def uploads_dir(self):
        return os.path.join(self.data_dir, "uploads")

    def ensure_dirs(self):
        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(self.uploads_dir, exist_ok=True)
        os.makedirs(self.settings_dir, exist_ok=True)

    # --- Settings laden/speichern ----------------------------------------
    def load(self):
        try:
            if os.path.exists(self.settings_path):
                with open(self.settings_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    self.settings.update(data)
        except Exception:
            # Defekte Settings ignorieren wir bewusst und nutzen Defaults.
            pass

    def save(self):
        try:
            os.makedirs(self.settings_dir, exist_ok=True)
            with open(self.settings_path, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def get(self, key, default=None):
        return self.settings.get(key, default)

    def set(self, key, value):
        self.settings[key] = value
        self.save()

    # --- Aufraeumen alter Exporte (Muster aus MessKomplize) --------------
    def clean_old_exports(self, days=90):
        if not self.settings.get("clean_old_exports"):
            return
        try:
            pattern = os.path.join(self.settings_dir, "audit_export_*.csv")
            now = time.time()
            for f in glob.glob(pattern):
                if os.stat(f).st_mtime < now - days * 86400:
                    os.remove(f)
        except Exception:
            pass
