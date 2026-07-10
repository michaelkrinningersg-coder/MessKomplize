"""
LabDoku Desktop - Datenschicht (SQLite)
=======================================

Diese Datei kapselt die komplette Persistenz und Fachlogik des Labor-DMS.
Sie ist bewusst frei von jeder GUI-Abhaengigkeit, damit sie unabhaengig
(auch automatisiert) getestet werden kann.

Portiert aus der Web-App "LabDoku" (Express/JSON) auf eine lokale
SQLite-Datenbank. Eine einzige Datei (labdoku.db) haelt alle Daten,
die hochgeladenen PDF-Dateien liegen daneben im uploads/-Ordner.

Fachliche Kernregeln (wie im Original):
  * Genau eine aktive Version pro Dokument.
  * Jede neue Version setzt das Dokument zurueck auf "draft" und loescht
    die Freigabe -> jede inhaltliche Aenderung muss neu freigegeben werden.
  * next_review_date = heute + review_interval_months (bei Anlage,
    Freigabe und Review-ohne-Aenderung).
  * Lesebestaetigung gilt pro (Nutzer, Dokument, Version).
  * Nur die Laborleitung (lab_lead) darf freigeben/archivieren/loeschen,
    Stammdaten und Benutzer verwalten sowie Reviews bestaetigen.
  * Unveraenderlicher Audit-Trail ueber alle schreibenden Aktionen.
"""

import os
import sqlite3
import datetime


# --- Rollen ---------------------------------------------------------------
ROLE_EMPLOYEE = "employee"
ROLE_LAB_LEAD = "lab_lead"

# --- Dokumentstatus -------------------------------------------------------
STATUS_DRAFT = "draft"
STATUS_IN_REVIEW = "in_review"
STATUS_APPROVED = "approved"
STATUS_ARCHIVED = "archived"

STATUS_LABELS = {
    STATUS_DRAFT: "Entwurf",
    STATUS_IN_REVIEW: "In Pruefung",
    STATUS_APPROVED: "Freigegeben",
    STATUS_ARCHIVED: "Archiviert",
}

ROLE_LABELS = {
    ROLE_EMPLOYEE: "Mitarbeiter",
    ROLE_LAB_LEAD: "Laborleitung",
}

# Aktionstypen fuer den Audit-Trail
ACTION_LABELS = {
    "document_created": "Dokument erstellt",
    "version_uploaded": "Version hochgeladen",
    "status_changed": "Status geaendert",
    "document_approved": "Dokument freigegeben",
    "document_rejected": "Dokument abgelehnt",
    "document_archived": "Dokument archiviert",
    "document_unlocked": "Dokument entsperrt",
    "document_deleted": "Dokument geloescht",
    "review_completed": "Pruefung bestaetigt",
    "read_confirmed": "Lesebestaetigung",
    "category_created": "Kategorie angelegt",
    "category_deleted": "Kategorie geloescht",
    "tag_created": "Tag angelegt",
    "tag_deleted": "Tag geloescht",
    "interval_created": "Intervall angelegt",
    "interval_deleted": "Intervall geloescht",
    "user_created": "Benutzer angelegt",
    "user_deleted": "Benutzer geloescht",
}


def now_iso():
    """Aktueller Zeitstempel als ISO-String (lokale Zeit)."""
    return datetime.datetime.now().isoformat(timespec="seconds")


def add_months(start_date, months):
    """Addiert eine Anzahl Monate auf ein date-Objekt (kalendarisch sauber)."""
    month_index = start_date.month - 1 + months
    year = start_date.year + month_index // 12
    month = month_index % 12 + 1
    # Tag ggf. auf letzten gueltigen Tag des Zielmonats begrenzen
    day = min(start_date.day, _days_in_month(year, month))
    return datetime.date(year, month, day)


def _days_in_month(year, month):
    if month == 12:
        nxt = datetime.date(year + 1, 1, 1)
    else:
        nxt = datetime.date(year, month + 1, 1)
    return (nxt - datetime.date(year, month, 1)).days


class PermissionError_(Exception):
    """Wird geworfen, wenn eine Aktion die Rollenrechte verletzt."""


class ValidationError(Exception):
    """Wird bei ungueltigen/fehlenden Eingaben geworfen."""


class Database:
    """Zentrale Datenzugriffsschicht auf die SQLite-Datei."""

    def __init__(self, db_path):
        self.db_path = db_path
        os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
        # check_same_thread=False, weil die GUI ggf. aus mehreren Callbacks
        # zugreift; wir serialisieren Schreibzugriffe implizit ueber kurze
        # Transaktionen + busy_timeout (wichtig fuer Netzlaufwerke).
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys = ON")
        # busy_timeout hilft bei gleichzeitigem Zugriff mehrerer Nutzer auf
        # eine gemeinsame Datei (Labornetzwerk). Kein WAL, da das ueber
        # SMB-Netzlaufwerke unzuverlaessig ist.
        self.conn.execute("PRAGMA busy_timeout = 5000")
        self._create_schema()
        self.seed_defaults()

    # ------------------------------------------------------------------
    # Schema & Seed
    # ------------------------------------------------------------------
    def _create_schema(self):
        c = self.conn
        c.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id       INTEGER PRIMARY KEY AUTOINCREMENT,
                name     TEXT NOT NULL,
                role     TEXT NOT NULL,
                title    TEXT NOT NULL DEFAULT '',
                email    TEXT NOT NULL UNIQUE
            );

            CREATE TABLE IF NOT EXISTS categories (
                name TEXT PRIMARY KEY
            );

            CREATE TABLE IF NOT EXISTS tags (
                name TEXT PRIMARY KEY
            );

            CREATE TABLE IF NOT EXISTS review_intervals (
                months INTEGER PRIMARY KEY
            );

            CREATE TABLE IF NOT EXISTS documents (
                id                     INTEGER PRIMARY KEY AUTOINCREMENT,
                title                  TEXT NOT NULL,
                category               TEXT NOT NULL DEFAULT '',
                status                 TEXT NOT NULL DEFAULT 'draft',
                review_interval_months INTEGER NOT NULL DEFAULT 12,
                next_review_date       TEXT,
                created_by             INTEGER,
                owner_id               INTEGER,
                approved_by            INTEGER,
                created_at             TEXT NOT NULL,
                updated_at             TEXT NOT NULL,
                FOREIGN KEY (created_by) REFERENCES users(id) ON DELETE SET NULL,
                FOREIGN KEY (owner_id)   REFERENCES users(id) ON DELETE SET NULL,
                FOREIGN KEY (approved_by) REFERENCES users(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS document_tags (
                document_id INTEGER NOT NULL,
                tag         TEXT NOT NULL,
                PRIMARY KEY (document_id, tag),
                FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS required_readers (
                document_id INTEGER NOT NULL,
                user_id     INTEGER NOT NULL,
                PRIMARY KEY (document_id, user_id),
                FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY (user_id)     REFERENCES users(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS versions (
                id                 INTEGER PRIMARY KEY AUTOINCREMENT,
                document_id        INTEGER NOT NULL,
                version            TEXT NOT NULL,
                change_description TEXT NOT NULL DEFAULT '',
                author_id          INTEGER,
                created_at         TEXT NOT NULL,
                file_name          TEXT NOT NULL DEFAULT '',
                file_path          TEXT NOT NULL DEFAULT '',
                is_active          INTEGER NOT NULL DEFAULT 1,
                FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY (author_id)   REFERENCES users(id) ON DELETE SET NULL
            );

            CREATE TABLE IF NOT EXISTS read_confirmations (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id     INTEGER NOT NULL,
                document_id INTEGER NOT NULL,
                version_id  INTEGER NOT NULL,
                timestamp   TEXT NOT NULL,
                UNIQUE (user_id, document_id, version_id),
                FOREIGN KEY (user_id)     REFERENCES users(id) ON DELETE CASCADE,
                FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE,
                FOREIGN KEY (version_id)  REFERENCES versions(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS audit_logs (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id        INTEGER,
                username       TEXT NOT NULL DEFAULT '',
                user_role      TEXT NOT NULL DEFAULT '',
                timestamp      TEXT NOT NULL,
                action_type    TEXT NOT NULL,
                document_id    INTEGER,
                document_title TEXT,
                details        TEXT NOT NULL DEFAULT '',
                old_value      TEXT,
                new_value      TEXT
            );
            """
        )
        c.commit()

    def seed_defaults(self):
        """Legt Standard-Stammdaten und Seed-Benutzer an, falls leer."""
        c = self.conn
        # Kategorien
        default_categories = [
            "SOPs", "Arbeitsanweisungen", "Handbuecher", "Sicherheitsdokumente",
            "Formulare & Vorlagen", "Kurzanleitungen", "Internes Wissen",
        ]
        for cat in default_categories:
            c.execute("INSERT OR IGNORE INTO categories (name) VALUES (?)", (cat,))

        # Intervalle
        for months in (6, 12, 24):
            c.execute("INSERT OR IGNORE INTO review_intervals (months) VALUES (?)", (months,))

        # Seed-Benutzer (nur wenn noch gar keine Benutzer existieren)
        count = c.execute("SELECT COUNT(*) AS n FROM users").fetchone()["n"]
        if count == 0:
            seed_users = [
                ("Michael Krinninger", ROLE_LAB_LEAD, "Laborleitung", "michael.krinninger"),
                ("Administrator", ROLE_LAB_LEAD, "Administrator", "admin"),
                ("Amadou", ROLE_EMPLOYEE, "Labormitarbeiter", "amadou"),
            ]
            for name, role, title, email in seed_users:
                c.execute(
                    "INSERT INTO users (name, role, title, email) VALUES (?, ?, ?, ?)",
                    (name, role, title, email),
                )
        c.commit()

    def close(self):
        try:
            self.conn.close()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Audit-Trail
    # ------------------------------------------------------------------
    def log_action(self, actor, action_type, details="", document_id=None,
                   document_title=None, old_value=None, new_value=None):
        """Schreibt einen unveraenderlichen Audit-Eintrag.

        `actor` ist ein User-Row (dict-artig) oder None (System).
        """
        user_id = actor["id"] if actor else None
        username = actor["name"] if actor else "System"
        user_role = actor["role"] if actor else ""
        self.conn.execute(
            """INSERT INTO audit_logs
               (user_id, username, user_role, timestamp, action_type,
                document_id, document_title, details, old_value, new_value)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (user_id, username, user_role, now_iso(), action_type,
             document_id, document_title, details, old_value, new_value),
        )
        self.conn.commit()

    def list_audit_logs(self, limit=None):
        sql = "SELECT * FROM audit_logs ORDER BY id DESC"
        if limit:
            sql += " LIMIT ?"
            rows = self.conn.execute(sql, (limit,)).fetchall()
        else:
            rows = self.conn.execute(sql).fetchall()
        return [dict(r) for r in rows]

    # ------------------------------------------------------------------
    # Benutzer
    # ------------------------------------------------------------------
    def list_users(self):
        rows = self.conn.execute("SELECT * FROM users ORDER BY name").fetchall()
        return [dict(r) for r in rows]

    def get_user(self, user_id):
        row = self.conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        return dict(row) if row else None

    def get_user_by_email(self, email):
        row = self.conn.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
        return dict(row) if row else None

    def create_user(self, actor, name, role, title, email):
        """Legt einen Benutzer an. Nur Laborleitung darf das (actor=None
        erlaubt fuer Selbstregistrierung/Seed)."""
        if actor is not None and actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Benutzer anlegen.")
        name = (name or "").strip()
        email = (email or "").strip()
        title = (title or "").strip()
        if not name or not email:
            raise ValidationError("Name und Login/E-Mail sind Pflichtfelder.")
        if role not in (ROLE_EMPLOYEE, ROLE_LAB_LEAD):
            raise ValidationError("Ungueltige Rolle.")
        if self.get_user_by_email(email):
            raise ValidationError("Ein Benutzer mit diesem Login/dieser E-Mail existiert bereits.")
        cur = self.conn.execute(
            "INSERT INTO users (name, role, title, email) VALUES (?, ?, ?, ?)",
            (name, role, title, email),
        )
        self.conn.commit()
        new_user = self.get_user(cur.lastrowid)
        self.log_action(actor, "user_created",
                        details=f"Benutzer '{name}' ({ROLE_LABELS.get(role, role)}) angelegt.")
        return new_user

    def delete_user(self, actor, user_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Benutzer loeschen.")
        if actor["id"] == user_id:
            raise ValidationError("Sie koennen sich nicht selbst loeschen.")
        target = self.get_user(user_id)
        if not target:
            raise ValidationError("Benutzer nicht gefunden.")
        self.conn.execute("DELETE FROM users WHERE id = ?", (user_id,))
        self.conn.commit()
        self.log_action(actor, "user_deleted", details=f"Benutzer '{target['name']}' geloescht.")

    def count_signatures(self, user_id):
        """Anzahl geleisteter Lesebestaetigungen eines Nutzers."""
        row = self.conn.execute(
            "SELECT COUNT(*) AS n FROM read_confirmations WHERE user_id = ?", (user_id,)
        ).fetchone()
        return row["n"]

    # ------------------------------------------------------------------
    # Stammdaten: Kategorien / Tags / Intervalle
    # ------------------------------------------------------------------
    def list_categories(self):
        return [r["name"] for r in self.conn.execute(
            "SELECT name FROM categories ORDER BY name").fetchall()]

    def list_tags(self):
        return [r["name"] for r in self.conn.execute(
            "SELECT name FROM tags ORDER BY name").fetchall()]

    def list_intervals(self):
        return [r["months"] for r in self.conn.execute(
            "SELECT months FROM review_intervals ORDER BY months").fetchall()]

    def add_category(self, actor, name):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Kategorien verwalten.")
        name = (name or "").strip()
        if not name:
            raise ValidationError("Kategoriename darf nicht leer sein.")
        self.conn.execute("INSERT OR IGNORE INTO categories (name) VALUES (?)", (name,))
        self.conn.commit()
        self.log_action(actor, "category_created", details=f"Kategorie '{name}' angelegt.")

    def delete_category(self, actor, name):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Kategorien verwalten.")
        in_use = self.conn.execute(
            "SELECT COUNT(*) AS n FROM documents WHERE category = ?", (name,)).fetchone()["n"]
        if in_use:
            raise ValidationError(f"Kategorie '{name}' wird noch von {in_use} Dokument(en) verwendet.")
        self.conn.execute("DELETE FROM categories WHERE name = ?", (name,))
        self.conn.commit()
        self.log_action(actor, "category_deleted", details=f"Kategorie '{name}' geloescht.")

    def add_tag(self, actor, name):
        """Legt einen oder mehrere (Komma-getrennte) Tags an."""
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Tags verwalten.")
        created = []
        for raw in (name or "").split(","):
            tag = raw.strip().lower()
            if tag:
                self.conn.execute("INSERT OR IGNORE INTO tags (name) VALUES (?)", (tag,))
                created.append(tag)
        self.conn.commit()
        if created:
            self.log_action(actor, "tag_created", details=f"Tag(s) angelegt: {', '.join(created)}.")

    def _register_tags_silently(self, tags):
        """Nimmt neue Tags automatisch in die Master-Liste auf (ohne Audit)."""
        for tag in tags:
            tag = tag.strip().lower()
            if tag:
                self.conn.execute("INSERT OR IGNORE INTO tags (name) VALUES (?)", (tag,))

    def delete_tag(self, actor, name):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Tags verwalten.")
        in_use = self.conn.execute(
            "SELECT COUNT(*) AS n FROM document_tags WHERE tag = ?", (name,)).fetchone()["n"]
        if in_use:
            raise ValidationError(f"Tag '{name}' wird noch von {in_use} Dokument(en) verwendet.")
        self.conn.execute("DELETE FROM tags WHERE name = ?", (name,))
        self.conn.commit()
        self.log_action(actor, "tag_deleted", details=f"Tag '{name}' geloescht.")

    def count_tag_usage(self, name):
        return self.conn.execute(
            "SELECT COUNT(*) AS n FROM document_tags WHERE tag = ?", (name,)).fetchone()["n"]

    def add_interval(self, actor, months):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Intervalle verwalten.")
        try:
            months = int(months)
        except (TypeError, ValueError):
            raise ValidationError("Intervall muss eine ganze Zahl (Monate) sein.")
        if months <= 0:
            raise ValidationError("Intervall muss groesser als 0 sein.")
        self.conn.execute("INSERT OR IGNORE INTO review_intervals (months) VALUES (?)", (months,))
        self.conn.commit()
        self.log_action(actor, "interval_created", details=f"Intervall {months} Monate angelegt.")

    def delete_interval(self, actor, months):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Intervalle verwalten.")
        in_use = self.conn.execute(
            "SELECT COUNT(*) AS n FROM documents WHERE review_interval_months = ?",
            (months,)).fetchone()["n"]
        if in_use:
            raise ValidationError(f"Intervall {months} Monate wird noch verwendet.")
        self.conn.execute("DELETE FROM review_intervals WHERE months = ?", (months,))
        self.conn.commit()
        self.log_action(actor, "interval_deleted", details=f"Intervall {months} Monate geloescht.")

    # ------------------------------------------------------------------
    # Dokumente
    # ------------------------------------------------------------------
    def display_doc_id(self, doc_id):
        return f"DOC-{doc_id:04d}"

    def get_document(self, doc_id):
        row = self.conn.execute("SELECT * FROM documents WHERE id = ?", (doc_id,)).fetchone()
        if not row:
            return None
        doc = dict(row)
        doc["tags"] = self.get_document_tags(doc_id)
        doc["required_readers"] = self.get_required_readers(doc_id)
        return doc

    def get_document_tags(self, doc_id):
        rows = self.conn.execute(
            "SELECT tag FROM document_tags WHERE document_id = ? ORDER BY tag", (doc_id,)).fetchall()
        return [r["tag"] for r in rows]

    def get_required_readers(self, doc_id):
        rows = self.conn.execute(
            "SELECT user_id FROM required_readers WHERE document_id = ?", (doc_id,)).fetchall()
        return [r["user_id"] for r in rows]

    def list_documents(self, viewer=None):
        """Liste aller Dokumente (mit Tags). Mitarbeiter sehen nur
        freigegebene Dokumente + selbst erstellte (wie im Original)."""
        rows = self.conn.execute("SELECT * FROM documents ORDER BY updated_at DESC").fetchall()
        docs = []
        for row in rows:
            doc = dict(row)
            if viewer and viewer["role"] != ROLE_LAB_LEAD:
                if doc["status"] != STATUS_APPROVED and doc["created_by"] != viewer["id"]:
                    continue
            doc["tags"] = self.get_document_tags(doc["id"])
            doc["required_readers"] = self.get_required_readers(doc["id"])
            docs.append(doc)
        return docs

    def _set_document_tags(self, doc_id, tags):
        self.conn.execute("DELETE FROM document_tags WHERE document_id = ?", (doc_id,))
        clean = sorted({t.strip().lower() for t in tags if t and t.strip()})
        for tag in clean:
            self.conn.execute(
                "INSERT OR IGNORE INTO document_tags (document_id, tag) VALUES (?, ?)",
                (doc_id, tag))
        self._register_tags_silently(clean)

    def _set_required_readers(self, doc_id, reader_ids):
        self.conn.execute("DELETE FROM required_readers WHERE document_id = ?", (doc_id,))
        for uid in set(reader_ids or []):
            self.conn.execute(
                "INSERT OR IGNORE INTO required_readers (document_id, user_id) VALUES (?, ?)",
                (doc_id, uid))

    def create_document(self, actor, title, category, tags, review_interval_months,
                        owner_id, required_readers, first_version, change_description,
                        file_name, file_path):
        """Registriert ein neues Dokument mit erster Version (Status: draft)."""
        title = (title or "").strip()
        if not title:
            raise ValidationError("Titel ist ein Pflichtfeld.")
        if not file_path:
            raise ValidationError("Eine PDF-Datei ist erforderlich.")
        try:
            interval = int(review_interval_months)
        except (TypeError, ValueError):
            interval = 12
        version = (first_version or "1.0").strip() or "1.0"
        ts = now_iso()
        next_review = add_months(datetime.date.today(), interval).isoformat()

        cur = self.conn.execute(
            """INSERT INTO documents
               (title, category, status, review_interval_months, next_review_date,
                created_by, owner_id, approved_by, created_at, updated_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, NULL, ?, ?)""",
            (title, category or "", STATUS_DRAFT, interval, next_review,
             actor["id"], owner_id, ts, ts),
        )
        doc_id = cur.lastrowid
        self._set_document_tags(doc_id, tags or [])
        self._set_required_readers(doc_id, required_readers or [])
        # Erste Version (aktiv)
        self.conn.execute(
            """INSERT INTO versions
               (document_id, version, change_description, author_id, created_at,
                file_name, file_path, is_active)
               VALUES (?, ?, ?, ?, ?, ?, ?, 1)""",
            (doc_id, version, change_description or "Erstversion", actor["id"], ts,
             file_name or "", file_path or ""),
        )
        self.conn.commit()
        self.log_action(actor, "document_created",
                        details=f"Dokument '{title}' (Version {version}) registriert.",
                        document_id=doc_id, document_title=title)
        return self.get_document(doc_id)

    def update_document_metadata(self, doc_id, title=None, category=None, tags=None,
                                review_interval_months=None, owner_id=None,
                                required_readers=None):
        """Aktualisiert Metadaten (ohne eigenen Audit-Eintrag; wird im
        Zuge von add_version mitgenutzt)."""
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        fields = []
        params = []
        if title is not None:
            fields.append("title = ?")
            params.append(title.strip())
        if category is not None:
            fields.append("category = ?")
            params.append(category)
        if review_interval_months is not None:
            fields.append("review_interval_months = ?")
            params.append(int(review_interval_months))
        if owner_id is not None:
            fields.append("owner_id = ?")
            params.append(owner_id)
        if fields:
            fields.append("updated_at = ?")
            params.append(now_iso())
            params.append(doc_id)
            self.conn.execute(
                f"UPDATE documents SET {', '.join(fields)} WHERE id = ?", params)
        if tags is not None:
            self._set_document_tags(doc_id, tags)
        if required_readers is not None:
            self._set_required_readers(doc_id, required_readers)
        self.conn.commit()

    def add_version(self, actor, doc_id, version, change_description, file_name, file_path,
                    title=None, category=None, tags=None, review_interval_months=None,
                    owner_id=None, required_readers=None):
        """Laedt eine neue Version hoch. Alte Versionen werden inaktiv,
        Status faellt zurueck auf draft, Freigabe wird geloescht."""
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if not file_path:
            raise ValidationError("Eine PDF-Datei ist erforderlich.")
        change_description = (change_description or "").strip()
        if not change_description:
            raise ValidationError("Eine Aenderungsbeschreibung ist Pflicht.")
        version = (version or "").strip()
        if not version:
            raise ValidationError("Eine Versionsnummer ist erforderlich.")

        # Optionale Metadaten mit aktualisieren
        self.update_document_metadata(
            doc_id, title=title, category=category, tags=tags,
            review_interval_months=review_interval_months, owner_id=owner_id,
            required_readers=required_readers)

        ts = now_iso()
        # Alte Versionen deaktivieren
        self.conn.execute("UPDATE versions SET is_active = 0 WHERE document_id = ?", (doc_id,))
        self.conn.execute(
            """INSERT INTO versions
               (document_id, version, change_description, author_id, created_at,
                file_name, file_path, is_active)
               VALUES (?, ?, ?, ?, ?, ?, ?, 1)""",
            (doc_id, version, change_description, actor["id"], ts,
             file_name or "", file_path or ""),
        )
        # Status zuruecksetzen + Freigabe loeschen
        self.conn.execute(
            "UPDATE documents SET status = ?, approved_by = NULL, updated_at = ? WHERE id = ?",
            (STATUS_DRAFT, ts, doc_id))
        self.conn.commit()
        self.log_action(actor, "version_uploaded",
                        details=f"Version {version} hochgeladen: {change_description}",
                        document_id=doc_id, document_title=doc["title"])
        return self.get_document(doc_id)

    def delete_document(self, actor, doc_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Dokumente loeschen.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        # Physische Dateien einsammeln, damit der Aufrufer sie loeschen kann
        version_files = [v["file_path"] for v in self.list_versions(doc_id) if v["file_path"]]
        self.conn.execute("DELETE FROM documents WHERE id = ?", (doc_id,))
        self.conn.commit()
        self.log_action(actor, "document_deleted",
                        details=f"Dokument '{doc['title']}' unwiderruflich geloescht.",
                        document_title=doc["title"])
        return version_files

    # ------------------------------------------------------------------
    # Versionen
    # ------------------------------------------------------------------
    def list_versions(self, doc_id):
        rows = self.conn.execute(
            "SELECT * FROM versions WHERE document_id = ? ORDER BY id DESC", (doc_id,)).fetchall()
        return [dict(r) for r in rows]

    def get_active_version(self, doc_id):
        row = self.conn.execute(
            "SELECT * FROM versions WHERE document_id = ? AND is_active = 1", (doc_id,)).fetchone()
        return dict(row) if row else None

    def get_version(self, version_id):
        row = self.conn.execute("SELECT * FROM versions WHERE id = ?", (version_id,)).fetchone()
        return dict(row) if row else None

    # ------------------------------------------------------------------
    # Workflow / Status
    # ------------------------------------------------------------------
    def _touch(self, doc_id):
        self.conn.execute("UPDATE documents SET updated_at = ? WHERE id = ?",
                          (now_iso(), doc_id))

    def submit_for_review(self, actor, doc_id):
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if doc["status"] != STATUS_DRAFT:
            raise ValidationError("Nur Entwuerfe koennen zur Pruefung eingereicht werden.")
        if actor["role"] != ROLE_LAB_LEAD and doc["created_by"] != actor["id"]:
            raise PermissionError_("Nur der Ersteller oder die Laborleitung darf einreichen.")
        self.conn.execute("UPDATE documents SET status = ? WHERE id = ?",
                          (STATUS_IN_REVIEW, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "status_changed", details="Zur QA-Pruefung eingereicht.",
                        document_id=doc_id, document_title=doc["title"],
                        old_value=STATUS_LABELS[STATUS_DRAFT],
                        new_value=STATUS_LABELS[STATUS_IN_REVIEW])
        return self.get_document(doc_id)

    def approve(self, actor, doc_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf freigeben.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if doc["status"] != STATUS_IN_REVIEW:
            raise ValidationError("Nur Dokumente in Pruefung koennen freigegeben werden.")
        next_review = add_months(datetime.date.today(),
                                 doc["review_interval_months"]).isoformat()
        self.conn.execute(
            "UPDATE documents SET status = ?, approved_by = ?, next_review_date = ? WHERE id = ?",
            (STATUS_APPROVED, actor["id"], next_review, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "document_approved", details="Dokument freigegeben & veroeffentlicht.",
                        document_id=doc_id, document_title=doc["title"],
                        old_value=STATUS_LABELS[STATUS_IN_REVIEW],
                        new_value=STATUS_LABELS[STATUS_APPROVED])
        return self.get_document(doc_id)

    def reject(self, actor, doc_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf ablehnen.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if doc["status"] != STATUS_IN_REVIEW:
            raise ValidationError("Nur Dokumente in Pruefung koennen abgelehnt werden.")
        self.conn.execute("UPDATE documents SET status = ? WHERE id = ?", (STATUS_DRAFT, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "document_rejected", details="Dokument abgelehnt (zurueck zu Entwurf).",
                        document_id=doc_id, document_title=doc["title"],
                        old_value=STATUS_LABELS[STATUS_IN_REVIEW],
                        new_value=STATUS_LABELS[STATUS_DRAFT])
        return self.get_document(doc_id)

    def archive(self, actor, doc_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf archivieren.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        old = doc["status"]
        self.conn.execute("UPDATE documents SET status = ? WHERE id = ?", (STATUS_ARCHIVED, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "document_archived", details="Dokument archiviert / gesperrt.",
                        document_id=doc_id, document_title=doc["title"],
                        old_value=STATUS_LABELS.get(old, old),
                        new_value=STATUS_LABELS[STATUS_ARCHIVED])
        return self.get_document(doc_id)

    def unlock(self, actor, doc_id):
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf entsperren.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if doc["status"] != STATUS_ARCHIVED:
            raise ValidationError("Nur archivierte Dokumente koennen entsperrt werden.")
        self.conn.execute("UPDATE documents SET status = ? WHERE id = ?", (STATUS_DRAFT, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "document_unlocked", details="Dokument entsperrt / reaktiviert.",
                        document_id=doc_id, document_title=doc["title"],
                        old_value=STATUS_LABELS[STATUS_ARCHIVED],
                        new_value=STATUS_LABELS[STATUS_DRAFT])
        return self.get_document(doc_id)

    def complete_review(self, actor, doc_id, note):
        """Bestaetigt Pruefung ohne Aenderung (nur Laborleitung)."""
        if actor["role"] != ROLE_LAB_LEAD:
            raise PermissionError_("Nur die Laborleitung darf Pruefungen bestaetigen.")
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if doc["status"] != STATUS_APPROVED:
            raise ValidationError("Nur freigegebene Dokumente koennen geprueft werden.")
        note = (note or "").strip()
        if not note:
            raise ValidationError("Eine Pruefnotiz ist Pflicht.")
        next_review = add_months(datetime.date.today(),
                                 doc["review_interval_months"]).isoformat()
        self.conn.execute("UPDATE documents SET next_review_date = ? WHERE id = ?",
                          (next_review, doc_id))
        self._touch(doc_id)
        self.conn.commit()
        self.log_action(actor, "review_completed",
                        details=f"Pruefung ohne Aenderung bestaetigt: {note}",
                        document_id=doc_id, document_title=doc["title"])
        return self.get_document(doc_id)

    # ------------------------------------------------------------------
    # Lesebestaetigungen
    # ------------------------------------------------------------------
    def confirm_read(self, actor, doc_id):
        """Bestaetigt das Lesen der aktiven Version. Nur Pflichtleser."""
        doc = self.get_document(doc_id)
        if not doc:
            raise ValidationError("Dokument nicht gefunden.")
        if actor["id"] not in doc["required_readers"]:
            raise PermissionError_("Sie sind fuer dieses Dokument nicht als Pflichtleser vorgesehen.")
        active = self.get_active_version(doc_id)
        if not active:
            raise ValidationError("Keine aktive Version vorhanden.")
        # Idempotent: erneutes Bestaetigen aendert nichts
        self.conn.execute(
            """INSERT OR IGNORE INTO read_confirmations
               (user_id, document_id, version_id, timestamp) VALUES (?, ?, ?, ?)""",
            (actor["id"], doc_id, active["id"], now_iso()))
        self.conn.commit()
        self.log_action(actor, "read_confirmed",
                        details=f"Lesebestaetigung fuer Version {active['version']}.",
                        document_id=doc_id, document_title=doc["title"])

    def get_read_status(self, doc_id):
        """Gibt (gelesene_user_ids, ausstehende_user_ids) fuer die aktive
        Version zurueck - bezogen auf die Pflichtleser."""
        doc = self.get_document(doc_id)
        active = self.get_active_version(doc_id)
        required = set(doc["required_readers"]) if doc else set()
        confirmed = set()
        if active:
            rows = self.conn.execute(
                "SELECT user_id FROM read_confirmations WHERE document_id = ? AND version_id = ?",
                (doc_id, active["id"])).fetchall()
            confirmed = {r["user_id"] for r in rows}
        read_ids = required & confirmed
        pending_ids = required - confirmed
        return read_ids, pending_ids

    def has_confirmed_active(self, user_id, doc_id):
        active = self.get_active_version(doc_id)
        if not active:
            return False
        row = self.conn.execute(
            "SELECT 1 FROM read_confirmations WHERE user_id = ? AND version_id = ?",
            (user_id, active["id"])).fetchone()
        return row is not None

    # ------------------------------------------------------------------
    # Auswertungen / Dashboard
    # ------------------------------------------------------------------
    def is_overdue(self, doc):
        if doc["status"] != STATUS_APPROVED or not doc["next_review_date"]:
            return False
        try:
            due = datetime.date.fromisoformat(doc["next_review_date"][:10])
        except ValueError:
            return False
        return due < datetime.date.today()

    def dashboard_stats(self, viewer=None):
        docs = self.list_documents()  # Statistik ueber alle Dokumente
        overdue = sum(1 for d in docs if self.is_overdue(d))
        in_progress = sum(1 for d in docs if d["status"] in (STATUS_DRAFT, STATUS_IN_REVIEW))
        approved = sum(1 for d in docs if d["status"] == STATUS_APPROVED)
        members = len(self.list_users())
        return {
            "overdue": overdue,
            "in_progress": in_progress,
            "approved": approved,
            "members": members,
        }

    def unread_required_for_user(self, user_id):
        """Freigegebene Dokumente, bei denen der Nutzer Pflichtleser ist und
        die aktive Version noch nicht bestaetigt hat."""
        result = []
        for doc in self.list_documents():
            if doc["status"] != STATUS_APPROVED:
                continue
            if user_id in doc["required_readers"] and not self.has_confirmed_active(user_id, doc["id"]):
                result.append(doc)
        return result

    def recent_documents(self, limit=5):
        rows = self.conn.execute(
            "SELECT * FROM documents ORDER BY updated_at DESC LIMIT ?", (limit,)).fetchall()
        docs = []
        for row in rows:
            doc = dict(row)
            doc["tags"] = self.get_document_tags(doc["id"])
            doc["required_readers"] = self.get_required_readers(doc["id"])
            docs.append(doc)
        return docs

    def category_counts(self):
        counts = {}
        for cat in self.list_categories():
            counts[cat] = self.conn.execute(
                "SELECT COUNT(*) AS n FROM documents WHERE category = ?", (cat,)).fetchone()["n"]
        return counts
