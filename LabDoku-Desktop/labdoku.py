"""
LabDoku Desktop - Labor-Dokumentenmanagementsystem (Tkinter)
============================================================

Desktop-Portierung der Web-App "LabDoku". Gleiche Fachlogik (SOP-/QM-
Dokumentenlenkung mit Freigabe-Workflow, Versionierung, Lesebestaetigungen
und unveraenderlichem Audit-Trail), aber als lokale Windows-Anwendung nach
dem Architekturmuster von MessKomplize: eine portable App, die ihre Daten
neben sich in einer SQLite-Datei ablegt.

Startpunkt: `python labdoku.py`  (bzw. die gebaute LabDoku.exe)
"""

import os
import sys
import subprocess
import datetime
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import db as dbm
from config import Config
from widgets import (Style, RoundedButton, ToolTip, apply_window_icon,
                     make_badge, STATUS_COLORS)

APP_TITLE = "LabDoku DMS - Kontrollsystem"
APP_VERSION = "v1.0"


# =========================================================================
# Hilfsfunktionen ausserhalb der App-Klasse
# =========================================================================
def open_file_external(path):
    """Oeffnet eine Datei im Standardprogramm des Betriebssystems."""
    if not path or not os.path.exists(path):
        return False
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.run(["open", path], check=False)
        else:
            subprocess.run(["xdg-open", path], check=False)
        return True
    except Exception:
        return False


def fmt_date(iso_str):
    """ISO-String -> TT.MM.JJJJ (leer bei ungueltig)."""
    if not iso_str:
        return "-"
    try:
        d = datetime.date.fromisoformat(iso_str[:10])
        return d.strftime("%d.%m.%Y")
    except ValueError:
        return iso_str


def fmt_datetime(iso_str):
    if not iso_str:
        return "-"
    try:
        d = datetime.datetime.fromisoformat(iso_str)
        return d.strftime("%d.%m.%Y %H:%M")
    except ValueError:
        return iso_str


# =========================================================================
# Haupt-Anwendung
# =========================================================================
class LabDokuApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} {APP_VERSION}")
        self.root.geometry("1240x820")
        self.root.minsize(1024, 680)
        self.root.configure(bg=Style.BG)
        apply_window_icon(self.root)

        # Konfiguration + Datenbank vorbereiten
        self.config = Config()
        self.config.ensure_dirs()
        self.config.clean_old_exports()
        self.db = dbm.Database(self.config.db_path)

        # Sitzungszustand
        self.current_user = None
        self.active_tab = "dashboard"
        self.selected_doc_id = None

        # Filterzustand der Bibliothek
        self.filter_search = tk.StringVar()
        self.filter_category = tk.StringVar(value="Alle")
        self.filter_status = tk.StringVar(value="Alle")
        self.filter_tag = tk.StringVar(value="Alle")
        self.filter_review = tk.StringVar(value="Alle")

        self._toast_job = None
        self._clock_job = None

        self._init_ttk_style()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.render()

    # ------------------------------------------------------------------
    # TTK-Styling
    # ------------------------------------------------------------------
    def _init_ttk_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Treeview",
                        background=Style.CARD, fieldbackground=Style.CARD,
                        foreground=Style.TEXT, rowheight=30,
                        font=Style.font(10), bordercolor=Style.BORDER)
        style.configure("Treeview.Heading",
                        background="#e2e8f0", foreground=Style.TEXT,
                        font=Style.font(10, "bold"), relief="flat")
        style.map("Treeview.Heading", background=[("active", "#cbd5e1")])
        style.map("Treeview", background=[("selected", "#dbeafe")],
                  foreground=[("selected", Style.TEXT)])
        style.configure("TCombobox", fieldbackground=Style.CARD,
                        background=Style.CARD)
        style.configure("Vertical.TScrollbar", background="#cbd5e1")

    # ------------------------------------------------------------------
    # Basis: Rendern & Navigation
    # ------------------------------------------------------------------
    def render(self):
        if self._clock_job:
            try:
                self.root.after_cancel(self._clock_job)
            except Exception:
                pass
            self._clock_job = None
        for child in self.root.winfo_children():
            child.destroy()
        if self.current_user is None:
            self.build_login()
        else:
            self.build_shell()

    def navigate(self, tab):
        self.active_tab = tab
        self.selected_doc_id = None
        self.render()

    def open_document(self, doc_id):
        self.selected_doc_id = doc_id
        self.render()

    def close_document(self):
        self.selected_doc_id = None
        self.render()

    # ------------------------------------------------------------------
    # Login-Screen
    # ------------------------------------------------------------------
    def build_login(self):
        wrapper = tk.Frame(self.root, bg=Style.BG)
        wrapper.pack(fill="both", expand=True)

        card = tk.Frame(wrapper, bg=Style.CARD, bd=0,
                        highlightbackground=Style.BORDER, highlightthickness=1)
        card.place(relx=0.5, rely=0.5, anchor="center", width=440)

        inner = tk.Frame(card, bg=Style.CARD)
        inner.pack(padx=40, pady=36, fill="x")

        tk.Label(inner, text="\U0001F9EA", bg=Style.CARD,
                 font=(Style.FONT, 40)).pack()
        tk.Label(inner, text="LabDoku DMS", bg=Style.CARD, fg=Style.HEADER,
                 font=Style.font(20, "bold")).pack(pady=(6, 0))
        tk.Label(inner, text="Labor-Dokumentenlenkung & Qualitaetssystem",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(10)).pack(pady=(2, 24))

        tk.Label(inner, text="Benutzer auswaehlen", bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(10, "bold")).pack(anchor="w")

        users = self.db.list_users()
        self._login_map = {}
        options = []
        for u in users:
            label = f"{u['name']}  ({dbm.ROLE_LABELS.get(u['role'], u['role'])})"
            options.append(label)
            self._login_map[label] = u

        self.login_var = tk.StringVar()
        # Zuletzt verwendeten Benutzer vorauswaehlen
        last_email = self.config.get("last_user_email", "")
        preselect = None
        for label, u in self._login_map.items():
            if u["email"] == last_email:
                preselect = label
                break
        if options:
            self.login_var.set(preselect or options[0])

        combo = ttk.Combobox(inner, textvariable=self.login_var, values=options,
                             state="readonly", font=Style.font(11))
        combo.pack(fill="x", ipady=4, pady=(6, 20))

        RoundedButton(inner, text="Anmelden", command=self.do_login,
                      width=360, height=44, bg=Style.ACCENT).pack()

        # Hinweisliste verfuegbarer Konten
        tk.Label(inner, text="Verfuegbare Konten:", bg=Style.CARD, fg=Style.MUTED,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(24, 4))
        for u in users:
            tk.Label(inner, text=f"• {u['name']} - {u['title']}",
                     bg=Style.CARD, fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")

        tk.Label(wrapper, text="Gesicherter lokaler Netzwerkspeicher",
                 bg=Style.BG, fg=Style.MUTED, font=Style.font(8)).pack(side="bottom", pady=10)

    def do_login(self):
        label = self.login_var.get()
        user = getattr(self, "_login_map", {}).get(label)
        if not user:
            return
        self.current_user = user
        self.config.set("last_user_email", user["email"])
        self.active_tab = "dashboard"
        self.render()

    def do_logout(self):
        self.current_user = None
        self.selected_doc_id = None
        self.render()

    # ------------------------------------------------------------------
    # Haupt-Shell: Header + Tabs + Content
    # ------------------------------------------------------------------
    def is_lead(self):
        return self.current_user and self.current_user["role"] == dbm.ROLE_LAB_LEAD

    def build_shell(self):
        # --- Header ---
        header = tk.Frame(self.root, bg=Style.HEADER, height=64)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        left = tk.Frame(header, bg=Style.HEADER)
        left.pack(side="left", padx=20)
        tk.Label(left, text="\U0001F9EA  LabDoku DMS", bg=Style.HEADER,
                 fg=Style.HEADER_FG, font=Style.font(15, "bold")).pack(side="left")
        tk.Label(left, text=f"Kontrollsystem {APP_VERSION}", bg=Style.HEADER,
                 fg="#94a3b8", font=Style.font(9)).pack(side="left", padx=(10, 0), pady=(6, 0))

        right = tk.Frame(header, bg=Style.HEADER)
        right.pack(side="right", padx=20)
        self.clock_label = tk.Label(right, text="", bg=Style.HEADER, fg="#94a3b8",
                                    font=Style.font(9))
        self.clock_label.pack(side="left", padx=(0, 18))
        self._tick_clock()

        prof = tk.Frame(right, bg=Style.HEADER)
        prof.pack(side="left")
        tk.Label(prof, text=self.current_user["name"], bg=Style.HEADER,
                 fg=Style.HEADER_FG, font=Style.font(10, "bold")).pack(anchor="e")
        role_lbl = dbm.ROLE_LABELS.get(self.current_user["role"], self.current_user["role"])
        tk.Label(prof, text=role_lbl, bg=Style.HEADER, fg="#94a3b8",
                 font=Style.font(8)).pack(anchor="e")
        RoundedButton(right, text="Abmelden", command=self.do_logout,
                      width=96, height=32, bg="#334155").pack(side="left", padx=(16, 0))

        # --- Tab-Navigation ---
        tabbar = tk.Frame(self.root, bg=Style.CARD, height=48)
        tabbar.pack(fill="x", side="top")
        tabbar.pack_propagate(False)
        sep = tk.Frame(self.root, bg=Style.BORDER, height=1)
        sep.pack(fill="x", side="top")

        tabs = [
            ("dashboard", "\U0001F4CA  Uebersicht"),
            ("library", "\U0001F4DA  Dokumentenbibliothek"),
            ("upload", "➕  Registrieren / Hochladen"),
            ("audit", "\U0001F4DC  Audit-Trail"),
        ]
        if self.is_lead():
            tabs.append(("admin", "⚙  Lab Control Panel"))

        for key, label in tabs:
            active = (key == self.active_tab and self.selected_doc_id is None)
            fg = Style.ACCENT if active else Style.MUTED
            btn = tk.Label(tabbar, text=label, bg=Style.CARD, fg=fg,
                           font=Style.font(10, "bold" if active else "normal"),
                           padx=16, cursor="hand2")
            btn.pack(side="left", pady=8)
            btn.bind("<Button-1>", lambda e, k=key: self.navigate(k))
            if active:
                underline = tk.Frame(tabbar, bg=Style.ACCENT, height=3)
                # kleine Unterstreichung unter dem aktiven Tab
                btn.update_idletasks()

        # --- Content-Bereich (scrollbar) ---
        self.content_outer = tk.Frame(self.root, bg=Style.BG)
        self.content_outer.pack(fill="both", expand=True)

        # Toast-Bereich (oben)
        self.toast_label = tk.Label(self.content_outer, text="", bg=Style.BG,
                                    font=Style.font(10, "bold"))
        # wird nur bei Bedarf gepackt

        self.content = tk.Frame(self.content_outer, bg=Style.BG)
        self.content.pack(fill="both", expand=True)

        # --- Footer ---
        footer = tk.Frame(self.root, bg=Style.CARD, height=26)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        tk.Label(footer, text="© LabDoku - Gesicherter lokaler Netzwerkspeicher (Online)",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(8)).pack(side="left", padx=16)
        tk.Label(footer, text=f"Datenbank: {self.config.db_path}",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(8)).pack(side="right", padx=16)

        self.render_content()

    def _tick_clock(self):
        if hasattr(self, "clock_label") and self.clock_label.winfo_exists():
            now = datetime.datetime.now().strftime("Laborzeit  %d.%m.%Y  %H:%M:%S")
            self.clock_label.config(text=now)
            self._clock_job = self.root.after(1000, self._tick_clock)

    def render_content(self):
        for child in self.content.winfo_children():
            child.destroy()
        if self.selected_doc_id is not None:
            self.build_detail(self.selected_doc_id)
            return
        if self.active_tab == "dashboard":
            self.build_dashboard()
        elif self.active_tab == "library":
            self.build_library()
        elif self.active_tab == "upload":
            self.build_upload()
        elif self.active_tab == "audit":
            self.build_audit()
        elif self.active_tab == "admin" and self.is_lead():
            self.build_admin()

    # ------------------------------------------------------------------
    # Scroll-Helfer: liefert einen scrollbaren Innenframe
    # ------------------------------------------------------------------
    def make_scrollable(self, parent):
        canvas = tk.Canvas(parent, bg=Style.BG, highlightthickness=0)
        vbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=Style.BG)
        inner_id = canvas.create_window((0, 0), window=inner, anchor="nw")

        def _on_config(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        inner.bind("<Configure>", _on_config)

        def _on_canvas_config(event):
            canvas.itemconfig(inner_id, width=event.width)
        canvas.bind("<Configure>", _on_canvas_config)

        def _on_wheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", _on_wheel)
        canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))

        canvas.configure(yscrollcommand=vbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        vbar.pack(side="right", fill="y")
        return inner

    # ------------------------------------------------------------------
    # Toast-Benachrichtigung
    # ------------------------------------------------------------------
    def toast(self, message, kind="success"):
        color = Style.STATUS_APPROVED if kind == "success" else Style.STATUS_ARCHIVED
        self.toast_label.config(text="  " + message, bg=color, fg="#ffffff",
                                anchor="w")
        self.toast_label.pack(fill="x", side="top", before=self.content, ipady=8)
        if self._toast_job:
            try:
                self.root.after_cancel(self._toast_job)
            except Exception:
                pass
        self._toast_job = self.root.after(3500, self._hide_toast)

    def _hide_toast(self):
        try:
            self.toast_label.pack_forget()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Wiederkehrende UI-Bausteine
    # ------------------------------------------------------------------
    def card(self, parent, pad=16):
        c = tk.Frame(parent, bg=Style.CARD, highlightbackground=Style.BORDER,
                     highlightthickness=1)
        inner = tk.Frame(c, bg=Style.CARD)
        inner.pack(fill="both", expand=True, padx=pad, pady=pad)
        c._inner = inner
        return c

    def section_title(self, parent, text):
        tk.Label(parent, text=text, bg=Style.CARD, fg=Style.HEADER,
                 font=Style.font(12, "bold")).pack(anchor="w", pady=(0, 10))

    # ==================================================================
    # DASHBOARD
    # ==================================================================
    def build_dashboard(self):
        scroll = self.make_scrollable(self.content)
        pad = tk.Frame(scroll, bg=Style.BG)
        pad.pack(fill="both", expand=True, padx=24, pady=20)

        tk.Label(pad, text=f"Willkommen, {self.current_user['name']}", bg=Style.BG,
                 fg=Style.HEADER, font=Style.font(18, "bold")).pack(anchor="w")
        tk.Label(pad, text="Qualitaets-Uebersicht Ihres Labors", bg=Style.BG,
                 fg=Style.MUTED, font=Style.font(10)).pack(anchor="w", pady=(0, 16))

        # Kennzahlen-Kacheln
        stats = self.db.dashboard_stats()
        cards = tk.Frame(pad, bg=Style.BG)
        cards.pack(fill="x", pady=(0, 20))
        tiles = [
            ("Reviews ueberfaellig", stats["overdue"], Style.OVERDUE),
            ("Entwurf / In Pruefung", stats["in_progress"], Style.STATUS_IN_REVIEW),
            ("Freigegebene SOPs", stats["approved"], Style.STATUS_APPROVED),
            ("Aktive Mitglieder", stats["members"], Style.HEADER),
        ]
        for i, (label, value, color) in enumerate(tiles):
            tile = tk.Frame(cards, bg=Style.CARD, highlightbackground=Style.BORDER,
                            highlightthickness=1)
            tile.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 12, 0))
            cards.grid_columnconfigure(i, weight=1)
            bar = tk.Frame(tile, bg=color, width=6)
            bar.pack(side="left", fill="y")
            info = tk.Frame(tile, bg=Style.CARD)
            info.pack(side="left", fill="both", expand=True, padx=16, pady=14)
            tk.Label(info, text=str(value), bg=Style.CARD, fg=color,
                     font=Style.font(26, "bold")).pack(anchor="w")
            tk.Label(info, text=label, bg=Style.CARD, fg=Style.MUTED,
                     font=Style.font(9)).pack(anchor="w")

        # Zweispaltig: links Warnungen/Updates, rechts Kategorien
        columns = tk.Frame(pad, bg=Style.BG)
        columns.pack(fill="both", expand=True)
        columns.grid_columnconfigure(0, weight=2)
        columns.grid_columnconfigure(1, weight=1)

        left = tk.Frame(columns, bg=Style.BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        right = tk.Frame(columns, bg=Style.BG)
        right.grid(row=0, column=1, sticky="nsew")

        # Rollenabhaengige Warnbox
        if self.is_lead():
            overdue_docs = [d for d in self.db.list_documents() if self.db.is_overdue(d)]
            self._dashboard_list(left, "⚠  Ueberfaellige Reviews",
                                 overdue_docs, Style.WARN_BG, Style.OVERDUE,
                                 empty="Keine ueberfaelligen Reviews. Alles konform.")
        else:
            unread = self.db.unread_required_for_user(self.current_user["id"])
            self._dashboard_list(left, "\U0001F4D6  Ungelesene Pflicht-SOPs",
                                 unread, Style.WARN_BG, Style.OVERDUE,
                                 empty="Keine ungelesenen Pflichtdokumente. Sehr gut!")

        # Neueste Updates
        recent = self.db.recent_documents(5)
        self._dashboard_list(left, "\U0001F551  Neueste Qualitaets-Updates",
                             recent, Style.CARD, Style.ACCENT,
                             empty="Noch keine Dokumente vorhanden.")

        # Kategorien mit Zaehlern
        catcard = self.card(right)
        self.section_title(catcard._inner, "Kategorien")
        counts = self.db.category_counts()
        if not counts:
            tk.Label(catcard._inner, text="Keine Kategorien.", bg=Style.CARD,
                     fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")
        for cat, n in counts.items():
            row = tk.Frame(catcard._inner, bg=Style.CARD, cursor="hand2")
            row.pack(fill="x", pady=2)
            tk.Label(row, text=cat, bg=Style.CARD, fg=Style.TEXT,
                     font=Style.font(10)).pack(side="left")
            tk.Label(row, text=str(n), bg="#e2e8f0", fg=Style.TEXT,
                     font=Style.font(9, "bold"), padx=8).pack(side="right")
            for w in (row,):
                w.bind("<Button-1>", lambda e, c=cat: self._go_library_category(c))
        catcard.pack(fill="x")

    def _go_library_category(self, category):
        self.filter_category.set(category)
        self.navigate("library")

    def _dashboard_list(self, parent, title, docs, bg, accent, empty=""):
        c = tk.Frame(parent, bg=Style.CARD, highlightbackground=Style.BORDER,
                     highlightthickness=1)
        c.pack(fill="x", pady=(0, 12))
        head = tk.Frame(c, bg=bg)
        head.pack(fill="x")
        tk.Label(head, text=title, bg=bg, fg=accent,
                 font=Style.font(11, "bold")).pack(anchor="w", padx=16, pady=8)
        body = tk.Frame(c, bg=Style.CARD)
        body.pack(fill="x", padx=16, pady=(8, 12))
        if not docs:
            tk.Label(body, text=empty, bg=Style.CARD, fg=Style.MUTED,
                     font=Style.font(9)).pack(anchor="w")
            return
        for d in docs:
            row = tk.Frame(body, bg=Style.CARD, cursor="hand2")
            row.pack(fill="x", pady=3)
            dot = tk.Label(row, text="●", bg=Style.CARD,
                           fg=STATUS_COLORS.get(d["status"], Style.MUTED),
                           font=Style.font(9))
            dot.pack(side="left", padx=(0, 8))
            txt = tk.Label(row, text=d["title"], bg=Style.CARD, fg=Style.TEXT,
                           font=Style.font(10), anchor="w")
            txt.pack(side="left")
            meta = tk.Label(row, text=dbm.STATUS_LABELS.get(d["status"], d["status"]),
                            bg=Style.CARD, fg=Style.MUTED, font=Style.font(8))
            meta.pack(side="right")
            for w in (row, dot, txt, meta):
                w.bind("<Button-1>", lambda e, i=d["id"]: self.open_document(i))

    # ==================================================================
    # DOKUMENTENBIBLIOTHEK
    # ==================================================================
    def build_library(self):
        wrap = tk.Frame(self.content, bg=Style.BG)
        wrap.pack(fill="both", expand=True, padx=24, pady=20)

        tk.Label(wrap, text="Dokumentenbibliothek", bg=Style.BG, fg=Style.HEADER,
                 font=Style.font(18, "bold")).pack(anchor="w", pady=(0, 12))

        # Filterleiste
        fbar = tk.Frame(wrap, bg=Style.CARD, highlightbackground=Style.BORDER,
                        highlightthickness=1)
        fbar.pack(fill="x", pady=(0, 12))
        fin = tk.Frame(fbar, bg=Style.CARD)
        fin.pack(fill="x", padx=12, pady=10)

        tk.Label(fin, text="Suche", bg=Style.CARD, fg=Style.MUTED,
                 font=Style.font(9)).grid(row=0, column=0, sticky="w")
        search_entry = tk.Entry(fin, textvariable=self.filter_search,
                                font=Style.font(10), width=24)
        search_entry.grid(row=1, column=0, padx=(0, 12), sticky="w")
        search_entry.bind("<KeyRelease>", lambda e: self._refresh_library_table())

        cats = ["Alle"] + self.db.list_categories()
        self._combo_filter(fin, "Kategorie", self.filter_category, cats, col=1)

        if self.is_lead():
            statuses = ["Alle"] + list(dbm.STATUS_LABELS.values())
            self._combo_filter(fin, "Status", self.filter_status, statuses, col=2)

        tags = ["Alle"] + self.db.list_tags()
        self._combo_filter(fin, "Tag", self.filter_tag, tags, col=3)

        self._combo_filter(fin, "Ueberpruefung", self.filter_review,
                           ["Alle", "Ueberfaellig", "Konform"], col=4)

        RoundedButton(fin, text="Zuruecksetzen", command=self._reset_filters,
                      width=140, height=32, bg="#64748b").grid(row=1, column=5, padx=(12, 0))

        # Tabelle
        table_frame = tk.Frame(wrap, bg=Style.CARD, highlightbackground=Style.BORDER,
                               highlightthickness=1)
        table_frame.pack(fill="both", expand=True)

        cols = ("title", "category", "version", "review", "status")
        self.lib_tree = ttk.Treeview(table_frame, columns=cols, show="headings",
                                     selectmode="browse")
        headings = {
            "title": ("Titel", 380),
            "category": ("Kategorie", 180),
            "version": ("Aktive Version", 110),
            "review": ("Naechstes Review", 140),
            "status": ("Status", 130),
        }
        for key, (text, width) in headings.items():
            self.lib_tree.heading(key, text=text)
            self.lib_tree.column(key, width=width, anchor="w")

        # Statusfarben als Zeilen-Tags
        self.lib_tree.tag_configure("overdue", foreground=Style.OVERDUE)
        vbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.lib_tree.yview)
        self.lib_tree.configure(yscrollcommand=vbar.set)
        self.lib_tree.pack(side="left", fill="both", expand=True)
        vbar.pack(side="right", fill="y")
        self.lib_tree.bind("<Double-1>", self._on_library_open)
        self.lib_tree.bind("<Return>", self._on_library_open)

        self._lib_row_ids = {}
        self._refresh_library_table()

        tk.Label(wrap, text="Tipp: Doppelklick auf eine Zeile oeffnet die Detailansicht.",
                 bg=Style.BG, fg=Style.MUTED, font=Style.font(8)).pack(anchor="w", pady=(6, 0))

    def _combo_filter(self, parent, label, var, values, col):
        tk.Label(parent, text=label, bg=Style.CARD, fg=Style.MUTED,
                 font=Style.font(9)).grid(row=0, column=col, sticky="w")
        combo = ttk.Combobox(parent, textvariable=var, values=values,
                             state="readonly", width=16, font=Style.font(9))
        combo.grid(row=1, column=col, padx=(0, 12), sticky="w")
        combo.bind("<<ComboboxSelected>>", lambda e: self._refresh_library_table())

    def _reset_filters(self):
        self.filter_search.set("")
        self.filter_category.set("Alle")
        self.filter_status.set("Alle")
        self.filter_tag.set("Alle")
        self.filter_review.set("Alle")
        self._refresh_library_table()

    def _refresh_library_table(self):
        if not hasattr(self, "lib_tree") or not self.lib_tree.winfo_exists():
            return
        self.lib_tree.delete(*self.lib_tree.get_children())
        self._lib_row_ids = {}
        docs = self.db.list_documents(viewer=self.current_user)

        search = self.filter_search.get().strip().lower()
        f_cat = self.filter_category.get()
        f_status = self.filter_status.get()
        f_tag = self.filter_tag.get()
        f_review = self.filter_review.get()

        for d in docs:
            if search and search not in d["title"].lower():
                continue
            if f_cat != "Alle" and d["category"] != f_cat:
                continue
            if f_status != "Alle" and dbm.STATUS_LABELS.get(d["status"]) != f_status:
                continue
            if f_tag != "Alle" and f_tag not in d["tags"]:
                continue
            overdue = self.db.is_overdue(d)
            if f_review == "Ueberfaellig" and not overdue:
                continue
            if f_review == "Konform" and overdue:
                continue

            active = self.db.get_active_version(d["id"])
            version = active["version"] if active else "-"
            review_txt = fmt_date(d["next_review_date"])
            if overdue:
                review_txt += "  (ueberfaellig)"
            status_txt = dbm.STATUS_LABELS.get(d["status"], d["status"])
            iid = self.lib_tree.insert(
                "", "end",
                values=(f"{self.db.display_doc_id(d['id'])}  {d['title']}",
                        d["category"], version, review_txt, status_txt),
                tags=("overdue",) if overdue else ())
            self._lib_row_ids[iid] = d["id"]

    def _on_library_open(self, event=None):
        sel = self.lib_tree.selection()
        if not sel:
            return
        doc_id = self._lib_row_ids.get(sel[0])
        if doc_id:
            self.open_document(doc_id)

    # ==================================================================
    # DETAILANSICHT
    # ==================================================================
    def build_detail(self, doc_id):
        doc = self.db.get_document(doc_id)
        if not doc:
            self.close_document()
            return
        scroll = self.make_scrollable(self.content)
        pad = tk.Frame(scroll, bg=Style.BG)
        pad.pack(fill="both", expand=True, padx=24, pady=18)

        # Zurueck-Leiste
        back = tk.Frame(pad, bg=Style.BG)
        back.pack(fill="x", pady=(0, 12))
        RoundedButton(back, text="← Zurueck", command=self.close_document,
                      width=110, height=32, bg="#64748b").pack(side="left")
        overdue = self.db.is_overdue(doc)
        if overdue:
            tk.Label(back, text="  ⚠ Review ueberfaellig", bg=Style.BG,
                     fg=Style.OVERDUE, font=Style.font(10, "bold")).pack(side="left", padx=12)

        columns = tk.Frame(pad, bg=Style.BG)
        columns.pack(fill="both", expand=True)
        columns.grid_columnconfigure(0, weight=2)
        columns.grid_columnconfigure(1, weight=1)
        left = tk.Frame(columns, bg=Style.BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        right = tk.Frame(columns, bg=Style.BG)
        right.grid(row=0, column=1, sticky="nsew")

        active = self.db.get_active_version(doc_id)

        # --- Linke Spalte: Dokument-"Reader" ---
        reader = self.card(left)
        ri = reader._inner
        status_color = STATUS_COLORS.get(doc["status"], Style.MUTED)
        topbar = tk.Frame(ri, bg=Style.CARD)
        topbar.pack(fill="x")
        tk.Label(topbar, text=self.db.display_doc_id(doc["id"]), bg=Style.CARD,
                 fg=Style.MUTED, font=Style.font(9, "bold")).pack(side="left")
        badge = make_badge(topbar, dbm.STATUS_LABELS.get(doc["status"], doc["status"]),
                           status_color)
        badge.pack(side="right")
        if active:
            tk.Label(topbar, text=f"Version {active['version']}", bg=Style.CARD,
                     fg=Style.MUTED, font=Style.font(9)).pack(side="right", padx=8)

        tk.Label(ri, text=doc["title"], bg=Style.CARD, fg=Style.HEADER,
                 font=Style.font(17, "bold"), anchor="w", justify="left",
                 wraplength=560).pack(anchor="w", pady=(10, 4))

        # Metadaten
        owner = self.db.get_user(doc["owner_id"]) if doc["owner_id"] else None
        meta = tk.Frame(ri, bg=Style.CARD)
        meta.pack(fill="x", pady=(6, 12))
        rows = [
            ("Kategorie", doc["category"] or "-"),
            ("Tags", ", ".join(doc["tags"]) or "-"),
            ("Verantwortlich", owner["name"] if owner else "-"),
            ("Pruefintervall", f"{doc['review_interval_months']} Monate"),
            ("Naechstes Review", fmt_date(doc["next_review_date"])),
            ("Quelldatei", active["file_name"] if active else "-"),
        ]
        for i, (k, v) in enumerate(rows):
            tk.Label(meta, text=k, bg=Style.CARD, fg=Style.MUTED,
                     font=Style.font(9)).grid(row=i, column=0, sticky="w", pady=2, padx=(0, 16))
            tk.Label(meta, text=v, bg=Style.CARD, fg=Style.TEXT,
                     font=Style.font(9, "bold")).grid(row=i, column=1, sticky="w", pady=2)

        # Download-Button
        if active and active["file_path"]:
            RoundedButton(ri, text="\U0001F4C4  Dokument oeffnen (PDF)",
                          command=lambda: self._open_version_file(active),
                          width=240, height=40, bg=Style.ACCENT).pack(anchor="w", pady=(4, 4))
        else:
            tk.Label(ri, text="Keine Datei hinterlegt.", bg=Style.CARD,
                     fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")
        reader.pack(fill="x", pady=(0, 14))

        # Versionshistorie
        hist = self.card(left)
        self.section_title(hist._inner, "Versionshistorie")
        vt = ttk.Treeview(hist._inner, columns=("v", "date", "author", "desc"),
                          show="headings", height=5, selectmode="browse")
        for key, (text, w) in {"v": ("Version", 80), "date": ("Datum", 110),
                               "author": ("Autor", 150), "desc": ("Aenderung", 320)}.items():
            vt.heading(key, text=text)
            vt.column(key, width=w, anchor="w")
        self._detail_version_map = {}
        for v in self.db.list_versions(doc_id):
            author = self.db.get_user(v["author_id"]) if v["author_id"] else None
            marker = "  ✓ aktiv" if v["is_active"] else ""
            iid = vt.insert("", "end", values=(
                v["version"] + marker, fmt_date(v["created_at"]),
                author["name"] if author else "-", v["change_description"]))
            self._detail_version_map[iid] = v
        vt.pack(fill="x")
        vt.bind("<Double-1>", lambda e: self._open_selected_version(vt))
        tk.Label(hist._inner, text="Doppelklick auf eine Version oeffnet die zugehoerige PDF.",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(8)).pack(anchor="w", pady=(6, 0))
        hist.pack(fill="x")

        # --- Rechte Spalte: Status + Workflow + Lesebestaetigungen ---
        self._build_detail_workflow(right, doc, active)
        self._build_detail_readers(right, doc, active)

    def _build_detail_workflow(self, parent, doc, active):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Qualitaetsstatus")
        status_color = STATUS_COLORS.get(doc["status"], Style.MUTED)
        badge = make_badge(ci, dbm.STATUS_LABELS.get(doc["status"], doc["status"]), status_color)
        badge.pack(anchor="w", pady=(0, 10))

        creator = self.db.get_user(doc["created_by"]) if doc["created_by"] else None
        tk.Label(ci, text=f"Erstellt von: {creator['name'] if creator else '-'}",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")
        tk.Label(ci, text=f"Erstellt am: {fmt_date(doc['created_at'])}",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")
        if doc["approved_by"]:
            approver = self.db.get_user(doc["approved_by"])
            tk.Label(ci, text=f"Freigegeben von: {approver['name'] if approver else '-'}",
                     bg=Style.CARD, fg=Style.STATUS_APPROVED,
                     font=Style.font(9, "bold")).pack(anchor="w", pady=(4, 0))
        if active and active["change_description"]:
            tk.Label(ci, text="Letzte Aenderung:", bg=Style.CARD, fg=Style.MUTED,
                     font=Style.font(9)).pack(anchor="w", pady=(8, 0))
            tk.Label(ci, text=active["change_description"], bg=Style.CARD, fg=Style.TEXT,
                     font=Style.font(9), wraplength=280, justify="left").pack(anchor="w")

        # Workflow-Buttons je nach Status/Rolle
        actions = tk.Frame(ci, bg=Style.CARD)
        actions.pack(fill="x", pady=(14, 0))
        status = doc["status"]
        is_lead = self.is_lead()
        is_creator = doc["created_by"] == self.current_user["id"]
        did = doc["id"]

        def wbtn(text, cmd, color):
            RoundedButton(actions, text=text, command=cmd, width=280, height=38,
                          bg=color).pack(fill="x", pady=4)

        if status == dbm.STATUS_DRAFT and (is_lead or is_creator):
            wbtn("Zur QA-Pruefung einreichen",
                 lambda: self._wf(self.db.submit_for_review, did, "Zur Pruefung eingereicht."),
                 Style.STATUS_IN_REVIEW)
        if status == dbm.STATUS_IN_REVIEW and is_lead:
            wbtn("✓ Freigeben & veroeffentlichen",
                 lambda: self._wf(self.db.approve, did, "Dokument freigegeben."),
                 Style.STATUS_APPROVED)
            wbtn("Ablehnen (zurueck zu Entwurf)",
                 lambda: self._wf(self.db.reject, did, "Dokument abgelehnt."),
                 "#f59e0b")
        if status == dbm.STATUS_APPROVED and is_lead:
            wbtn("Pruefung ohne Aenderung bestaetigen",
                 lambda: self._open_review_dialog(did), Style.ACCENT)
        # Neue Version ist immer moeglich (fuer Ersteller/Lead)
        if is_lead or is_creator:
            wbtn("➕ Neue Version hochladen",
                 lambda: self._go_upload_version(did), "#0891b2")
        if status != dbm.STATUS_ARCHIVED and is_lead:
            wbtn("Archivieren / sperren",
                 lambda: self._wf(self.db.archive, did, "Dokument archiviert."), "#64748b")
        if status == dbm.STATUS_ARCHIVED and is_lead:
            wbtn("Entsperren / reaktivieren",
                 lambda: self._wf(self.db.unlock, did, "Dokument entsperrt."), Style.STATUS_IN_REVIEW)
        if is_lead:
            wbtn("\U0001F5D1  Dokument loeschen",
                 lambda: self._delete_document(did), Style.STATUS_ARCHIVED)
        c.pack(fill="x", pady=(0, 14))

    def _build_detail_readers(self, parent, doc, active):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Mitarbeiter-Bestaetigungen")

        read_ids, pending_ids = self.db.get_read_status(doc["id"])
        total = len(read_ids) + len(pending_ids)

        # Bestaetigen-Button, falls der aktuelle Nutzer Pflichtleser ist
        if self.current_user["id"] in doc["required_readers"]:
            if self.db.has_confirmed_active(self.current_user["id"], doc["id"]):
                tk.Label(ci, text="✓ Sie haben die aktive Version bestaetigt.",
                         bg=Style.CARD, fg=Style.STATUS_APPROVED,
                         font=Style.font(9, "bold")).pack(anchor="w", pady=(0, 8))
            elif doc["status"] == dbm.STATUS_APPROVED:
                RoundedButton(ci, text="✓ Gelesen bestaetigen",
                              command=lambda: self._confirm_read(doc["id"]),
                              width=280, height=38, bg=Style.STATUS_APPROVED).pack(fill="x", pady=(0, 8))
            else:
                tk.Label(ci, text="Bestaetigung erst nach Freigabe moeglich.",
                         bg=Style.CARD, fg=Style.MUTED, font=Style.font(9)).pack(anchor="w", pady=(0, 8))

        tk.Label(ci, text=f"{len(read_ids)} gelesen / {len(pending_ids)} ausstehend",
                 bg=Style.CARD, fg=Style.TEXT, font=Style.font(10, "bold")).pack(anchor="w")

        if total == 0:
            tk.Label(ci, text="Keine Pflichtleser definiert.", bg=Style.CARD,
                     fg=Style.MUTED, font=Style.font(9)).pack(anchor="w", pady=(4, 0))
        else:
            if read_ids:
                tk.Label(ci, text="Bestaetigt:", bg=Style.CARD, fg=Style.STATUS_APPROVED,
                         font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 0))
                for uid in read_ids:
                    u = self.db.get_user(uid)
                    if u:
                        tk.Label(ci, text=f"  ✓ {u['name']}", bg=Style.CARD,
                                 fg=Style.TEXT, font=Style.font(9)).pack(anchor="w")
            if pending_ids:
                tk.Label(ci, text="Ausstehend:", bg=Style.CARD, fg=Style.OVERDUE,
                         font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 0))
                for uid in pending_ids:
                    u = self.db.get_user(uid)
                    if u:
                        tk.Label(ci, text=f"  ○ {u['name']}", bg=Style.CARD,
                                 fg=Style.MUTED, font=Style.font(9)).pack(anchor="w")
        c.pack(fill="x")

    # --- Workflow-Aktionen ---
    def _wf(self, func, doc_id, success_msg):
        try:
            func(self.current_user, doc_id)
            self.toast(success_msg, "success")
            self.render_content()
        except (dbm.PermissionError_, dbm.ValidationError) as e:
            self.toast(str(e), "error")

    def _confirm_read(self, doc_id):
        try:
            self.db.confirm_read(self.current_user, doc_id)
            self.toast("Lesebestaetigung gespeichert.", "success")
            self.render_content()
        except (dbm.PermissionError_, dbm.ValidationError) as e:
            self.toast(str(e), "error")

    def _delete_document(self, doc_id):
        doc = self.db.get_document(doc_id)
        if not doc:
            return
        if not messagebox.askyesno(
                "Dokument loeschen",
                f"'{doc['title']}' wirklich unwiderruflich loeschen?\n"
                "Alle Versionen, Dateien und Lesebestaetigungen gehen verloren."):
            return
        try:
            files = self.db.delete_document(self.current_user, doc_id)
            for fp in files:
                try:
                    if fp and os.path.exists(fp):
                        os.remove(fp)
                except Exception:
                    pass
            self.toast("Dokument geloescht.", "success")
            self.close_document()
        except (dbm.PermissionError_, dbm.ValidationError) as e:
            self.toast(str(e), "error")

    def _open_review_dialog(self, doc_id):
        note = simpledialog.askstring(
            "Pruefung bestaetigen",
            "Pruefnotiz (Pflicht) - bestaetigt Pruefung ohne inhaltliche Aenderung:",
            parent=self.root)
        if note is None:
            return
        try:
            self.db.complete_review(self.current_user, doc_id, note)
            self.toast("Pruefung bestaetigt, naechstes Review neu berechnet.", "success")
            self.render_content()
        except (dbm.PermissionError_, dbm.ValidationError) as e:
            self.toast(str(e), "error")

    def _open_version_file(self, version):
        if not open_file_external(version["file_path"]):
            self.toast("Datei konnte nicht geoeffnet werden (nicht gefunden).", "error")

    def _open_selected_version(self, tree):
        sel = tree.selection()
        if not sel:
            return
        v = self._detail_version_map.get(sel[0])
        if v:
            self._open_version_file(v)

    def _go_upload_version(self, doc_id):
        self._prefill_version_doc = doc_id
        self.selected_doc_id = None
        self.active_tab = "upload"
        self.render()

    # ==================================================================
    # UPLOAD / REGISTRIEREN
    # ==================================================================
    def build_upload(self):
        scroll = self.make_scrollable(self.content)
        pad = tk.Frame(scroll, bg=Style.BG)
        pad.pack(fill="both", expand=True, padx=24, pady=20)

        tk.Label(pad, text="Registrieren / Hochladen", bg=Style.BG, fg=Style.HEADER,
                 font=Style.font(18, "bold")).pack(anchor="w", pady=(0, 12))

        columns = tk.Frame(pad, bg=Style.BG)
        columns.pack(fill="both", expand=True)
        columns.grid_columnconfigure(0, weight=1)
        columns.grid_columnconfigure(1, weight=1)
        left = tk.Frame(columns, bg=Style.BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        right = tk.Frame(columns, bg=Style.BG)
        right.grid(row=0, column=1, sticky="nsew")

        self._build_new_document_form(left)
        self._build_new_version_form(right)

    def _labeled_entry(self, parent, label, var=None, width=30):
        tk.Label(parent, text=label, bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        entry = tk.Entry(parent, textvariable=var, font=Style.font(10), width=width)
        entry.pack(fill="x")
        return entry

    def _labeled_combo(self, parent, label, values, default=None):
        tk.Label(parent, text=label, bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        var = tk.StringVar(value=default if default is not None else (values[0] if values else ""))
        combo = ttk.Combobox(parent, textvariable=var, values=values,
                             state="readonly", font=Style.font(10))
        combo.pack(fill="x")
        return var, combo

    def _multiselect(self, parent, label, items, height=4):
        """Listbox mit Mehrfachauswahl. `items` = Liste (id, anzeige)."""
        tk.Label(parent, text=label, bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        lb = tk.Listbox(parent, selectmode="multiple", height=height,
                        font=Style.font(9), exportselection=False,
                        highlightthickness=1, highlightbackground=Style.BORDER)
        for _id, text in items:
            lb.insert("end", text)
        lb.pack(fill="x")
        lb._item_ids = [i for i, _ in items]
        return lb

    def _build_new_document_form(self, parent):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Neues Dokument registrieren")

        title_var = tk.StringVar()
        self._labeled_entry(ci, "Titel *", title_var)

        cats = self.db.list_categories()
        cat_var, _ = self._labeled_combo(ci, "Kategorie", cats)

        intervals = [str(m) for m in self.db.list_intervals()]
        interval_var, _ = self._labeled_combo(ci, "Pruefintervall (Monate)", intervals,
                                              default="12" if "12" in intervals else (intervals[0] if intervals else "12"))

        users = self.db.list_users()
        owner_items = [(u["id"], f"{u['name']} ({dbm.ROLE_LABELS.get(u['role'], u['role'])})") for u in users]
        owner_labels = [t for _, t in owner_items]
        owner_var, _ = self._labeled_combo(ci, "Dokumentenverantwortlicher", owner_labels)
        owner_id_by_label = {t: i for i, t in owner_items}

        tags_lb = self._multiselect(ci, "Tags (Mehrfachauswahl)",
                                    [(t, t) for t in self.db.list_tags()], height=4)
        newtags_var = tk.StringVar()
        self._labeled_entry(ci, "Neue Tags (Komma-getrennt)", newtags_var)

        version_var = tk.StringVar(value="1.0")
        self._labeled_entry(ci, "Erste Versionsnummer", version_var)

        readers_lb = self._multiselect(ci, "Pflichtleser (Mehrfachauswahl)",
                                       [(u["id"], u["name"]) for u in users], height=4)

        tk.Label(ci, text="Aenderungsbeschreibung", bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        desc_text = tk.Text(ci, height=3, font=Style.font(10),
                            highlightthickness=1, highlightbackground=Style.BORDER)
        desc_text.pack(fill="x")

        file_var = tk.StringVar(value="Keine Datei gewaehlt")
        selected = {"path": None}
        frow = tk.Frame(ci, bg=Style.CARD)
        frow.pack(fill="x", pady=(10, 0))
        RoundedButton(frow, text="PDF waehlen *",
                      command=lambda: self._pick_pdf(file_var, selected),
                      width=130, height=34, bg="#0891b2").pack(side="left")
        tk.Label(frow, textvariable=file_var, bg=Style.CARD, fg=Style.MUTED,
                 font=Style.font(9)).pack(side="left", padx=10)

        def submit():
            tags = [tags_lb._item_ids[i] for i in tags_lb.curselection()]
            tags += [t.strip() for t in newtags_var.get().split(",") if t.strip()]
            readers = [readers_lb._item_ids[i] for i in readers_lb.curselection()]
            owner_id = owner_id_by_label.get(owner_var.get())
            desc = desc_text.get("1.0", "end").strip()
            if not selected["path"]:
                self.toast("Bitte eine PDF-Datei waehlen.", "error")
                return
            try:
                stored = self._store_upload(selected["path"])
                self.db.create_document(
                    actor=self.current_user, title=title_var.get(),
                    category=cat_var.get(), tags=tags,
                    review_interval_months=interval_var.get(), owner_id=owner_id,
                    required_readers=readers, first_version=version_var.get(),
                    change_description=desc or "Erstversion",
                    file_name=os.path.basename(selected["path"]), file_path=stored)
                self.toast("Dokument registriert (Status: Entwurf).", "success")
                self.navigate("library")
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(ci, text="Dokument registrieren", command=submit,
                      width=280, height=42, bg=Style.ACCENT).pack(anchor="w", pady=(14, 0))
        c.pack(fill="both", expand=True)

    def _build_new_version_form(self, parent):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Neue Version hochladen")

        # nur Dokumente, die der Nutzer bearbeiten darf
        docs = self.db.list_documents(viewer=self.current_user)
        doc_items = [(d["id"], f"{self.db.display_doc_id(d['id'])}  {d['title']}") for d in docs]
        doc_labels = ["- Zieldokument waehlen -"] + [t for _, t in doc_items]
        id_by_label = {t: i for i, t in doc_items}

        tk.Label(ci, text="Zieldokument", bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        target_var = tk.StringVar(value=doc_labels[0])
        target_combo = ttk.Combobox(ci, textvariable=target_var, values=doc_labels,
                                    state="readonly", font=Style.font(10))
        target_combo.pack(fill="x")

        # Vorbelegung, falls aus Detailansicht gekommen
        prefill = getattr(self, "_prefill_version_doc", None)
        if prefill:
            for lbl, i in id_by_label.items():
                if i == prefill:
                    target_var.set(lbl)
                    break
            self._prefill_version_doc = None

        version_var = tk.StringVar()
        self._labeled_entry(ci, "Neue Versionsnummer *", version_var)

        tk.Label(ci, text="Aenderungsbeschreibung *", bg=Style.CARD, fg=Style.TEXT,
                 font=Style.font(9, "bold")).pack(anchor="w", pady=(8, 2))
        desc_text = tk.Text(ci, height=3, font=Style.font(10),
                            highlightthickness=1, highlightbackground=Style.BORDER)
        desc_text.pack(fill="x")

        file_var = tk.StringVar(value="Keine Datei gewaehlt")
        selected = {"path": None}
        frow = tk.Frame(ci, bg=Style.CARD)
        frow.pack(fill="x", pady=(10, 0))
        RoundedButton(frow, text="PDF waehlen *",
                      command=lambda: self._pick_pdf(file_var, selected),
                      width=130, height=34, bg="#0891b2").pack(side="left")
        tk.Label(frow, textvariable=file_var, bg=Style.CARD, fg=Style.MUTED,
                 font=Style.font(9)).pack(side="left", padx=10)

        tk.Label(ci, text="Hinweis: Eine neue Version setzt das Dokument zurueck auf "
                          "'Entwurf' und muss neu freigegeben werden.",
                 bg=Style.CARD, fg=Style.MUTED, font=Style.font(8), wraplength=320,
                 justify="left").pack(anchor="w", pady=(10, 0))

        def submit():
            doc_id = id_by_label.get(target_var.get())
            if not doc_id:
                self.toast("Bitte ein Zieldokument waehlen.", "error")
                return
            if not selected["path"]:
                self.toast("Bitte eine PDF-Datei waehlen.", "error")
                return
            desc = desc_text.get("1.0", "end").strip()
            try:
                stored = self._store_upload(selected["path"])
                self.db.add_version(
                    actor=self.current_user, doc_id=doc_id,
                    version=version_var.get(), change_description=desc,
                    file_name=os.path.basename(selected["path"]), file_path=stored)
                self.toast("Neue Version hochgeladen (Status: Entwurf).", "success")
                self.open_document(doc_id)
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(ci, text="Version hochladen", command=submit,
                      width=280, height=42, bg=Style.ACCENT).pack(anchor="w", pady=(14, 0))
        c.pack(fill="both", expand=True)

    def _pick_pdf(self, file_var, selected):
        path = filedialog.askopenfilename(
            title="PDF-Dokument waehlen",
            filetypes=[("PDF-Dateien", "*.pdf"), ("Alle Dateien", "*.*")])
        if path:
            selected["path"] = path
            file_var.set(os.path.basename(path))

    def _store_upload(self, source_path):
        """Kopiert die gewaehlte Datei in den uploads-Ordner (Zeitstempel-Praefix)."""
        self.config.ensure_dirs()
        base = os.path.basename(source_path)
        safe = "".join(ch if ch.isalnum() or ch in "._- " else "_" for ch in base)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = os.path.join(self.config.uploads_dir, f"{stamp}_{safe}")
        shutil.copy2(source_path, dest)
        return dest

    # ==================================================================
    # AUDIT-TRAIL
    # ==================================================================
    def build_audit(self):
        wrap = tk.Frame(self.content, bg=Style.BG)
        wrap.pack(fill="both", expand=True, padx=24, pady=20)

        top = tk.Frame(wrap, bg=Style.BG)
        top.pack(fill="x", pady=(0, 12))
        tk.Label(top, text="Qualitaets-Audit-Trail", bg=Style.BG, fg=Style.HEADER,
                 font=Style.font(18, "bold")).pack(side="left")
        RoundedButton(top, text="Als CSV exportieren", command=self._export_audit,
                      width=170, height=34, bg="#0891b2").pack(side="right")

        tk.Label(wrap, text="Unveraenderliches Aktivitaetsprotokoll (FDA 21 CFR Part 11 orientiert).",
                 bg=Style.BG, fg=Style.MUTED, font=Style.font(9)).pack(anchor="w", pady=(0, 10))

        table_frame = tk.Frame(wrap, bg=Style.CARD, highlightbackground=Style.BORDER,
                               highlightthickness=1)
        table_frame.pack(fill="both", expand=True)
        cols = ("time", "user", "action", "doc", "details")
        tree = ttk.Treeview(table_frame, columns=cols, show="headings")
        for key, (text, w) in {"time": ("Zeitstempel", 150), "user": ("Bediener", 180),
                               "action": ("Aktion", 170), "doc": ("Dokument", 200),
                               "details": ("Details", 420)}.items():
            tree.heading(key, text=text)
            tree.column(key, width=w, anchor="w")
        vbar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vbar.set)
        tree.pack(side="left", fill="both", expand=True)
        vbar.pack(side="right", fill="y")

        for log in self.db.list_audit_logs():
            user_txt = f"{log['username']} ({dbm.ROLE_LABELS.get(log['user_role'], log['user_role'])})"
            action_txt = dbm.ACTION_LABELS.get(log["action_type"], log["action_type"])
            details = log["details"]
            if log["old_value"] and log["new_value"]:
                details += f"  [{log['old_value']} -> {log['new_value']}]"
            doc_txt = log["document_title"] or "-"
            tree.insert("", "end", values=(fmt_datetime(log["timestamp"]), user_txt,
                                           action_txt, doc_txt, details))

    def _export_audit(self):
        import csv
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(self.config.settings_dir, f"audit_export_{stamp}.csv")
        try:
            self.config.ensure_dirs()
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(["Zeitstempel", "Bediener", "Rolle", "Aktion",
                                 "Dokument", "Details", "Alt", "Neu"])
                for log in self.db.list_audit_logs():
                    writer.writerow([
                        log["timestamp"], log["username"],
                        dbm.ROLE_LABELS.get(log["user_role"], log["user_role"]),
                        dbm.ACTION_LABELS.get(log["action_type"], log["action_type"]),
                        log["document_title"] or "", log["details"],
                        log["old_value"] or "", log["new_value"] or ""])
            self.toast(f"Audit-Trail exportiert: {os.path.basename(path)}", "success")
        except Exception as e:
            self.toast(f"Export fehlgeschlagen: {e}", "error")

    # ==================================================================
    # ADMIN / LAB CONTROL PANEL
    # ==================================================================
    def build_admin(self):
        scroll = self.make_scrollable(self.content)
        pad = tk.Frame(scroll, bg=Style.BG)
        pad.pack(fill="both", expand=True, padx=24, pady=20)

        tk.Label(pad, text="Lab Control Panel", bg=Style.BG, fg=Style.HEADER,
                 font=Style.font(18, "bold")).pack(anchor="w", pady=(0, 4))
        tk.Label(pad, text="Stammdaten und Benutzerverwaltung (nur Laborleitung).",
                 bg=Style.BG, fg=Style.MUTED, font=Style.font(10)).pack(anchor="w", pady=(0, 16))

        # Datenablage-Hinweis (Mehrplatzbetrieb)
        info = tk.Frame(pad, bg="#eff6ff", highlightbackground="#bfdbfe", highlightthickness=1)
        info.pack(fill="x", pady=(0, 16))
        tk.Label(info, text="Datenablage", bg="#eff6ff", fg=Style.ACCENT_DARK,
                 font=Style.font(9, "bold")).pack(anchor="w", padx=12, pady=(8, 0))
        tk.Label(info, text=f"Aktuelle Datenbank: {self.config.db_path}", bg="#eff6ff",
                 fg=Style.TEXT, font=Style.font(9)).pack(anchor="w", padx=12)
        tk.Label(info, text="Fuer Mehrplatzbetrieb den Datenordner in "
                            "backup/labdoku_settings.json (\"data_dir\") auf ein "
                            "gemeinsames Netzlaufwerk setzen.", bg="#eff6ff",
                 fg=Style.MUTED, font=Style.font(8), wraplength=900, justify="left").pack(
            anchor="w", padx=12, pady=(0, 8))

        columns = tk.Frame(pad, bg=Style.BG)
        columns.pack(fill="both", expand=True)
        columns.grid_columnconfigure(0, weight=1)
        columns.grid_columnconfigure(1, weight=1)
        left = tk.Frame(columns, bg=Style.BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        right = tk.Frame(columns, bg=Style.BG)
        right.grid(row=0, column=1, sticky="nsew")

        self._admin_simple_list(left, "Kategorien", self.db.list_categories(),
                                self.db.add_category, self.db.delete_category)
        self._admin_intervals(left)
        self._admin_tags(right)
        self._admin_users(right)

    def _admin_simple_list(self, parent, title, items, add_func, del_func):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, title)
        entry_var = tk.StringVar()
        row = tk.Frame(ci, bg=Style.CARD)
        row.pack(fill="x", pady=(0, 8))
        tk.Entry(row, textvariable=entry_var, font=Style.font(10)).pack(
            side="left", fill="x", expand=True)

        def add():
            try:
                add_func(self.current_user, entry_var.get())
                self.toast(f"{title[:-1] if title.endswith('n') else title} hinzugefuegt.", "success")
                self.render_content()
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(row, text="+", command=add, width=44, height=32,
                      bg=Style.ACCENT).pack(side="left", padx=(8, 0))

        for item in items:
            irow = tk.Frame(ci, bg=Style.CARD)
            irow.pack(fill="x", pady=1)
            tk.Label(irow, text=item, bg=Style.CARD, fg=Style.TEXT,
                     font=Style.font(10)).pack(side="left")

            def make_del(it):
                def _del():
                    try:
                        del_func(self.current_user, it)
                        self.toast("Geloescht.", "success")
                        self.render_content()
                    except (dbm.PermissionError_, dbm.ValidationError) as e:
                        self.toast(str(e), "error")
                return _del

            tk.Label(irow, text="loeschen", bg=Style.CARD, fg=Style.OVERDUE,
                     font=Style.font(8), cursor="hand2").pack(side="right")
            irow.winfo_children()[-1].bind("<Button-1>", lambda e, f=make_del(item): f())
        c.pack(fill="x", pady=(0, 14))

    def _admin_intervals(self, parent):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Pruefintervalle (Monate)")
        entry_var = tk.StringVar()
        row = tk.Frame(ci, bg=Style.CARD)
        row.pack(fill="x", pady=(0, 8))
        tk.Entry(row, textvariable=entry_var, font=Style.font(10)).pack(
            side="left", fill="x", expand=True)

        def add():
            try:
                self.db.add_interval(self.current_user, entry_var.get())
                self.toast("Intervall hinzugefuegt.", "success")
                self.render_content()
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(row, text="+", command=add, width=44, height=32,
                      bg=Style.ACCENT).pack(side="left", padx=(8, 0))

        for m in self.db.list_intervals():
            irow = tk.Frame(ci, bg=Style.CARD)
            irow.pack(fill="x", pady=1)
            tk.Label(irow, text=f"{m} Monate", bg=Style.CARD, fg=Style.TEXT,
                     font=Style.font(10)).pack(side="left")
            lbl = tk.Label(irow, text="loeschen", bg=Style.CARD, fg=Style.OVERDUE,
                           font=Style.font(8), cursor="hand2")
            lbl.pack(side="right")

            def make_del(months):
                def _del():
                    try:
                        self.db.delete_interval(self.current_user, months)
                        self.toast("Geloescht.", "success")
                        self.render_content()
                    except (dbm.PermissionError_, dbm.ValidationError) as e:
                        self.toast(str(e), "error")
                return _del
            lbl.bind("<Button-1>", lambda e, f=make_del(m): f())
        c.pack(fill="x", pady=(0, 14))

    def _admin_tags(self, parent):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Tags")
        entry_var = tk.StringVar()
        row = tk.Frame(ci, bg=Style.CARD)
        row.pack(fill="x", pady=(0, 8))
        tk.Entry(row, textvariable=entry_var, font=Style.font(10)).pack(
            side="left", fill="x", expand=True)

        def add():
            try:
                self.db.add_tag(self.current_user, entry_var.get())
                self.toast("Tag(s) hinzugefuegt.", "success")
                self.render_content()
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(row, text="+", command=add, width=44, height=32,
                      bg=Style.ACCENT).pack(side="left", padx=(8, 0))

        chips = tk.Frame(ci, bg=Style.CARD)
        chips.pack(fill="x")
        for t in self.db.list_tags():
            n = self.db.count_tag_usage(t)
            chip = tk.Frame(chips, bg="#e2e8f0")
            chip.pack(side="left", padx=3, pady=3)
            tk.Label(chip, text=f"{t} ({n})", bg="#e2e8f0", fg=Style.TEXT,
                     font=Style.font(9)).pack(side="left", padx=(6, 2), pady=2)
            x = tk.Label(chip, text="✕", bg="#e2e8f0", fg=Style.OVERDUE,
                         font=Style.font(8, "bold"), cursor="hand2")
            x.pack(side="left", padx=(0, 6))

            def make_del(tag):
                def _del():
                    try:
                        self.db.delete_tag(self.current_user, tag)
                        self.toast("Tag geloescht.", "success")
                        self.render_content()
                    except (dbm.PermissionError_, dbm.ValidationError) as e:
                        self.toast(str(e), "error")
                return _del
            x.bind("<Button-1>", lambda e, f=make_del(t): f())
        c.pack(fill="x", pady=(0, 14))

    def _admin_users(self, parent):
        c = self.card(parent)
        ci = c._inner
        self.section_title(ci, "Mitarbeiterverzeichnis")

        # Registrierungsformular
        name_var = tk.StringVar()
        title_var = tk.StringVar()
        email_var = tk.StringVar()
        self._labeled_entry(ci, "Name", name_var)
        self._labeled_entry(ci, "Titel", title_var)
        self._labeled_entry(ci, "Login / E-Mail", email_var)
        role_var, _ = self._labeled_combo(
            ci, "Rolle", [dbm.ROLE_LABELS[dbm.ROLE_EMPLOYEE], dbm.ROLE_LABELS[dbm.ROLE_LAB_LEAD]],
            default=dbm.ROLE_LABELS[dbm.ROLE_EMPLOYEE])
        role_key_by_label = {v: k for k, v in dbm.ROLE_LABELS.items()}

        def add_user():
            try:
                self.db.create_user(
                    self.current_user, name_var.get(),
                    role_key_by_label.get(role_var.get(), dbm.ROLE_EMPLOYEE),
                    title_var.get(), email_var.get())
                self.toast("Benutzer angelegt.", "success")
                self.render_content()
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(ci, text="Benutzer anlegen", command=add_user,
                      width=200, height=38, bg=Style.ACCENT).pack(anchor="w", pady=(10, 12))

        # Benutzertabelle
        tree = ttk.Treeview(ci, columns=("name", "role", "sig"), show="headings", height=6)
        for key, (text, w) in {"name": ("Name / Titel", 220), "role": ("Rolle", 120),
                               "sig": ("Signaturen", 90)}.items():
            tree.heading(key, text=text)
            tree.column(key, width=w, anchor="w")
        row_users = {}
        for u in self.db.list_users():
            iid = tree.insert("", "end", values=(
                f"{u['name']} - {u['title']}",
                dbm.ROLE_LABELS.get(u["role"], u["role"]),
                self.db.count_signatures(u["id"])))
            row_users[iid] = u
        tree.pack(fill="x")

        def del_selected():
            sel = tree.selection()
            if not sel:
                self.toast("Bitte einen Benutzer auswaehlen.", "error")
                return
            u = row_users.get(sel[0])
            if not u:
                return
            if not messagebox.askyesno("Benutzer loeschen", f"'{u['name']}' loeschen?"):
                return
            try:
                self.db.delete_user(self.current_user, u["id"])
                self.toast("Benutzer geloescht.", "success")
                self.render_content()
            except (dbm.PermissionError_, dbm.ValidationError) as e:
                self.toast(str(e), "error")

        RoundedButton(ci, text="Ausgewaehlten Benutzer loeschen", command=del_selected,
                      width=280, height=34, bg=Style.STATUS_ARCHIVED).pack(anchor="w", pady=(10, 0))
        c.pack(fill="x")

    # ------------------------------------------------------------------
    def on_close(self):
        try:
            self.config.save()
            self.db.close()
        except Exception:
            pass
        self.root.destroy()


def main():
    root = tk.Tk()
    LabDokuApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
