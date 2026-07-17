"""Haupt-App (tkinter) fuer Labor-Tycoon.

Notebook mit Tabs: Dashboard, Auftraege, Geraete, Personal, Lager, Labor.
Bewusst kompakt gehalten als Grundgeruest — jede Ansicht laesst sich ausbauen.
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog

from .. import catalog as cat
from .. import persistence
from ..engine import Engine

SPEICHER_PFAD = "labor_tycoon_save.json"


def euro(betrag: float) -> str:
    return f"{betrag:,.0f} EUR".replace(",", ".")


class LaborTycoonApp:
    def __init__(self, root: tk.Tk, engine: Engine):
        self.root = root
        self.engine = engine
        root.title("Labor-Tycoon")
        root.geometry("1000x680")

        self._baue_kopfzeile()
        self._baue_notebook()
        self.aktualisieren()

    # ------------------------------------------------------------------
    @property
    def stand(self):
        return self.engine.stand

    # -- Kopfzeile --------------------------------------------------------
    def _baue_kopfzeile(self) -> None:
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill="x")

        self.var_tag = tk.StringVar()
        self.var_kapital = tk.StringVar()
        self.var_ruf = tk.StringVar()

        ttk.Label(top, textvariable=self.var_tag, font=("Arial", 12, "bold")).pack(side="left", padx=8)
        ttk.Label(top, textvariable=self.var_kapital, font=("Arial", 12, "bold")).pack(side="left", padx=8)
        ttk.Label(top, textvariable=self.var_ruf, font=("Arial", 12, "bold")).pack(side="left", padx=8)

        ttk.Button(top, text="Laden", command=self.laden).pack(side="right", padx=4)
        ttk.Button(top, text="Speichern", command=self.speichern).pack(side="right", padx=4)
        ttk.Button(top, text="▶ Tag weiter", command=self.tag_weiter).pack(side="right", padx=12)

    # -- Notebook ---------------------------------------------------------
    def _baue_notebook(self) -> None:
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.tab_dashboard = ttk.Frame(self.nb, padding=10)
        self.tab_auftraege = ttk.Frame(self.nb, padding=10)
        self.tab_geraete = ttk.Frame(self.nb, padding=10)
        self.tab_personal = ttk.Frame(self.nb, padding=10)
        self.tab_lager = ttk.Frame(self.nb, padding=10)
        self.tab_labor = ttk.Frame(self.nb, padding=10)

        self.nb.add(self.tab_dashboard, text="Dashboard")
        self.nb.add(self.tab_auftraege, text="Auftraege")
        self.nb.add(self.tab_geraete, text="Geraete")
        self.nb.add(self.tab_personal, text="Personal")
        self.nb.add(self.tab_lager, text="Lager")
        self.nb.add(self.tab_labor, text="Labor")

        self._baue_dashboard()
        self._baue_auftraege()
        self._baue_geraete()
        self._baue_personal()
        self._baue_lager()
        self._baue_labor()

    # ==================================================================
    # DASHBOARD
    # ==================================================================
    def _baue_dashboard(self) -> None:
        f = self.tab_dashboard
        self.dash_kennzahlen = ttk.Label(f, font=("Arial", 11), justify="left")
        self.dash_kennzahlen.pack(anchor="w", pady=(0, 10))

        ttk.Label(f, text="Ereignisprotokoll", font=("Arial", 11, "bold")).pack(anchor="w")
        self.log_box = tk.Text(f, height=22, wrap="word")
        self.log_box.pack(fill="both", expand=True)
        self.log_box.configure(state="disabled")

    def _refresh_dashboard(self) -> None:
        s = self.stand
        laufend = sum(1 for a in s.auftraege if a.status == "laufend")
        offen = sum(1 for a in s.auftraege if a.status == "offen")
        geraete_bereit = sum(1 for g in s.geraete if g.status == "bereit")
        text = (
            f"Team: {len(s.mitarbeiter)} Mitarbeiter    "
            f"Geraete: {len(s.geraete)} ({geraete_bereit} bereit)    "
            f"Bereiche: {len(s.bereiche)}\n"
            f"Auftraege: {laufend} laufend, {offen} eingeplant offen, "
            f"{len(s.markt)} im Markt verfuegbar"
        )
        self.dash_kennzahlen.configure(text=text)

        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.insert("end", "\n".join(reversed(s.log[-60:])))
        self.log_box.configure(state="disabled")

    # ==================================================================
    # AUFTRAEGE
    # ==================================================================
    def _baue_auftraege(self) -> None:
        f = self.tab_auftraege
        links = ttk.LabelFrame(f, text="Markt (verfuegbar)", padding=6)
        links.pack(side="left", fill="both", expand=True, padx=(0, 5))
        rechts = ttk.LabelFrame(f, text="Meine Auftraege", padding=6)
        rechts.pack(side="left", fill="both", expand=True, padx=(5, 0))

        self.markt_tree = self._tree(links,
            ("kunde", "methode", "proben", "preis", "deadline", "mind"),
            ("Kunde", "Methode", "Proben", "Preis", "Deadline", "Min-Q"))
        ttk.Button(links, text="Auftrag annehmen", command=self._annehmen).pack(pady=4)

        self.auftrag_tree = self._tree(rechts,
            ("methode", "proben", "fortschritt", "preis", "deadline", "status"),
            ("Methode", "Proben", "Fortschritt", "Preis", "Deadline", "Status"))
        ttk.Button(rechts, text="Einplanen (Geraet/Personal)",
                   command=self._einplanen_dialog).pack(pady=4)

    def _refresh_auftraege(self) -> None:
        self.markt_tree.delete(*self.markt_tree.get_children())
        for a in self.stand.markt:
            self.markt_tree.insert("", "end", iid=a.id, values=(
                a.kunde, cat.methode(a.methode_id).name, a.proben,
                euro(a.preis), f"Tag {a.deadline_tag}",
                f"{a.mindestqualitaet:.0f}"))

        self.auftrag_tree.delete(*self.auftrag_tree.get_children())
        for a in self.stand.auftraege:
            if a.status in ("abgerechnet", "storniert"):
                continue
            self.auftrag_tree.insert("", "end", iid=a.id, values=(
                cat.methode(a.methode_id).name, a.proben,
                f"{a.proben_erledigt}/{a.proben}", euro(a.preis),
                f"Tag {a.deadline_tag}", a.status))

    def _annehmen(self) -> None:
        sel = self.markt_tree.selection()
        if not sel:
            return
        self.engine.auftrag_annehmen(sel[0])
        self.aktualisieren()

    def _einplanen_dialog(self) -> None:
        sel = self.auftrag_tree.selection()
        if not sel:
            return
        a = next((x for x in self.stand.auftraege if x.id == sel[0]), None)
        if not a or a.status != "offen":
            messagebox.showinfo("Einplanen", "Nur offene, angenommene Auftraege sind einplanbar.")
            return
        methode = cat.methode(a.methode_id)
        passende = [g for g in self.stand.geraete
                    if g.typ == methode.geraetetyp and g.status == "bereit"]
        if not passende:
            messagebox.showwarning("Einplanen",
                f"Kein bereites Geraet vom Typ {methode.geraetetyp} vorhanden.")
            return
        if not self.stand.mitarbeiter:
            messagebox.showwarning("Einplanen", "Kein Personal vorhanden.")
            return
        # simpler Auswahldialog
        geraet = passende[0]
        mitarbeiter = self.stand.mitarbeiter[0]
        premium = messagebox.askyesno("Reagenzien",
            "Premium-Reagenzien verwenden? (hoehere Qualitaet, hoehere Kosten)")
        self.engine.auftrag_einplanen(a.id, geraet.instanz_id, mitarbeiter.id, premium)
        self.aktualisieren()

    # ==================================================================
    # GERAETE
    # ==================================================================
    def _baue_geraete(self) -> None:
        f = self.tab_geraete
        oben = ttk.LabelFrame(f, text="Mein Geraetepark", padding=6)
        oben.pack(fill="both", expand=True, pady=(0, 5))
        self.geraete_tree = self._tree(oben,
            ("modell", "typ", "zustand", "status", "bereich"),
            ("Modell", "Typ", "Zustand", "Status", "Bereich"))
        btns = ttk.Frame(oben)
        btns.pack(pady=4)
        ttk.Button(btns, text="Reparieren", command=self._reparieren).pack(side="left", padx=4)

        unten = ttk.LabelFrame(f, text="Katalog (kaufen)", padding=6)
        unten.pack(fill="both", expand=True, pady=(5, 0))
        self.katalog_tree = self._tree(unten,
            ("name", "hersteller", "typ", "preis", "qual", "verbrauch"),
            ("Modell", "Hersteller", "Typ", "Preis", "Q-Faktor", "Verbr.-Faktor"))
        for m in cat.GERAETE_KATALOG.values():
            self.katalog_tree.insert("", "end", iid=m.id, values=(
                m.name, m.hersteller, m.typ, euro(m.preis),
                f"{m.qualitaets_faktor:.2f}", f"{m.verbrauchs_faktor:.2f}"))
        ttk.Button(unten, text="Kaufen (in ersten freien Bereich)",
                   command=self._geraet_kaufen).pack(pady=4)

    def _refresh_geraete(self) -> None:
        self.geraete_tree.delete(*self.geraete_tree.get_children())
        for g in self.stand.geraete:
            m = cat.geraet_modell(g.modell_id)
            self.geraete_tree.insert("", "end", iid=g.instanz_id, values=(
                m.name, g.typ, f"{g.zustand:.0f}", g.status, g.bereich_id or "-"))

    def _reparieren(self) -> None:
        sel = self.geraete_tree.selection()
        if sel:
            self.engine.geraet_reparieren(sel[0])
            self.aktualisieren()

    def _geraet_kaufen(self) -> None:
        sel = self.katalog_tree.selection()
        if not sel:
            return
        bereich = next((b for b in self.stand.bereiche
                        if self.engine._freie_slots(b.id) > 0), None)
        if not bereich:
            messagebox.showwarning("Kauf", "Kein freier Geraeteplatz. Baue einen Bereich aus.")
            return
        self.engine.geraet_kaufen(sel[0], bereich.id)
        self.aktualisieren()

    # ==================================================================
    # PERSONAL
    # ==================================================================
    def _baue_personal(self) -> None:
        f = self.tab_personal
        self.personal_tree = self._tree(f,
            ("name", "rolle", "skill", "spez", "gehalt", "status"),
            ("Name", "Rolle", "Skill", "Spezial.", "Gehalt/Tag", "Status"))
        btns = ttk.Frame(f)
        btns.pack(pady=6)
        ttk.Button(btns, text="Einstellen", command=self._einstellen).pack(side="left", padx=4)
        ttk.Button(btns, text="Schulen (2000 EUR, 3 Tage)",
                   command=self._schulen).pack(side="left", padx=4)

    def _refresh_personal(self) -> None:
        self.personal_tree.delete(*self.personal_tree.get_children())
        for m in self.stand.mitarbeiter:
            status = f"Schulung ({m.in_schulung_tage}T)" if m.in_schulung_tage > 0 else "aktiv"
            self.personal_tree.insert("", "end", iid=m.id, values=(
                m.name, m.rolle, m.skill, m.spezialisierung or "-",
                euro(m.gehalt), status))

    def _einstellen(self) -> None:
        name = simpledialog.askstring("Einstellen", "Name:")
        if not name:
            return
        self.engine.mitarbeiter_einstellen(name, "Laborant", skill=1, gehalt=110)
        self.aktualisieren()

    def _schulen(self) -> None:
        sel = self.personal_tree.selection()
        if sel:
            self.engine.mitarbeiter_schulen(sel[0])
            self.aktualisieren()

    # ==================================================================
    # LAGER
    # ==================================================================
    def _baue_lager(self) -> None:
        f = self.tab_lager
        self.lager_tree = self._tree(f,
            ("reagenz", "einheit", "bestand", "preis"),
            ("Reagenz", "Einheit", "Bestand", "Preis/Einheit"))
        btns = ttk.Frame(f)
        btns.pack(pady=6)
        ttk.Button(btns, text="Nachkaufen", command=self._nachkaufen).pack(side="left", padx=4)

    def _refresh_lager(self) -> None:
        self.lager_tree.delete(*self.lager_tree.get_children())
        for rid, r in cat.REAGENZIEN.items():
            self.lager_tree.insert("", "end", iid=rid, values=(
                r.name, r.einheit, f"{self.engine.bestand(rid):.0f}",
                f"{r.preis_pro_einheit:.2f}"))

    def _nachkaufen(self) -> None:
        sel = self.lager_tree.selection()
        if not sel:
            return
        menge = simpledialog.askinteger("Nachkaufen", "Menge:", initialvalue=500, minvalue=1)
        if menge:
            self.engine.reagenzien_kaufen(sel[0], menge)
            self.aktualisieren()

    # ==================================================================
    # LABOR (Bereiche / Optimierung)
    # ==================================================================
    def _baue_labor(self) -> None:
        f = self.tab_labor
        oben = ttk.LabelFrame(f, text="Bereiche", padding=6)
        oben.pack(fill="both", expand=True, pady=(0, 5))
        self.bereich_tree = self._tree(oben,
            ("name", "slots", "belegt", "miete"),
            ("Bereich", "Slots", "belegt", "Miete/Monat"))
        self.bereich_katalog = ttk.Frame(oben)
        self.bereich_katalog.pack(pady=4)

        unten = ttk.LabelFrame(f, text="Methodenoptimierung", padding=6)
        unten.pack(fill="both", expand=True, pady=(5, 0))
        self.methoden_tree = self._tree(unten,
            ("methode", "typ", "level", "basiszeit"),
            ("Methode", "Geraetetyp", "Opt-Level", "Basiszeit/Probe"))
        ttk.Button(unten, text="Optimieren (3000 EUR)",
                   command=self._optimieren).pack(pady=4)

    def _refresh_labor(self) -> None:
        self.bereich_tree.delete(*self.bereich_tree.get_children())
        for b in self.stand.bereiche:
            belegt = sum(1 for g in self.stand.geraete if g.bereich_id == b.id)
            self.bereich_tree.insert("", "end", iid=b.id, values=(
                b.name, b.slots, belegt, euro(b.monatsmiete)))

        # Bau-Buttons fuer noch nicht gebaute Bereiche
        for w in self.bereich_katalog.winfo_children():
            w.destroy()
        for kid, info in cat.BEREICHE_KATALOG.items():
            if any(b.id == kid for b in self.stand.bereiche):
                continue
            ttk.Button(self.bereich_katalog,
                       text=f"Bauen: {info['name']} (+{info['slots']} Slots, {euro(info['baukosten'])})",
                       command=lambda k=kid: self._bereich_bauen(k)).pack(side="left", padx=4)

        self.methoden_tree.delete(*self.methoden_tree.get_children())
        for mid, m in cat.METHODEN.items():
            lvl = self.stand.methoden_optimierung.get(mid, 0)
            self.methoden_tree.insert("", "end", iid=mid, values=(
                m.name, m.geraetetyp, lvl, f"{m.basiszeit_min:.0f} min"))

    def _bereich_bauen(self, kid: str) -> None:
        self.engine.bereich_bauen(kid)
        self.aktualisieren()

    def _optimieren(self) -> None:
        sel = self.methoden_tree.selection()
        if sel:
            self.engine.methode_optimieren(sel[0])
            self.aktualisieren()

    # ==================================================================
    # Gemeinsame Helfer
    # ==================================================================
    def _tree(self, parent, spalten, ueberschriften) -> ttk.Treeview:
        tree = ttk.Treeview(parent, columns=spalten, show="headings", height=10)
        for c, t in zip(spalten, ueberschriften):
            tree.heading(c, text=t)
            tree.column(c, width=110, anchor="center")
        tree.pack(fill="both", expand=True)
        return tree

    def aktualisieren(self) -> None:
        s = self.stand
        self.var_tag.set(f"Tag {s.tag}")
        self.var_kapital.set(euro(s.kapital))
        self.var_ruf.set(f"Ruf {s.ruf}/100")
        self._refresh_dashboard()
        self._refresh_auftraege()
        self._refresh_geraete()
        self._refresh_personal()
        self._refresh_lager()
        self._refresh_labor()

        if s.game_over:
            messagebox.showerror("Game Over", "Das Labor ist insolvent. Spiel beendet.")

    def tag_weiter(self) -> None:
        self.engine.tag_weiter()
        self.aktualisieren()

    def speichern(self) -> None:
        persistence.speichern(self.stand, SPEICHER_PFAD)
        messagebox.showinfo("Speichern", f"Gespeichert unter {SPEICHER_PFAD}.")

    def laden(self) -> None:
        if not persistence.existiert(SPEICHER_PFAD):
            messagebox.showwarning("Laden", "Kein Speicherstand gefunden.")
            return
        stand = persistence.laden(SPEICHER_PFAD)
        self.engine = Engine(stand)
        self.aktualisieren()


def starte_app() -> None:
    root = tk.Tk()
    engine = Engine.neues_spiel()
    LaborTycoonApp(root, engine)
    root.mainloop()
