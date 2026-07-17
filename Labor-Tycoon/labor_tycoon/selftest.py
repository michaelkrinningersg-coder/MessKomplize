"""Headless-Selbsttest: spielt ein paar Runden durch, ohne GUI.

Prueft, dass Engine, Katalog und Formeln zusammenspielen — nuetzlich fuer CI
und schnelles Balancing-Feedback.
"""

from __future__ import annotations

from . import balancing as bal
from .engine import Engine


def run() -> None:
    print("== Labor-Tycoon Selbsttest ==")
    eng = Engine.neues_spiel(seed=42)
    s = eng.stand
    print(f"Start: Kapital {s.kapital:.0f}, Ruf {s.ruf}, "
          f"Geraete {len(s.geraete)}, Personal {len(s.mitarbeiter)}, "
          f"Markt {len(s.markt)}")

    # Reagenzien fuer ICP-OES sicherstellen
    eng.reagenzien_kaufen("argon", 2000)
    eng.reagenzien_kaufen("kalstd", 100)

    # Passenden Auftrag (ICP-OES) suchen und annehmen + einplanen
    icpoes_geraet = next(g for g in s.geraete if g.typ == "ICP-OES")
    analytiker = next(m for m in s.mitarbeiter if m.spezialisierung == "ICP-OES")
    kandidat = next((a for a in s.markt
                     if __import__("labor_tycoon.catalog", fromlist=["methode"])
                     .methode(a.methode_id).geraetetyp == "ICP-OES"), None)
    if kandidat is None:
        # notfalls Markt weiter auffuellen
        eng._markt_auffuellen(20)
        from . import catalog as cat
        kandidat = next(a for a in s.markt
                        if cat.methode(a.methode_id).geraetetyp == "ICP-OES")
    eng.auftrag_annehmen(kandidat.id)
    ok = eng.auftrag_einplanen(kandidat.id, icpoes_geraet.instanz_id,
                               analytiker.id, premium=False)
    assert ok, "Einplanen fehlgeschlagen"
    print(f"Auftrag eingeplant: {kandidat.proben} Proben, Preis {kandidat.preis:.0f}")

    # 15 Tage simulieren
    for _ in range(15):
        eng.tag_weiter()
        if s.game_over:
            break

    abgerechnet = [a for a in s.auftraege if a.status == "abgerechnet"]
    print(f"Nach Tag {s.tag}: Kapital {s.kapital:.0f}, Ruf {s.ruf}, "
          f"abgerechnete Auftraege {len(abgerechnet)}")
    for a in abgerechnet:
        print(f"  - {a.id}: Q={a.ergebnis_qualitaet:.0f}, "
              f"Erloes={a.ergebnis_erloes:.0f} (Preis {a.preis:.0f})")

    # Formel-Sanity-Checks
    assert bal.berechne_erloes(1000, 100, 0) == 1000, "Q100 muss vollen Preis geben"
    assert bal.berechne_erloes(1000, 200, 0) == 2000, "Q200 muss doppelten Preis geben"
    assert bal.berechne_erloes(1000, 0, 0) == 0, "Q0 muss 0 EUR geben"
    assert bal.berechne_erloes(1000, 100, 3) == 700, "3 Tage zu spaet -> 70 %"
    print("Formel-Checks OK.")

    # Save/Load Roundtrip
    from . import persistence
    import os, tempfile
    pfad = os.path.join(tempfile.gettempdir(), "lt_selftest_save.json")
    persistence.speichern(s, pfad)
    geladen = persistence.laden(pfad)
    assert geladen.tag == s.tag and abs(geladen.kapital - s.kapital) < 1e-6
    print("Save/Load OK.")
    os.remove(pfad)

    print("== Selbsttest erfolgreich ==")


if __name__ == "__main__":
    run()
