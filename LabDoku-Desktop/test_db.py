"""Schneller End-to-End-Test der Datenschicht (headless, keine GUI)."""
import os
import tempfile
import db


def main():
    tmp = tempfile.mkdtemp()
    path = os.path.join(tmp, "labdoku.db")
    database = db.Database(path)

    # Seed-Benutzer da?
    users = database.list_users()
    assert len(users) == 3, users
    lead = database.get_user_by_email("admin")
    emp = database.get_user_by_email("amadou")
    assert lead["role"] == db.ROLE_LAB_LEAD
    assert emp["role"] == db.ROLE_EMPLOYEE
    print("OK  Seed-Benutzer:", [u["name"] for u in users])

    # Stammdaten
    assert "SOPs" in database.list_categories()
    assert 12 in database.list_intervals()
    print("OK  Stammdaten:", database.list_categories())

    # Dokument anlegen (durch Mitarbeiter), Pflichtleser = beide
    fake_pdf = os.path.join(tmp, "sop1.pdf")
    open(fake_pdf, "w").write("dummy")
    doc = database.create_document(
        actor=emp, title="SOP Zentrifuge", category="SOPs",
        tags=["geraet", "Zentrifuge"], review_interval_months=12,
        owner_id=lead["id"], required_readers=[emp["id"], lead["id"]],
        first_version="1.0", change_description="Erstversion",
        file_name="sop1.pdf", file_path=fake_pdf)
    assert doc["status"] == db.STATUS_DRAFT
    assert doc["tags"] == ["geraet", "zentrifuge"], doc["tags"]
    assert set(doc["required_readers"]) == {emp["id"], lead["id"]}
    print("OK  Dokument angelegt:", database.display_doc_id(doc["id"]), doc["title"])

    # Mitarbeiter sieht eigenes Dokument (Entwurf), fremder Mitarbeiter nicht
    other = database.create_user(lead, "Bea Beispiel", db.ROLE_EMPLOYEE, "Mitarbeiterin", "bea")
    visible_other = [d["id"] for d in database.list_documents(viewer=other)]
    assert doc["id"] not in visible_other, "Fremd-Entwurf darf nicht sichtbar sein"
    visible_owner = [d["id"] for d in database.list_documents(viewer=emp)]
    assert doc["id"] in visible_owner
    print("OK  Sichtbarkeitsregel Mitarbeiter greift")

    # Workflow: einreichen -> freigeben
    database.submit_for_review(emp, doc["id"])
    assert database.get_document(doc["id"])["status"] == db.STATUS_IN_REVIEW
    # Mitarbeiter darf NICHT freigeben
    try:
        database.approve(emp, doc["id"])
        raise AssertionError("Mitarbeiter durfte freigeben - Fehler!")
    except db.PermissionError_:
        pass
    database.approve(lead, doc["id"])
    d = database.get_document(doc["id"])
    assert d["status"] == db.STATUS_APPROVED
    assert d["approved_by"] == lead["id"]
    print("OK  Workflow draft->in_review->approved")

    # Lesebestaetigung
    database.confirm_read(emp, doc["id"])
    read_ids, pending_ids = database.get_read_status(doc["id"])
    assert emp["id"] in read_ids
    assert lead["id"] in pending_ids
    print("OK  Lesebestaetigung:", read_ids, "ausstehend:", pending_ids)

    # Neue Version -> zurueck zu draft, Lesebestaetigung fuer aktive Version weg
    fake_pdf2 = os.path.join(tmp, "sop1_v2.pdf")
    open(fake_pdf2, "w").write("dummy2")
    database.add_version(emp, doc["id"], version="1.1",
                        change_description="Sicherheitshinweis ergaenzt",
                        file_name="sop1_v2.pdf", file_path=fake_pdf2)
    d = database.get_document(doc["id"])
    assert d["status"] == db.STATUS_DRAFT
    assert d["approved_by"] is None
    assert not database.has_confirmed_active(emp["id"], doc["id"]), "Alte Bestaetigung darf nicht zaehlen"
    active = database.get_active_version(doc["id"])
    assert active["version"] == "1.1"
    versions = database.list_versions(doc["id"])
    assert len(versions) == 2
    assert sum(1 for v in versions if v["is_active"]) == 1
    print("OK  Neue Version -> draft, genau 1 aktive Version, Bestaetigung zurueckgesetzt")

    # Review-Fluss erneut bis approved, dann Review ohne Aenderung
    database.submit_for_review(emp, doc["id"])
    database.approve(lead, doc["id"])
    before = database.get_document(doc["id"])["next_review_date"]
    database.complete_review(lead, doc["id"], note="Jaehrliche Pruefung, keine Aenderung noetig")
    print("OK  Review bestaetigt, next_review:", before, "->",
          database.get_document(doc["id"])["next_review_date"])

    # Stammdaten-Loeschschutz: Kategorie in Nutzung -> Fehler
    try:
        database.delete_category(lead, "SOPs")
        raise AssertionError("Kategorie in Nutzung durfte nicht geloescht werden")
    except db.ValidationError:
        pass
    print("OK  Loeschschutz Kategorie greift")

    # Audit-Trail vorhanden
    logs = database.list_audit_logs()
    assert any(l["action_type"] == "document_created" for l in logs)
    assert any(l["action_type"] == "document_approved" for l in logs)
    print("OK  Audit-Trail:", len(logs), "Eintraege")

    # Dashboard-Statistik
    stats = database.dashboard_stats()
    print("OK  Dashboard:", stats)

    # Loeschen (nur lab_lead) gibt Dateipfade zurueck
    files = database.delete_document(lead, doc["id"])
    assert fake_pdf2 in files
    assert database.get_document(doc["id"]) is None
    print("OK  Dokument geloescht, Dateien:", len(files))

    database.close()
    print("\nALLE TESTS BESTANDEN")


if __name__ == "__main__":
    main()
