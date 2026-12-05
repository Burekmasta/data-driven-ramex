import datetime as dt

import openpyxl
import pytest
from fastapi.testclient import TestClient

from ramex.belegung import BelegungRepo
from ramex.planung import PlanungFehler, PlanungRepo, importiere_pipeline, lese_pipeline
from ramex.web import create_app

HEUTE = dt.date(2026, 12, 5)


@pytest.fixture
def plan(repo):
    p = PlanungRepo(repo.rx_engine)
    p.init_tabellen()
    return p


@pytest.fixture
def bel(repo):
    b = BelegungRepo(repo.rx_engine)
    b.init_tabellen()
    return b


def _hinweise(a):
    return [h.text for h in a.hinweise]


def test_hinweise_wie_die_farben_der_prio_liste(plan, stamm, bel):
    stamm.setze_anlage_felder("EX1", arbeitsplatz="18001")
    stamm.speichere_teil("70036068", material="807NX", extruder="EX4", werkzeug="19,4x1580", rohre="6-Fach kurz", neu=True)
    plan.speichern("8980969", {"teilenummer": "70036068", "arbeitsplatz": "18001", "termin": "2026-12-04"})
    plan.speichern("9003859", {"teilenummer": "70036068", "arbeitsplatz": "18001", "termin": "08.12.2026",
                               "druck_offen": True})
    plan.speichern("9003860", {"teilenummer": "T-X", "anlage": "EX1", "termin": "2027-01-13", "geruestet": True})
    bel.speichern("EX1", {"fa": "9003860", "folge_fa": "8980969"})
    a = {x.fa: x for x in plan.auftraege(stamm=stamm, belegung=bel, heute=HEUTE)}
    assert [x for x in a] == ["8980969", "9003859", "9003860"]                       # Reihenfolge = Prio
    assert a["8980969"].extruder == "EX1" and a["8980969"].teil["WERKZEUG"] == "19,4x1580"
    assert _hinweise(a["8980969"]) == ["als Folge eingeplant (EX1)", "Termin überschritten (1 T)",
                                       "2 Aufträge für dieses Teil", "EX1 ist für das Teil nicht vorgesehen"]
    assert "Termin in 3 T" in _hinweise(a["9003859"]) and "muss noch gedruckt werden" in _hinweise(a["9003859"])
    assert _hinweise(a["9003860"])[:3] == ["läuft auf EX1", "Termin: Puffer > 2 Wochen", "gerüstet"]
    assert a["8980969"].termin_art == "err" and a["9003859"].termin_art == "warn"


def test_reihenfolge_erledigen_und_fehler(plan):
    for fa in ("1000001", "1000002", "1000003"):
        plan.speichern(fa, {"teilenummer": "T"})
    plan.verschieben("1000003", -1)
    assert [a.fa for a in plan.auftraege()] == ["1000001", "1000003", "1000002"]
    plan.verschieben("1000001", -1)                                   # ganz oben bleibt oben
    plan.erledigen("1000003")
    assert [a.fa for a in plan.auftraege()] == ["1000001", "1000002"]
    plan.erledigen("1000003", False)
    assert [a.fa for a in plan.auftraege()][-1] == "1000003"
    with pytest.raises(PlanungFehler, match="schon in der Planung"):
        plan.speichern("1000001", {}, neu=True)
    with pytest.raises(PlanungFehler, match="Termin"):
        plan.speichern("1000001", {"termin": "morgen"})
    with pytest.raises(PlanungFehler, match="FA-Nummer"):
        plan.speichern("", {})
    plan.speichern("1000009", {}, alt_fa="1000001")                   # FA-Nummer korrigieren
    assert plan.auftrag("1000009") and plan.auftrag("1000001") is None


def pipeline(pfad):
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = "Pipeline"
    p.append(["Auftrag", "Tl. Nr.", "Startdatum", "Status", "AP", "Zuständigkeit", "Anmerkung", "Werkezug"])
    p.append([None, None, None, None, None, None, None, "-"])
    p.append([8959742, 70036110, dt.datetime(2026, 12, 9), None, 18001, None, None, "15x3000"])
    p.append([None, None, None, None, None, None, None, "-"])
    p.append([8981061, 70066306, dt.datetime(2026, 12, 17), None, 18003, "Dispo", "Rohre fehlen", "25x36x2000"])
    q = wb.create_sheet("Prio-Liste")
    q.append(["Prio", "Extruder", "Auftrag", "Tl. Nr."])
    q.append([1, "-", "kein Auftrag", "-"])
    q.append([2, "-", 8959742, 70036110])
    q.append([3, "#REF!", "#REF!", "#REF!"])
    q.append([4, "Extruder 3/17496", 8981061, 70066306])
    wb.save(pfad)
    return pfad


def test_import_pipeline(tmp_path, plan, stamm):
    stamm.speichere_anlage("EX3", name="Extruder 3", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], maschinennr="17496", neu=True)
    datei = pipeline(tmp_path / "RAM Planung.xlsx")
    z = lese_pipeline(datei)
    assert [(x["fa"], x["arbeitsplatz"], x["maschinennr"]) for x in z] == [("8959742", "18001", ""),
                                                                          ("8981061", "18003", "17496")]
    plan.speichern("7777777", {"teilenummer": "ALT"})
    assert importiere_pipeline(datei, plan, stamm) == {"neu": 2, "aktualisiert": 0}
    a = plan.auftraege(stamm=stamm)
    assert [x.fa for x in a] == ["8959742", "8981061", "7777777"]
    assert (a[1].anlage, a[1].extruder, a[1].termin, a[1].anmerkung) == ("EX3", "EX3", dt.date(2026, 12, 17), "Rohre fehlen")
    plan.speichern("8981061", {"geruestet": True})
    assert importiere_pipeline(datei, plan, stamm) == {"neu": 0, "aktualisiert": 2}
    assert plan.auftrag("8981061").flags["GERUESTET"]                 # Häkchen bleiben beim erneuten Import


def test_planung_im_browser(cfg, repo, stamm, bel, plan):
    c = TestClient(create_app(cfg, repo, stamm))
    assert "Keine offenen Aufträge" in c.get("/planung").text
    r = c.post("/planung/neu", data={"fa": "9014720", "teilenummer": "70069821", "anlage": "EX1",
                                     "termin": "2026-12-20", "geruestet": "1"}, follow_redirects=False)
    assert r.status_code == 303
    seite = c.get("/planung").text
    assert "9014720" in seite and "gerüstet" in seite
    assert "9014720" in c.get("/planung?ansicht=extruder").text
    r = c.post("/planung/9014720", data={"fa": "9014720", "anlage": "EX1", "aktion": "folge"}, follow_redirects=False)
    assert r.status_code == 303 and bel.fuer("EX1").folge_fa == "9014720"
    assert "als Folge eingeplant (EX1)" in c.get("/planung/9014720").text
    assert "Geplant" not in c.get("/belegung").text or "9014720" in c.get("/belegung").text
    assert "schon in der Planung" in c.post("/planung/neu", data={"fa": "9014720"}).text
    c.post("/planung/9014720", data={"aktion": "erledigt"})
    assert plan.auftrag("9014720").erledigt_am is not None
    assert c.post("/planung/9014720/verschieben", data={"richtung": "hoch"}).status_code == 404
