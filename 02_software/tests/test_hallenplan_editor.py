import json

import pytest
import sqlalchemy as sa
from fastapi.testclient import TestClient

from ramex.betrieb import StillstandRepo
from ramex.db import RX_PROBE
from ramex.stammdaten import StammdatenFehler, StammdatenRepo
from ramex.web import create_app


def _bereich(stamm):
    return stamm.anlagen()[0].bereich_id         # alle Test-Anlagen liegen im selben Bereich


def _anlage(stamm, key, x=None, y=None):
    stamm.speichere_anlage(key, name=f"Extruder {key[2:]}", bereich_id=_bereich(stamm), pruefungen=["Flachzug"],
                           pos_x=x, pos_y=y, neu=True)


def _eintrag(stamm, kuerzel, **neu):
    a = stamm.anlage(kuerzel)
    e = {"alt": a.key, "key": a.key, "name": a.name, "maschinennr": a.maschinennr, "sap_nr": a.sap_nr,
         "bemerkung": a.bemerkung, "aktiv": a.aktiv, "x": a.pos_x, "y": a.pos_y}
    e.update(neu)
    return e


def test_sap_nummer_und_bemerkung(stamm):
    a = stamm.anlage("EX1")
    stamm.speichere_anlage("EX1", name=a.name, bereich_id=a.bereich_id, pruefungen=a.pruefungen,
                           sap_nr=" 10004711 ", bemerkung="Baujahr 2019")
    assert (stamm.anlage("EX1").sap_nr, stamm.anlage("EX1").bemerkung) == ("10004711", "Baujahr 2019")
    stamm.speichere_anlage("EX1", name="Neu", bereich_id=a.bereich_id, pruefungen=a.pruefungen)  # None = bleibt
    assert stamm.anlage("EX1").sap_nr == "10004711"


@pytest.mark.skipif(bool(__import__("os").environ.get("RAMEX_TEST_MSSQL")),
                    reason="baut eine alte SQLite-Tabelle nach")
def test_spalten_werden_in_alter_tabelle_ergaenzt(repo):
    with repo.engine.begin() as c:
        c.execute(sa.text("DROP TABLE RX_Anlage"))
        c.execute(sa.text("CREATE TABLE RX_Anlage (\"KEY\" VARCHAR(30) PRIMARY KEY, NAME VARCHAR(100))"))
    StammdatenRepo(repo.engine).init_tabellen()
    spalten = {s["name"] for s in sa.inspect(repo.engine).get_columns("RX_Anlage")}
    assert {"SAP_NR", "BEMERKUNG"} <= spalten


def test_umbenennen_zieht_historie_mit(repo, stamm):
    with repo.engine.begin() as c:
        c.execute(RX_PROBE.insert().values(PROBEID="P1", QUELLE="label", ANLAGE="EX1", STATUS="angelegt"))
    still = StillstandRepo(repo.engine)
    still.init_tabellen()
    import datetime as dt
    still.setze("EX1", "Hubrisse", zeit=dt.datetime(2026, 12, 1, 8), erlaubt=["Hubrisse"])
    assert stamm.umbenennen("EX1", "ex1a") == "EX1A"
    assert stamm.anlage("EX1") is None and stamm.anlage("EX1A").name == "Extruder 1"
    with repo.engine.connect() as c:
        assert c.execute(sa.select(RX_PROBE.c.ANLAGE)).scalar() == "EX1A"
    assert still.gruende("EX1A", dt.datetime(2026, 12, 1), dt.datetime(2026, 12, 2))
    _anlage(stamm, "EX2")
    with pytest.raises(StammdatenFehler, match="bereits vergeben"):
        stamm.umbenennen("EX1A", "EX2")
    with pytest.raises(StammdatenFehler, match="nur Buchstaben"):
        stamm.umbenennen("EX1A", "EX 3")


def test_hallenplan_speichern_verschieben_tauschen_herausnehmen(stamm):
    _anlage(stamm, "EX2", 200, 40)
    _anlage(stamm, "EX3")
    eintraege = [_eintrag(stamm, "EX1", key="EX2", x=20, y=40, sap_nr="4711"),   # Kürzel tauschen
                 _eintrag(stamm, "EX2", key="EX1", x=None, y=None),               # aus dem Plan
                 _eintrag(stamm, "EX3", x=403, y=96, name="RAM 3")]               # neu in den Plan
    z = stamm.hallenplan_speichern(_bereich(stamm), eintraege)
    assert z == {"verschoben": 3, "umbenannt": 2, "geaendert": 2}   # EX2->EX1: nur Kürzel und Position
    assert stamm.anlage("EX2").name == "Extruder 1" and stamm.anlage("EX2").sap_nr == "4711"
    assert (stamm.anlage("EX2").pos_x, stamm.anlage("EX2").pos_y) == (20, 40)
    assert stamm.anlage("EX1").name == "Extruder 2" and stamm.anlage("EX1").pos_x is None
    assert (stamm.anlage("EX3").name, stamm.anlage("EX3").pos_x) == ("RAM 3", 403)


def test_hallenplan_speichern_ganz_oder_gar_nicht(stamm):
    _anlage(stamm, "EX2", 200, 40)
    eintraege = [_eintrag(stamm, "EX1", x=500, y=500),
                 _eintrag(stamm, "EX2", key="EX3", name="")]           # Name fehlt -> alles zurück
    with pytest.raises(StammdatenFehler, match="Name fehlt"):
        stamm.hallenplan_speichern(_bereich(stamm), eintraege)
    assert stamm.anlage("EX1").pos_x is None and stamm.anlage("EX2") is not None and stamm.anlage("EX3") is None
    with pytest.raises(StammdatenFehler, match="dasselbe Kürzel"):
        stamm.hallenplan_speichern(_bereich(stamm), [_eintrag(stamm, "EX1", key="EX9"),
                                                     _eintrag(stamm, "EX2", key="EX9")])


def test_editor_im_browser(cfg, repo, stamm):
    cfg.admin_passwort = "geheim"
    _anlage(stamm, "EX2", 200, 40)
    c = TestClient(create_app(cfg, repo, stamm))
    assert c.get("/stammdaten/hallenplan", follow_redirects=False).status_code == 303      # erst anmelden
    seite = c.get("/stammdaten/hallenplan", auth=("x", "geheim")).text
    daten = json.loads(seite.split('<script id="he-anlagen" type="application/json">')[1].split("</script>")[0])
    assert [d["key"] for d in daten] == ["EX1", "EX2"] and daten[1]["x"] == 200
    daten[0].update(x=20, y=40, key="EX10", sap_nr="10004711")
    r = c.post(f"/stammdaten/hallenplan/{_bereich(stamm)}", auth=("x", "geheim"), data={"daten": json.dumps(daten)})
    assert r.status_code == 200 and "Hallenplan gespeichert: 1 verschoben, 1 umbenannt, 1 geändert." in r.text
    assert stamm.anlage("EX10").sap_nr == "10004711"
    daten = [_eintrag(stamm, "EX10", key="EX2"), _eintrag(stamm, "EX2")]
    r = c.post(f"/stammdaten/hallenplan/{_bereich(stamm)}", auth=("x", "geheim"), data={"daten": json.dumps(daten)})
    assert "bereits vergeben" in r.text and "Nichts wurde gespeichert" in r.text and stamm.anlage("EX10")
    # Kürzel im normalen Formular ändern
    r = c.post("/stammdaten/anlage/EX10", auth=("x", "geheim"), follow_redirects=False,
               data={"key": "EX11", "name": "Extruder 1", "bereich_id": _bereich(stamm), "pruefungen": "Flachzug",
                     "labels_pro_pruefung": 1, "aktiv": "1", "sap_nr": "123"})
    assert r.status_code == 303 and stamm.anlage("EX11").sap_nr == "123"
    assert "/stammdaten/hallenplan" in c.get("/stammdaten", auth=("x", "geheim")).text


def test_alte_datenbank_ohne_neue_spalten_laeuft_weiter(repo, stamm):
    stamm._fehlende = {"SAP_NR", "BEMERKUNG"}            # wie eine DB, in der db-init noch nicht lief
    a = stamm.anlage("EX1")
    assert a.sap_nr == "" and a.name == "Extruder 1"
    stamm.speichere_anlage("EX1", name="Neu", bereich_id=a.bereich_id, pruefungen=a.pruefungen, sap_nr="1")
    stamm.hallenplan_speichern(a.bereich_id, [_eintrag(stamm, "EX1", x=10, y=10)])
    assert stamm.anlage("EX1").pos_x == 10
