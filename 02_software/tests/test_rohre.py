import datetime as dt
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from ramex.rohre import (AKTIV, ENTSORGT, GEBRAUCHT, NEU, STRAHLEN, RohrFehler, RohrRepo, anlage_aus_ort,
                         importiere_access, standard_tablar)
from ramex.web import create_app

ACCDB = (Path(__file__).resolve().parents[2] / "01_altsysteme" / "04_bestandsfuehrung_rohre"
         / "Bestandsfuehrung_Rohre.accdb")


@pytest.fixture
def rohre(repo) -> RohrRepo:
    r = RohrRepo(repo.engine)
    r.init_tabellen()
    return r


def test_anlegen_vergibt_freie_satznummern(rohre):
    ids = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=3)
    namen = [rohre.satz(i)["BEZEICHNUNG"] for i in ids]
    assert namen == ["15x28x1160R10xS1", "15x28x1160R10xS2", "15x28x1160R10xS3"]
    assert rohre.satz(ids[0])["KARDEX_TABLAR"] == "119"            # Fachzuordnung aus dem VBA
    rohre.aktion(ids[1], "entsorgen", grund="Hubrisse")
    neu = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=1)
    assert rohre.satz(neu[0])["SATZ"] == 2                          # Nummer eines entsorgten Satzes wird frei


def test_lebenszyklus_mit_metern_und_standzeit(rohre):
    sid = rohre.anlegen(masse="8x22x1160", groesse="12x", anzahl=1)[0]
    with pytest.raises(RohrFehler, match="gesandstrahlt"):
        rohre.aktion(sid, "einbauen", anlage="EX14")
    rohre.aktion(sid, "strahlen_einbauen", anlage="EX14", auftrag="8957453", material="RU71201")
    s = rohre.satz(sid)
    assert (s["ZUSTAND"], s["ANLAGE"], s["SANDSTRAHLUNGEN"], s["ORT"]) == (AKTIV, "EX14", 1, "Extruder EX14")
    rohre.aktion(sid, "auftrag", auftrag="8999999", material="HS22116", meter="1200")
    rohre.meter_fuer_anlage("EX14", 300, quelle="pm_quality_live")
    rohre.aktion(sid, "ausbauen", meter="500")
    s = rohre.satz(sid)
    assert (s["ZUSTAND"], s["ORT"], s["METER_GESAMT"], s["METER_ZYKLUS"]) == (STRAHLEN, "Ramex", 2000, 2000)
    meter_ev = [e for e in rohre.ereignisse(sid) if e["METER"]]
    assert {e["AUFTRAG"] for e in meter_ev} == {"8957453", "8999999"}      # Meter dem richtigen Auftrag zugeordnet
    assert any(e["QUELLE"] == "pm_quality_live" for e in meter_ev)
    rohre.aktion(sid, "strahlen_einlagern")
    s = rohre.satz(sid)
    assert (s["ZUSTAND"], s["ORT"], s["METER_ZYKLUS"], s["SANDSTRAHLUNGEN"]) == (GEBRAUCHT, "Kardex Tablar 114", 0, 2)


def test_extruder_nur_ein_satz_und_regeln(rohre):
    a, b = rohre.anlegen(masse="10x28x1160", groesse="10x", anzahl=2)
    rohre.aktion(a, "strahlen_einbauen", anlage="EX4")
    with pytest.raises(RohrFehler, match="zuerst ausbauen"):
        rohre.aktion(b, "strahlen_einbauen", anlage="EX4")
    with pytest.raises(RohrFehler, match="ausgebaut"):
        rohre.aktion(a, "strahlen_einlagern")
    with pytest.raises(RohrFehler, match="keinem Extruder"):
        rohre.aktion(b, "ausbauen")
    rohre.aktion(a, "entsorgen", grund="Maßlich", meter="100")
    s = rohre.satz(a)
    assert s["ZUSTAND"] == ENTSORGT and s["BEZEICHNUNG"].endswith("-e") and s["METER_GESAMT"] == 100
    with pytest.raises(RohrFehler, match="bereits entsorgt"):
        rohre.aktion(a, "einbauen", anlage="EX4")


def test_standzeit_grenze_und_erfahrungswert(rohre):
    typ_satz = rohre.anlegen(masse="9,7x28x1160", groesse="10x", anzahl=1)[0]
    sid = typ_satz
    rohre.aktion(sid, "strahlen_einbauen", anlage="EX1")
    rohre.aktion(sid, "meter", meter="900")
    assert rohre.satz(sid)["standzeit"].grenze is None
    rohre.typ_speichern(rohre.satz(sid)["TYP_ID"], kardex_tablar="115", standzeit_meter="1000", max_strahlungen="")
    sz = rohre.satz(sid)["standzeit"]
    assert sz.prozent == pytest.approx(90) and sz.stufe == "warn"


def test_korrektur_wird_protokolliert(rohre):
    sid = rohre.anlegen(masse="13x28x1160", groesse="10x", anzahl=1)[0]
    rohre.korrektur(sid, {"SANDSTRAHLUNGEN": "3", "BEMERKUNG": "nachgetragen"}, benutzer="admin")
    s = rohre.satz(sid)
    assert s["SANDSTRAHLUNGEN"] == 3
    assert "SANDSTRAHLUNGEN: 0 → 3" in rohre.ereignisse(sid)[0]["BEMERKUNG"]


def test_hilfsfunktionen():
    assert anlage_aus_ort("Extruder 06") == "EX6" and anlage_aus_ort("Kardex Tablar 114") is None
    assert standard_tablar("8x22x1160", "12x", 7) == "113" and standard_tablar("26x40x", "6x", 1) is None


def test_import_aus_zeilen(rohre):
    zeilen = [
        {"ID": 2265, "Bezeichnung": "15R1xS1", "Zustand": "aktiv", "Maße": "15", "Werkzeuggröße": "1x",
         "Werkzeugart": "Rohr", "Satz": 1, "Sand": 2, "Meter1": 320, "Meter2": 478, "Ort": "Extruder 10",
         "Eingangsdatum": "2023-06-16 00:00:00", "Einbau": "22.08.2023 & 10.01.2024",
         "Auftragsnummer": "8112431 & 8249514", "Material": "Inoflon510 & 15GL-E",
         "StrahlungsDatum": "10.01.2024 & 01.06.2024"},
        {"ID": 9, "Bezeichnung": "x", "Zustand": "･旾瑮潳杲", "Maße": None},
        {"ID": 2186, "Bezeichnung": "Sand", "Anzahl": 7},
    ]
    b = importiere_access(rohre, zeilen)
    assert b["uebernommen"] == 1 and len(b["uebersprungen"]) == 1 and b["sand"] == 7
    s = rohre.eingebaut_in("EX10")
    assert (s["METER_GESAMT"], s["METER_ZYKLUS"], s["AUFTRAG"], s["MATERIAL"]) == (798, 478, "8249514", "15GL-E")
    arten = [e["ART"] for e in reversed(rohre.ereignisse(s["ID"]))]
    assert arten[:2] == ["angelegt", "eingebaut"] and arten.count("sandgestrahlt") == 2
    assert importiere_access(rohre, zeilen)["vorhanden"] == 1          # zweiter Import legt nichts doppelt an
    assert rohre.artikel()[0]["BESTAND"] == 7


def _access_lesbar() -> bool:
    try:
        import access_parser  # noqa: F401
        return True
    except ImportError:
        return False


@pytest.mark.skipif(not ACCDB.exists() or not _access_lesbar(), reason="Access-Datei oder access-parser fehlt")
def test_import_der_echten_accdb(rohre):
    from ramex.rohre import lese_accdb
    b = importiere_access(rohre, lese_accdb(str(ACCDB)))
    assert b["uebernommen"] > 500 and b["sand"] is not None
    assert len(rohre.saetze(zustand=AKTIV)) == 9
    assert rohre.kennzahlen()[ENTSORGT] > 390
    from ramex.rohre import archiviere_access
    import sqlalchemy as sa
    n = archiviere_access(rohre.engine, str(ACCDB))
    assert n["RX_Alt_Tabelle1"] == 533
    with rohre.engine.connect() as c:
        assert c.execute(sa.text("SELECT COUNT(*) FROM RX_Alt_Tabelle1")).scalar() == 533


def test_browser_und_api(cfg, repo, stamm, rohre):
    cfg.admin_passwort = "geheim"
    cfg.api_schluessel = "k"
    client = TestClient(create_app(cfg, repo, stamm, rohre=rohre))
    r = client.post("/rohre/neu", data={"masse": "16x28x1160", "groesse": "10x", "anzahl": "2", "werkzeugart": "Rohr"})
    assert "Rohrsätze angelegt" in r.text and "16x28x1160R10xS2" in r.text
    sid = rohre.saetze(masse="16x28x1160")[0]["ID"]
    seite = client.get(f"/rohre/{sid}")
    assert "Sandstrahlen &amp; Einbauen" in seite.text and '<option value="einbauen">' not in seite.text
    r = client.post(f"/rohre/{sid}/aktion", data={"aktion": "strahlen_einbauen", "anlage": "EX1", "auftrag": "1"})
    assert "befindet sich in EX1" in r.text
    fehler = client.post(f"/rohre/{sid}/aktion", data={"aktion": "einbauen", "anlage": "EX1"})
    assert "bereits in EX1" in fehler.text
    api = client.post("/api/rohre/meter", json={"anlage": "EX1", "meter": 250}, headers={"X-API-Key": "k"})
    assert api.status_code == 200 and api.json()["meter_zyklus"] == 250
    assert client.post("/api/rohre/meter", json={"anlage": "EX9", "meter": 1}, headers={"X-API-Key": "k"}).status_code == 422
    assert client.get("/rohre/typen", follow_redirects=False).status_code == 303
    assert client.get("/rohre/typen", auth=("a", "geheim")).status_code == 200
    assert client.get("/rohre/auswertung").status_code == 200
    h = client.get(f"/halle/{stamm.bereiche()[0]['ID']}")      # ohne Positionen kein Plan -> 404 ist ok
    assert h.status_code in (200, 404)


def test_db_check_mit_testschemas(repo, tmp_path):
    import sqlalchemy as sa
    from ramex.db_check import db_check
    from conftest import lk_schema, messwerte_schema, spc_schema
    lk_schema(repo.engine)
    spc, mw = (sa.create_engine(f"sqlite:///{tmp_path / n}") for n in ("spc.db", "mw.db"))
    spc_schema(spc)
    messwerte_schema(mw)
    b = db_check({"materialdatenbank": repo.engine, "leistungskennwerte": repo.engine, "spc": spc, "messwerte": mw})
    text = str(b)
    assert "OK     [messwerte] Messwerte" in text and "[spc] Data hat 49 Spalten" in text
    assert "FEHLT  [materialdatenbank] Tabelle DSC" not in text
    leer = db_check({"materialdatenbank": sa.create_engine("sqlite://")})
    assert leer.fehler >= 5 and "Tabelle Messungen_Material" in str(leer)


def test_access_ueber_odbc_ohne_access_parser(monkeypatch, rohre):
    """Windows-Weg: ohne access-parser liest der Code die .accdb über den Access-ODBC-Treiber."""
    import sys
    import types
    from ramex import rohre as modul

    monkeypatch.setitem(sys.modules, "access_parser", None)        # Import schlägt fehl

    class Cursor:
        description = [("ID",), ("Bezeichnung",), ("Zustand",), ("Maße",), ("Werkzeuggröße",), ("Werkzeugart",),
                       ("Satz",), ("Sand",), ("Meter1",), ("Eingangsdatum",)]

        def tables(self, tableType):
            return [types.SimpleNamespace(table_name="Tabelle1")]

        def execute(self, sql):
            assert sql == "SELECT * FROM [Tabelle1]"

        def fetchall(self):
            return [(1, "15x28x1160R10xS1", "gebraucht", "15x28x1160", "10x", "Rohr", 1, 2, 900,
                     dt.datetime(2024, 1, 5))]

    class Con:
        def cursor(self):
            return Cursor()

        def close(self):
            pass

    fake = types.SimpleNamespace(drivers=lambda: [modul.ACCESS_ODBC_TREIBER], connect=lambda *a, **k: Con())
    monkeypatch.setitem(sys.modules, "pyodbc", fake)
    zeilen = modul.lese_accdb("C:/x.accdb")
    assert zeilen[0]["Bezeichnung"] == "15x28x1160R10xS1"
    b = importiere_access(rohre, zeilen)
    assert b["uebernommen"] == 1 and rohre.saetze()[0]["EINGANG"] == dt.date(2024, 1, 5)
    assert modul.archiviere_access(rohre.engine, "C:/x.accdb") == {"RX_Alt_Tabelle1": 1}

    fake.drivers = lambda: []
    with pytest.raises(RuntimeError, match="Access Database Engine"):
        modul.lese_accdb("C:/x.accdb")
