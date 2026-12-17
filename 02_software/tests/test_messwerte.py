"""Vorbelegung des Probenformulars, festes Verfahren, Anzeige der Messwerte."""
import datetime as dt

import sqlalchemy as sa
from fastapi.testclient import TestClient

from conftest import lk_schema
from ramex.hallenplan import LeistungskennwerteRepo
from ramex.messwerte import messwerte_probe, runden, verlauf, zahl
from ramex.web import create_app


def _messung(repo, pid, nest, *, teil="T-FRR", material="EPDM70", dichte="1,21", zf="9,5", status=None, id_=None):
    with repo.engine.begin() as c:
        c.execute(sa.text("INSERT INTO Messungen_Material (PROBEID, NEST, TEILENUMMER, MATERIAL, VERFAHREN, CHARGE, "
                          "AUFTRAG, MASCHINE, DATUM, DICHTE, ZUGFESTIGKEIT_LAENGS, STATUS) VALUES "
                          "(:p, :n, :t, :m, 'RAM-Ex', 'C7', 'FA7', '17469', :d, :di, :zf, :st)"),
                  dict(p=pid, n=str(nest), t=teil, m=material, d=dt.datetime(2026, 12, 1, 8, 0), di=dichte, zf=zf,
                       st=status))


def test_zahl_und_runden():
    assert zahl("31,488") == 31.488 and zahl("1.234,5") == 1234.5 and zahl(" ") is None and zahl("abc") is None
    assert runden(1.2134) == "1,213" and runden(31.488) == "31,5" and runden(None) == ""


def test_formular_ohne_verfahren_und_aus_laufendem_auftrag(cfg, repo, stamm, tmp_path):
    lk_e = sa.create_engine(f"sqlite:///{tmp_path / 'lk.db'}")
    lk_schema(lk_e)
    with repo.rx_engine.begin() as c:
        c.exec_driver_sql("UPDATE RX_Anlage SET MASCHINENNR = '17469' WHERE \"KEY\" = 'EX1'")
        c.exec_driver_sql("UPDATE RX_Bereich SET LK_ABTEILUNG = 'Insel 4 RAM'")
    with lk_e.begin() as c:
        c.execute(sa.text("INSERT INTO Data (Maschine, Auftrag, Abteilung, Teilenummer, Charge, UpdateTime) "
                          "VALUES ('17469', '4711000', 'Insel 4 RAM', '700123', 'CH-55', :u)"), {"u": dt.datetime.now()})
    _messung(repo, "P0000001", 1, teil="700123", material="FKM80")
    client = TestClient(create_app(cfg, repo, stamm, lk=LeistungskennwerteRepo(lk_e)))
    html = client.get("/anlage/EX1").text
    assert 'name="verfahren"' not in html
    for wert in ('value="4711000"', 'value="700123"', 'value="CH-55"', 'value="FKM80"'):
        assert wert in html, wert
    assert "laufendem Auftrag (Leistungskennwerte)" in html
    assert client.get("/anlage/EX1/material", params={"teil": "700123"}).json() == {"material": "FKM80"}
    # Auftrag beendet -> kein laufender Auftrag
    with lk_e.begin() as c:
        c.execute(sa.text("UPDATE Data SET Auftrag = 'Completed'"))
    assert 'value="4711000"' not in client.get("/anlage/EX1").text


def test_probe_ohne_verfahren_bekommt_ram_ex(cfg, repo, stamm):
    client = TestClient(create_app(cfg, repo, stamm))
    r = client.post("/anlage/EX1", data={"token": "t-v", "teilenummer": "T-FRR", "material": "EPDM70",
                                          "charge": "C1", "anzahl": "1"}, follow_redirects=False)
    assert r.status_code == 303
    pid = r.headers["location"].split("/probe/")[1].split("?")[0]
    assert repo.probe(pid)["VERFAHREN"] == "RAM-Ex"


def test_messwerte_je_probe_und_verlauf(cfg, repo, stamm):
    _messung(repo, "P0000010", 1, dichte="1,21", zf="9,5")
    _messung(repo, "P0000010", 2, dichte="1,23", zf="10,5", status="Gesperrt")
    _messung(repo, "P0000011", 1, teil="ANDERS", dichte="1,10")
    bl = messwerte_probe(repo.engine, "P0000010", material_spec=repo.material_spec("EPDM70", "RAM-Ex"))
    flach = bl[0]
    assert [s.key for s in flach.spalten] == ["DICHTE", "ZUGFESTIGKEIT_LAENGS"]
    assert abs(flach.mittel["DICHTE"] - 1.22) < 1e-9 and flach.mittel["ZUGFESTIGKEIT_LAENGS"] == 10.0
    assert flach.spalten[0].grenzen == "1,1 – 1,3"
    spalten, zeilen = verlauf(repo.engine, teil="T-FRR")
    assert [z["PROBEID"] for z in zeilen] == ["P0000010"] and zeilen[0]["ANZAHL"] == 2 and zeilen[0]["GESPERRT"] == 1
    assert len(verlauf(repo.engine)[1]) == 2

    client = TestClient(create_app(cfg, repo, stamm))
    with repo.rx_engine.begin() as c:
        repo.lege_probe_an(c, "P0000010", "transfer", TEILENUMMER="T-FRR", MATERIAL="EPDM70", VERFAHREN="RAM-Ex")
    html = client.get("/probe/P0000010").text
    assert 'id="messwerte"' in html and "1,22" in html and "Nest 2" in html
    # Toleranz steht im (festen) Kopf, je Spalte ein Diagramm mit Toleranzband, Spalten abwählbar
    assert "Soll 1,1 – 1,3" in html and 'class="mw-bild"' in html and 'class="mw-soll"' in html
    assert 'data-wahl="DICHTE"' in html and "mw-fest" in html
    assert 'id="mw-dialog"' in html and 'class="mw-bild gross"' in html      # Klick: groß im Dialog
    html = client.get("/messwerte", params={"teil": "T-FRR"}).text
    assert "P0000010" in html and "P0000011" not in html and "1 gesperrt" in html


def test_einzelminimum_und_diagramm():
    from ramex.messwerte import Spalte, bild
    sp = Spalte("ZF", "Zugfest.", "MPa", 10, 14, 9)
    assert sp.einzel == "Einzel ≥ 9" and sp.unter_einzel(8.5) and not sp.unter_einzel(9.5)
    svg = bild(sp, [{"ZF": 12.0}, {"ZF": 8.0}, {"ZF": None}], 10.0)
    assert svg.count("mw-punkt") == 2 and svg.count("mw-punkt aus") == 1 and "mw-einzel" in svg
    assert bild(sp, [{"ZF": None}], None) == ""
    from ramex.messwerte import bild_gross
    g = bild_gross(sp, [{"ZF": 12.0, "NEST": 1}, {"ZF": 8.0, "NEST": 2}], 10.0)
    assert "Max 14" in g and "Min 10" in g and "Einzel ≥ 9" in g and "Ø 10" in g and "Nest 2" in g
    assert '<text class="wert aus"' in g and ">12,0<" in g


def test_auftrag_gesamtuebersicht_mit_trend(cfg, repo, stamm):
    """Alle Proben eines Auftrags: Trend je Merkmal, Kennzahlen, Links von Suche und Probe."""
    from ramex.auftrag_labor import auftrag_labor
    for i, zf in enumerate(["12", "14", "16", "18", "20"]):             # Zugfestigkeit steigt stetig
        _messung(repo, f"P00001{i:02d}", 1, zf=zf, dichte="1,2")
        _messung(repo, f"P00001{i:02d}", 2, zf=str(float(zf) + 1), dichte="1,22")
    _messung(repo, "P0000199", 1, zf="99", dichte="1,2")
    with repo.engine.begin() as c:                                    # andere Auftragsnummer
        c.execute(sa.text("UPDATE Messungen_Material SET AUFTRAG = 'FA8' WHERE PROBEID = 'P0000199'"))
    a = auftrag_labor(repo.engine, "FA7", material_spec=repo.material_spec, teil_spec=repo.teil_stamm)
    assert [p["PROBEID"] for p in a["proben"]] == [f"P00001{i:02d}" for i in range(5)]
    zf = next(m for m in a["bloecke"][0].merkmale if m.spalte.key == "ZUGFESTIGKEIT_LAENGS")
    k = zf.kennzahlen
    assert k["proben"] == 5 and k["werte"] == 10 and k["min"] == 12 and k["max"] == 21
    assert [p.mittel for p in zf.punkte] == [12.5, 14.5, 16.5, 18.5, 20.5]
    assert k["trend"]["richtung"] == "steigt" and abs(k["trend"]["aenderung"] - 8) < 1e-9
    dichte = next(m for m in a["bloecke"][0].merkmale if m.spalte.key == "DICHTE")
    assert dichte.kennzahlen["trend"]["richtung"] == "stabil" and dichte.kennzahlen["cpk"] is not None
    assert "mw-trend" in zf.bild and "P0000100" in zf.gross

    client = TestClient(create_app(cfg, repo, stamm))
    html = client.get("/auftrag/FA7").text
    assert "Auftrag FA7" in html and "P0000104" in html and "P0000199" not in html and "steigt" in html
    assert 'class="mw-bild gross"' in html and "Cpk" in html
    assert "Laborwerte aus der Materialdatenbank gibt es" in client.get("/auftrag/GIBTSNICHT").text
