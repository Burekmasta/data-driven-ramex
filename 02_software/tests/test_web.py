import pytest
from fastapi.testclient import TestClient

from ramex.web import create_app

FORM = {"teilenummer": "T-FRR", "material": "EPDM70", "verfahren": "RAM-Ex", "charge": "C42",
        "auftrag": "A-1", "benutzer": "MR", "anzahl": "2", "drucken": "1"}


@pytest.fixture
def client(cfg, repo, stamm):
    return TestClient(create_app(cfg, repo, stamm))


def test_startseite_zeigt_anlagen(client):
    assert client.get("/", follow_redirects=False).headers["location"] == "/halle"
    r = client.get("/anlagen")
    assert r.status_code == 200 and "Extruder 1" in r.text and "/anlage/EX1" in r.text


def test_probe_anlegen_druckt_und_leitet_weiter(client, repo, tmp_path):
    r = client.post("/anlage/EX1", data={**FORM, "token": "t1"}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"].startswith("/probe/P1013029")
    seite = client.get(r.headers["location"])
    assert "Probe angelegt, Labels gedruckt." in seite.text
    assert "Ringzug" in seite.text and "Rückstellverhalten" in seite.text
    assert len(list((tmp_path / "labels").glob("*.zpl"))) == 4      # Flachzug, Dichte, Ringzug, Rück
    assert r.cookies.get("ramex_bediener") == "MR"


def test_doppelklick_legt_nur_eine_probe_an(client, repo):
    a = client.post("/anlage/EX1", data={**FORM, "token": "gleich"}, follow_redirects=False)
    b = client.post("/anlage/EX1", data={**FORM, "token": "gleich"}, follow_redirects=False)
    assert a.headers["location"].split("?")[0] == b.headers["location"]
    assert len(repo.suche_proben()) == 1


def test_pflichtfeld_fehlt(client, repo):
    r = client.post("/anlage/EX1", data={**FORM, "charge": " ", "token": "t2"})
    assert r.status_code == 200 and "Bitte ausfüllen: Charge" in r.text
    assert repo.suche_proben() == []


def test_formular_vorbelegt_mit_letzter_probe(client):
    client.post("/anlage/EX1", data={**FORM, "token": "t3"})
    r = client.get("/anlage/EX1")
    assert 'value="T-FRR"' in r.text and 'value="EPDM70"' in r.text


def test_druckerfehler_legt_probe_trotzdem_an(client, repo, stamm):
    d = stamm.drucker_liste()[0]["ID"]
    stamm.speichere_drucker(d, name="Testdrucker", art="netzwerk", host="127.0.0.1", port=9)  # nichts lauscht
    r = client.post("/anlage/EX1", data={**FORM, "token": "t4"})
    assert "Drucker hat nicht geantwortet" in r.text
    assert len(repo.suche_proben()) == 1


def test_offen_suche_nachdruck(client, repo):
    loc = client.post("/anlage/EX1", data={**FORM, "token": "t5"}, follow_redirects=False).headers["location"]
    pid = loc.split("/")[-1].split("?")[0]
    assert client.get("/offen", follow_redirects=False).headers["location"].startswith("/halle")
    assert pid in client.get("/halle").text          # offene Prüfungen auf der Startseite
    assert client.get("/proben?q=C42").text.count(pid) >= 1
    assert client.get(f"/proben?q={pid.lower()}", follow_redirects=False).status_code == 303
    # Prüfergebnisse: Suche auch über Material und Anlage, Filter Zeitraum / Anlage / Status
    p = repo.probe(pid)
    html = client.get("/proben", params={"q": p["MATERIAL"]}).text
    assert "Materialprüfergebnisse" in html and html.count(pid) >= 1
    assert client.get("/proben", params={"q": p["ANLAGE"]}).text.count(pid) >= 1
    assert client.get("/proben", params={"zeitraum": "heute"}).text.count(pid) >= 1
    assert pid not in client.get("/proben", params={"von": "2000-01-01", "bis": "2000-01-02"}).text
    assert pid not in client.get("/proben", params={"status": "gesperrt"}).text
    assert client.get("/proben", params={"anlage": p["ANLAGE"], "zeitraum": "7t"}).text.count(pid) >= 1
    r = client.post(f"/probe/{pid}/nachdruck", data={"pruefung": "Ringzug", "anzahl": "1"})
    assert "Labels gedruckt." in r.text and len(repo.labeldrucke(pid)) == 5


def test_unbekannte_seiten(client):
    assert client.get("/anlage/XX").status_code == 404
    assert client.get("/probe/P0").status_code == 404


def test_api_mit_schluessel(client, cfg):
    cfg.api_schluessel = "geheim"
    body = {"anlage": "EX1", "teilenummer": "T-X", "material": "EPDM70", "verfahren": "RAM-Ex", "charge": "C1"}
    assert client.post("/api/proben", json=body).status_code == 401
    r = client.post("/api/proben", json=body, headers={"X-API-Key": "geheim"})
    assert r.status_code == 200 and r.json()["pruefungen"] == ["Flachzug", "Dichte"] and r.json()["labels"] == 4
    pid = r.json()["pid"]
    assert client.get(f"/api/proben/{pid}", headers={"X-API-Key": "geheim"}).json()["probe"]["CHARGE"] == "C1"
    assert client.post("/api/proben", json={**body, "anlage": "XX"}, headers={"X-API-Key": "geheim"}).status_code == 422
    assert client.get("/health").json() == {"status": "ok"}


def test_demo_ablauf_probe_labels_zwick_mail(cfg, repo, stamm):
    """Vorführung: Probe anlegen -> Labelvorschau -> simulierte Zwick-Prüfungen -> Status und Mail."""
    client = TestClient(create_app(cfg, repo, stamm, demo=True))
    loc = client.post("/anlage/EX1", data={**FORM, "token": "demo1"}, follow_redirects=False).headers["location"]
    pid = loc.split("/")[-1].split("?")[0]
    seite = client.get(f"/probe/{pid}")
    assert seite.text.count('class="label-svg"') == 8          # 4 Prüfungen x 2 Labels je Prüfung (EX1)
    assert "i.O. prüfen" in seite.text and 'href="/demo"' in seite.text
    r = client.post(f"/demo/zwick/{pid}", data={"methode": "Flachzug", "variante": "io"})
    assert "Zwick Flachzug" in r.text and "weitere Prüfungen ausstehend" in r.text
    r = client.post(f"/demo/zwick/{pid}", data={"methode": "Ringzug", "variante": "nio"})
    assert "Nest 2" in r.text
    assert {a["PRUEFMETHODE"]: a["STATUS"] for a in repo.pruefauftraege(pid)}["Ringzug"] == "nio"
    mails = client.get("/demo/mails")
    assert "Nicht in Ordnung" in mails.text
    name = sorted(cfg.mail.ordner.glob("*.eml"))[-1].name
    assert "Gesperrt" in client.get(f"/demo/mails/{name}").text
    assert client.get("/demo").status_code == 200
    assert TestClient(create_app(cfg, repo, stamm)).get("/demo").status_code == 404   # ohne Demo-Modus nicht da


def test_unerwarteter_fehler_wird_angezeigt(cfg, repo, stamm, monkeypatch):
    """Kein nacktes „Internal Server Error“: die Ursache steht im Browser und im Log."""
    cfg.admin_passwort = "pw"
    app = create_app(cfg, repo, stamm)

    def kaputt(*a, **k):
        raise RuntimeError("Spalte XY gibt es nicht")
    monkeypatch.setattr(stamm, "drucker_liste", kaputt)
    c = TestClient(app, raise_server_exceptions=False)
    r = c.post("/anmelden", data={"passwort": "pw", "weiter": "/stammdaten"}, follow_redirects=True)
    assert r.status_code == 500 and "RuntimeError: Spalte XY gibt es nicht" in r.text and "ramex.log" in r.text


def test_sql_server_legt_beim_start_keine_tabellen_an(cfg, repo, stamm, caplog):
    """Auf SQL Server: fehlende RX_-Tabellen nur melden, nie selbst anlegen (sonst landen sie in der falschen DB)."""
    import os
    import sqlalchemy as sa
    if not os.environ.get("RAMEX_TEST_MSSQL"):
        import pytest
        pytest.skip("nur gegen SQL Server (RAMEX_TEST_MSSQL)")
    with repo.rx_engine.begin() as c:
        c.exec_driver_sql("DROP TABLE RX_RohrEreignis; DROP TABLE RX_Rohrsatz")
    create_app(cfg, repo, stamm)
    assert "RX_Rohrsatz" not in sa.inspect(repo.rx_engine).get_table_names()
    assert "fehlen RX_-Tabellen" in caplog.text and "RX_Rohrsatz" in caplog.text


def test_neue_probe_traegt_maschinennummer_und_gross_geschriebenen_status(repo, stamm, cfg):
    from ramex.proben import probe_anlegen
    a = stamm.anlagen()[0]
    with repo.rx_engine.begin() as c:
        c.exec_driver_sql(f"UPDATE RX_Anlage SET MASCHINENNR = '17469' WHERE \"KEY\" = '{a.key}'")
    p = probe_anlegen(cfg, repo, stamm, anlage=a.key, teilenummer="T1", material="EPDM70", verfahren="RAM-Ex",
                      charge="C1", auftrag="A1", drucken=False)
    with repo.rx_engine.connect() as c:
        roh = c.exec_driver_sql(f"SELECT ANLAGE, BEARBEITUNGSSTATUS FROM RX_Probe WHERE PROBEID = '{p.pid}'").one()
    assert tuple(roh) == ("17469", "Angelegt")
    assert repo.probe(p.pid)["ANLAGE"] == a.key                    # im Code weiter das Kürzel
    assert repo.letzte_probe(a.key)["PROBEID"] == p.pid


def test_umschalter_test_produktiv(tmp_path):
    from ramex.config import lade_konfig as lade
    t = tmp_path / "ramex.toml"
    t.write_text('[datenbank]\nmodus = "test"\nurl = "sqlite:///x.db"\n'
                 '[datenbank.test]\nurl = "sqlite:///test.db"\nproben_tabelle = "DB_TEST.dbo.ProbenID"\n'
                 '[datenbank.produktiv]\nurl = "sqlite:///prod.db"\nproben_tabelle = "DB.dbo.ProbenID"\n', encoding="utf-8")
    k = lade(t)
    assert (k.modus, k.db_url, k.proben_tabelle) == ("test", "sqlite:///test.db", "DB_TEST.dbo.ProbenID")
    t.write_text(t.read_text(encoding="utf-8").replace('modus = "test"', 'modus = "produktiv"'), encoding="utf-8")
    k = lade(t)
    assert (k.modus, k.db_url, k.proben_tabelle) == ("produktiv", "sqlite:///prod.db", "DB.dbo.ProbenID")


def test_proben_tabelle_dreiteilig():
    import sqlalchemy as sa
    from sqlalchemy.dialects import mssql
    from ramex import db
    try:
        db.setze_proben_tabelle("EKTB_Materialdatenbank_TEST.dbo.ProbenID")
        sql = str(sa.select(db.RX_PROBE.c.PROBEID).compile(dialect=mssql.dialect()))
        assert "[EKTB_Materialdatenbank_TEST].dbo.[ProbenID]" in sql
    finally:
        db.setze_proben_tabelle("")
    assert db.RX_PROBE.name == "RX_Probe" and db.RX_PROBE.schema is None
