"""PM-QUALITY: Sammler gegen eine nachgebaute REST-API, lokaler Speicher, Kurven auf der Extruder-Seite."""
import datetime as dt

import httpx
from fastapi.testclient import TestClient

from ramex.pmquality import PmEinstellungen, PmKlient, PmQualityQuelle, Sammler, Speicher
from ramex.web import create_app

UTC = dt.timezone.utc
JETZT = dt.datetime(2026, 12, 9, 12, 0, tzinfo=UTC)
PUNKTE = [{"id": 11, "address": "PLC/DB_PROZ_DR_IST_MAX"}, {"id": 12, "address": "PLC/DB_TMP_T_IST1"},
          {"id": 13, "address": "PLC/DB_PROZ_T_ZYK_IST"}, {"id": 14, "address": "PLC/PM_Quality_Produktionsstatus"},
          {"id": 15, "address": "A/DB_TMP_T_IST2"}, {"id": 16, "address": "B/DB_TMP_T_IST2"}]   # T2 doppelt


class FakePm:
    """Antwortet wie PM-QUALITY: 1 Wert je 5 s, Seiten zu 400."""

    def __init__(self):
        self.anfragen = []
        self.token_abrufe = 0

    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.anfragen.append(req.url)
        if req.url.path == "/connect/token":
            self.token_abrufe += 1
            return httpx.Response(200, json={"access_token": f"tok{self.token_abrufe}", "expires_in": 3600})
        if req.headers.get("Authorization") != f"Bearer tok{self.token_abrufe}":
            return httpx.Response(401)
        if req.url.path.endswith("/datapoints"):
            return httpx.Response(200, json={"items": PUNKTE})
        punkt = int(req.url.path.split("/")[-2])
        von = dt.datetime.fromisoformat(req.url.params["From"])
        bis = dt.datetime.fromisoformat(req.url.params["To"])
        seite, groesse = int(req.url.params["PageNumber"]), int(req.url.params["PageSize"])
        werte, t = [], von
        while t < bis:
            basis = {11: 180.0, 12: 350.0, 13: 42.0, 14: 1.0}[punkt]
            werte.append({"timestamp": t.isoformat().replace("+00:00", "Z"), "value": str(basis + (t.second % 10))})
            t += dt.timedelta(seconds=5)
        return httpx.Response(200, json=werte[(seite - 1) * groesse: seite * groesse])


def _sammler(tmp_path, fake, **kw):
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", maschinen={"17469": "EX13"}, batches={"EX13": "B42"},
                        nachladen_h=1, pause_s=0, **kw)
    klient = PmKlient(e, "id", "geheim", session=httpx.Client(transport=httpx.MockTransport(fake)))
    return e, Sammler(e, klient=klient)


def test_sammler_holt_alle_seiten_und_dann_nur_neues(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    assert s.einmal(JETZT) == {"17469": 4 * 360}          # 4 Signale, 1 h im 10-s-Raster
    staende = {x["kanal"]: x for x in s.speicher.staende()}
    assert staende["t2"]["fehler"] == "Signal mehrdeutig" and staende["t3"]["fehler"] == "Signal fehlt"
    assert staende["druck"]["batch"] == "B42"
    # 1 h je Kanal = 720 Werte -> 2 Fenster zu 30 min mit je 1 Seite (360 < 400)
    n = len(fake.anfragen)
    s.einmal(JETZT + dt.timedelta(minutes=2))
    neu = fake.anfragen[n:]
    assert all(dt.datetime.fromisoformat(u.params["From"]) >= JETZT - dt.timedelta(seconds=10)
               for u in neu if "From" in u.params)
    # Druck: Maximum je 10-s-Feld, Temperatur: Mittelwert
    v = PmQualityQuelle(e).verlauf("17469", (JETZT - dt.timedelta(minutes=5)).astimezone().replace(tzinfo=None),
                                   JETZT.astimezone().replace(tzinfo=None), schritt_s=10)
    assert len(v) == 31 and set(v.werte) >= {"druck", "t1", "t2", "zyklus", "status"}
    assert v.werte["druck"][0] == 185.0 and v.werte["t1"][0] == 352.5 and v.werte["t2"][0] is None


def test_volle_seiten_werden_weitergeblaettert(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake, fenster_min=60)       # 720 Werte je Fenster -> 2 Seiten
    s.einmal(JETZT)
    seiten = [u.params["PageNumber"] for u in fake.anfragen if "PageNumber" in u.params]
    assert "2" in seiten
    assert len(s.speicher.lesen("17469", 0, 1e12)["t1"]) == 360


def test_abgelaufenes_token_wird_erneuert(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    s.klient.token()
    fake.token_abrufe += 1                                  # Server kennt das alte Token nicht mehr
    assert s.klient.datenpunkte("B42")
    assert fake.token_abrufe == 3


def test_fehlende_zugangsdaten_und_batch(tmp_path, monkeypatch):
    for v in ("RAMEX_PM_CLIENT_ID", "PM_CLIENT_ID", "RAMEX_PM_CLIENT_SECRET", "PM_CLIENT_SECRET"):
        monkeypatch.delenv(v, raising=False)
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", maschinen={"17469": "EX13"})
    s = Sammler(e, klient=PmKlient(e, session=httpx.Client(transport=httpx.MockTransport(FakePm()))))
    assert "keine Batch-ID" in s.einmal(JETZT)["17469"]
    (tmp_path / "extruder_uebersicht.csv").write_text("extruder;batch_id\nEX13;B42\n", encoding="utf-8-sig")
    e.batch_datei = tmp_path / "extruder_uebersicht.csv"
    assert s.batch_fuer("17469") == "B42"
    assert "RAMEX_PM_CLIENT_ID" in s.einmal(JETZT)["17469"]


def test_aufraeumen(tmp_path):
    sp = Speicher(tmp_path / "pm.sqlite3")
    sp.schreiben("1", "t1", 10, [(1000.0, 1.0), (2e9, 2.0)])
    assert sp.aufraeumen(90) == 1


def test_extruder_seite_mit_pm_daten(cfg, repo, stamm, tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    jetzt = dt.datetime.now(UTC).replace(microsecond=0)
    s.einmal(jetzt)
    with repo.rx_engine.begin() as c:
        c.exec_driver_sql("UPDATE RX_Anlage SET MASCHINENNR = '17469', POS_X = 10, POS_Y = 10 WHERE \"KEY\" = 'EX1'")
    a = stamm.anlage("EX1")
    client = TestClient(create_app(cfg, repo, stamm, prozess=PmQualityQuelle(e)))
    html = client.get(f"/halle/{a.bereich_id}", params={"anlage": "EX1", "zeitraum": "8h"}).text
    assert "Quelle: PM-QUALITY" in html and "Zykluszeit" in html and "Produktionsstatus" in html
    assert "Batch B42" in html and "t2: Signal mehrdeutig" in html
    j = client.get("/api/prozess/EX1", params={"stunden": 0.5}).json()
    assert j["quelle"] == "PM-QUALITY" and any(w is not None for w in j["werte"]["druck"])
