"""PM-QUALITY: Sammler gegen eine nachgebaute REST-API, lokaler Speicher, Kurven auf der Extruder-Seite."""
import datetime as dt

import httpx
from fastapi.testclient import TestClient

from ramex.pmquality import PmEinstellungen, PmKlient, PmQualityQuelle, Sammler, Speicher
from ramex.web import create_app

UTC = dt.timezone.utc


def _iso(s: str) -> dt.datetime:
    return dt.datetime.fromisoformat(s.replace("Z", "+00:00"))
JETZT = dt.datetime(2026, 12, 9, 12, 0, tzinfo=UTC)
PUNKTE = [{"id": 11, "address": "PLC/DB_PROZ_DR_IST_MAX"}, {"id": 12, "address": "PLC/DB_TMP_T_IST1"},
          {"id": 13, "address": "PLC/DB_PROZ_T_ZYK_IST"}, {"id": 14, "address": "PLC/PM_Quality_Produktionsstatus"},
          {"id": 15, "address": "A/DB_TMP_T_IST2"}, {"id": 16, "address": "B/DB_TMP_T_IST2"}]   # T2 doppelt


class FakePm:
    """Antwortet wie PM-QUALITY: 1 Wert je 5 s, Seiten zu 400."""

    def __init__(self):
        self.anfragen = []
        self.token_abrufe = 0
        self.einheiten = [{"id": 7, "name": "13RAM Insel 4"}, {"id": 8, "name": "05RAM Insel 4"},
                          {"id": 9, "name": "Presse 1"}]
        # Batches ohne productionUnitName -> Zuordnung über den Namen RAM13…; jüngster gewinnt
        self.batches = {"13RAM Insel 4": [{"id": "B41", "name": "RAM13-0815", "startTime": "2026-12-01T06:00:00Z"},
                                          {"id": "B42", "name": "RAM13-0816", "startTime": "2026-12-08T06:00:00Z"},
                                          {"id": "X1", "name": "RAM131-1", "startTime": "2026-12-09T06:00:00Z"}]}

    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.anfragen.append(req.url)
        if req.url.path == "/connect/token":
            self.token_abrufe += 1
            return httpx.Response(200, json={"access_token": f"tok{self.token_abrufe}", "expires_in": 3600})
        if req.headers.get("Authorization") != f"Bearer tok{self.token_abrufe}":
            return httpx.Response(401)
        if req.url.path.endswith("/productionunits"):
            return httpx.Response(200, json=self.einheiten)
        if req.url.path.endswith("/pmquality/batches"):
            return httpx.Response(200, json={"items": self.batches.get(req.url.params["ProductionUnitName"], [])})
        if req.url.path.endswith("/datapoints"):
            return httpx.Response(200, json={"items": PUNKTE})
        punkt = int(req.url.path.split("/")[-2])
        von = _iso(req.url.params["From"])
        bis = _iso(req.url.params["To"])
        seite, groesse = int(req.url.params["PageNumber"]), int(req.url.params["PageSize"])
        werte, t = [], von
        while t < bis:
            basis = {11: 180.0, 12: 350.0, 13: 42.0, 14: 1.0}[punkt]
            werte.append({"timestamp": t.isoformat().replace("+00:00", "Z"), "value": str(basis + (t.second % 10))})
            t += dt.timedelta(seconds=5)
        return httpx.Response(200, json=werte[(seite - 1) * groesse: seite * groesse])


def _sammler(tmp_path, fake, **kw):
    kw.setdefault("aktuell_min", 10)
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", maschinen={"17469": "EX13"}, batches={"EX13": "B42"},
                        nachladen_h=1, pause_s=0, **kw)
    klient = PmKlient(e, "id", "geheim", session=httpx.Client(transport=httpx.MockTransport(fake)))
    return e, Sammler(e, klient=klient)


def test_sammler_holt_alle_seiten_und_dann_nur_neues(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    # erste Runde: nur die letzten 10 min (4 Signale × 60 Rasterfelder), die übrigen 50 min sind eine Lücke
    assert s.einmal(JETZT) == {"17469": 4 * 60}
    assert s.speicher.offen_s() == 4 * 50 * 60
    luecke = s.speicher.naechste_luecke()
    assert luecke["bis"] == (JETZT - dt.timedelta(minutes=10)).timestamp()
    assert sum(s.nachholen().values()) == 4 * 300 and s.speicher.offen_s() == 0
    assert len(s.speicher.lesen("17469", 0, 1e12)["t1"]) == 360               # 1 h im 10-s-Raster, lückenlos
    staende = {x["kanal"]: x for x in s.speicher.staende()}
    assert staende["t2"]["fehler"] == "Signal mehrdeutig" and staende["t3"]["fehler"] == "Signal fehlt"
    assert staende["druck"]["batch"] == "B42"
    n = len(fake.anfragen)
    s.einmal(JETZT + dt.timedelta(minutes=2))
    neu = fake.anfragen[n:]
    assert all(_iso(u.params["From"]) >= JETZT - dt.timedelta(seconds=e.verzug_s)   # Nachlese für Verspätete
               for u in neu if "From" in u.params)
    # Druck: Maximum je 10-s-Feld, Temperatur: Mittelwert
    v = PmQualityQuelle(e).verlauf("17469", (JETZT - dt.timedelta(minutes=5)).astimezone().replace(tzinfo=None),
                                   JETZT.astimezone().replace(tzinfo=None), schritt_s=10)
    assert len(v) == 31 and set(v.werte) >= {"druck", "t1", "t2", "zyklus", "status"}
    assert v.werte["druck"][0] == 185.0 and v.werte["t1"][0] == 352.5 and v.werte["t2"][0] is None


def test_volle_seiten_werden_weitergeblaettert(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake, fenster_min=60)       # 720 Werte je Fenster -> 2 Seiten
    s.einmal(JETZT, nachholen=True)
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
    assert "RAMEX_PM_CLIENT_ID" in s.einmal(JETZT)["17469"]
    (tmp_path / "extruder_uebersicht.csv").write_text("extruder;batch_id\nEX13;B42\n", encoding="utf-8-sig")
    e.batch_datei = tmp_path / "extruder_uebersicht.csv"
    assert s.batch_fuer("17469") == "B42"              # Rückfall auf die CSV, wenn die Suche nicht geht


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


def test_batch_wird_wie_scan_all_extruders_gefunden(tmp_path):
    fake = FakePm()
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", nachladen_h=0.1, pause_s=0)
    s = Sammler(e, klient=PmKlient(e, "id", "geheim", session=httpx.Client(transport=httpx.MockTransport(fake))),
                maschinen=lambda: ["17469"])
    s.hinweise["17469"] = "EX13"                       # Anlagen-Kürzel -> Einheit 13RAM…
    assert [u["name"] for u in s.einheiten()] == ["05RAM Insel 4", "13RAM Insel 4"]
    assert s.einheit_fuer("17469") == "13RAM Insel 4"
    assert s.batch_fuer("17469") == "B42"              # RAM131-1 gehört zu Extruder 131, nicht 13
    assert s.einmal(JETZT)["17469"] > 0
    # neue Charge: wird nach batch_pruefen_s erkannt, Werte laufen ohne Lücke weiter
    fake.batches["13RAM Insel 4"].append({"id": "B43", "name": "RAM13-0817", "startTime": "2026-12-09T11:00:00Z"})
    assert s.batch_fuer("17469") == "B42"
    assert s.batch_fuer("17469", neu_suchen=True) == "B43"


def test_unbekannter_extruder_meldet_zuordnung(tmp_path):
    fake = FakePm()
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", pause_s=0)
    s = Sammler(e, klient=PmKlient(e, "id", "geheim", session=httpx.Client(transport=httpx.MockTransport(fake))),
                maschinen=lambda: ["99999"])
    s.hinweise["99999"] = "EX42"
    assert "nicht gefunden" in s.einmal(JETZT)["99999"]


def test_live_abruf_rohwerte_und_api(cfg, repo, stamm, tmp_path):
    from ramex.pmquality import LiveDienst
    fake = FakePm()
    e, s = _sammler(tmp_path, fake, live_nachlauf_s=0.3, live_takt_s=0.5)
    jetzt = dt.datetime.now(UTC)
    s.einmal(jetzt - dt.timedelta(seconds=30))
    n = len(fake.anfragen)
    assert s.live("17469") > 0
    neu = [u for u in fake.anfragen[n:] if "From" in u.params]
    assert len(neu) == 4 and all(_iso(u.params["From"]) > jetzt - dt.timedelta(minutes=1)
                                 for u in neu)
    # Rohwerte (5-s-Abstand) für die Sekundenansicht, Raster für längere Zeiträume
    q = PmQualityQuelle(e, live=LiveDienst(s))
    roh = q.verlauf("17469", dt.datetime.now() - dt.timedelta(minutes=2), dt.datetime.now(), schritt_s=1)
    grob = q.verlauf("17469", dt.datetime.now() - dt.timedelta(minutes=2), dt.datetime.now(), schritt_s=60)
    assert len(roh) > len(grob) >= 2

    with repo.rx_engine.begin() as c:
        c.exec_driver_sql("UPDATE RX_Anlage SET MASCHINENNR = '17469', POS_X = 10, POS_Y = 10 WHERE \"KEY\" = 'EX1'")
    client = TestClient(create_app(cfg, repo, stamm, prozess=q))
    j = client.get("/api/prozess/EX1/live").json()
    assert j["aktuell"]["t1"] is not None and j["aktuell"]["druck_spitze"] >= j["aktuell"]["druck"]
    assert j["stand"]["batch"] == "B42" and j["stand"]["alter_s"] < 60 and len(j["t"]) > 20
    assert "17469" in q.live.aktiv()                   # Aufruf startet den Live-Thread …
    import time
    time.sleep(1.2)
    assert "17469" not in q.live.aktiv()               # … der ohne weitere Aufrufe wieder endet
    html = client.get(f"/halle/{stamm.anlage('EX1').bereich_id}", params={"anlage": "EX1"}).text
    assert 'id="live-kurve"' in html and "/api/prozess/EX1/live" in html
    # Live-Schema: vier Heizzonen mit aktueller Temperatur, Kolben, Betriebszustand aus dem Live-Abruf
    assert 'id="extruder-schema"' in html and html.count('class="s-zone"') == 4 and 'id="schema-kolben"' in html
    assert j["betrieb"] in ("laeuft", "aufheizen", "abkuehlen", "bereit", "steht", "unbekannt")


def test_runde_wartet_nicht_aufs_nachholen_und_laeuft_parallel(tmp_path):
    """Nach langem Ausfall: die Runde holt nur die letzten Minuten aller Extruder, gleichzeitig."""
    import threading
    import time
    fake = FakePm()
    gleichzeitig, aktiv, sperre = [0], [0], threading.Lock()

    def langsam(req):
        with sperre:
            aktiv[0] += 1
            gleichzeitig[0] = max(gleichzeitig[0], aktiv[0])
        time.sleep(0.05)
        try:
            return fake(req)
        finally:
            with sperre:
                aktiv[0] -= 1
    e = PmEinstellungen(speicher=tmp_path / "pm.sqlite3", batches={"A": "B42", "B": "B42", "C": "B42"},
                        nachladen_h=24, max_luecke_h=72, pause_s=0, parallel=8, pruef_parallel=8)
    s = Sammler(e, klient=PmKlient(e, "id", "geheim", session=httpx.Client(transport=httpx.MockTransport(langsam))))
    s.klient.token()
    s.einmal(JETZT)
    froms = [_iso(u.params["From"]) for u in fake.anfragen if "From" in u.params]
    assert min(froms) >= JETZT - dt.timedelta(minutes=1)           # nichts von den 24 h davor
    assert gleichzeitig[0] > 4                                     # mehrere Anfragen gleichzeitig
    assert s.speicher.offen_s() > 3 * 4 * 23 * 3600
    # der Nachlader holt von hinten nach vorn: zuerst direkt vor der aktuellen Minute
    n = len(fake.anfragen)
    s.nachholen(max_anfragen=1)
    u = fake.anfragen[n]
    assert _iso(u.params["To"]) == JETZT - dt.timedelta(minutes=1)


def test_messen_zeigt_zeiten_und_abstand(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    zeilen = s.messen("17469")
    text = "\n".join(zeilen)
    assert "Anmelden (Token)" in text and "Datenpunkte von B42" in text
    assert "1 je   5.0 s" in text                        # die Fake-API liefert alle 5 s einen Wert
    assert "t2      DB_TMP_T_IST2: mehrdeutig" in text and "Runde 2 (1 Extruder" in text
    sofort = []
    s.messen("17469", ausgabe=sofort.append)
    assert sofort[0].startswith("PM-QUALITY") and any("Werte in 2 min" in z for z in sofort)
    # Zeitformat wie in den bewährten Skripten
    assert any(u.params.get("From", "").endswith("Z") and "." in u.params["From"] for u in fake.anfragen)


def test_signal_ohne_werte_erzeugt_keine_neuen_luecken(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    leer = fake.__call__

    def ohne_status(req):                      # Produktionsstatus liefert nie Werte
        if req.url.path.endswith("/14/data"):
            return httpx.Response(200, json=[])
        return leer(req)
    s.klient.s = httpx.Client(transport=httpx.MockTransport(ohne_status))
    s.einmal(JETZT)
    offen = s.speicher.offen_s()
    for i in range(1, 4):
        s.einmal(JETZT + dt.timedelta(seconds=10 * i))
    assert s.speicher.offen_s() == offen          # weitere Runden legen keine Lücken an


def test_zyklischer_datenpunkt_und_serverfehler_bremsen_nicht(tmp_path):
    """Wie am echten Server: Signal doppelt (zeitbasiert + cyclic-…), cyclic antwortet nach 30 s mit HTTP 500."""
    from ramex.pmquality import waehle_punkt
    assert waehle_punkt([11, "cyclic-496"]) == [11] and waehle_punkt(["cyclic-1", "cyclic-2"]) == ["cyclic-1", "cyclic-2"]
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    punkte = PUNKTE + [{"id": "cyclic-496", "address": "PLC/DB_PROZ_DR_IST_MAX"},
                       {"id": "cyclic-497", "address": "PLC/DB_ROHR_DELTA_Hub"}]

    def antwort(req):
        if req.url.path.endswith("/datapoints"):
            fake.anfragen.append(req.url)
            return httpx.Response(200, json=punkte)
        if "cyclic-" in req.url.path:
            fake.anfragen.append(req.url)
            return httpx.Response(500, text="")
        return fake(req)
    s.klient.s = httpx.Client(transport=httpx.MockTransport(antwort))
    erg = s.einmal(JETZT)
    assert erg["17469"] == 4 * 60                                 # Druck über den zeitbasierten Punkt 11
    staende = {x["kanal"]: x for x in s.speicher.staende()}
    assert "HTTP 500" in staende["hub"]["fehler"]
    n = sum("cyclic-497" in str(u) for u in fake.anfragen)
    s.einmal(JETZT + dt.timedelta(seconds=10))                    # Hub pausiert: kein neuer Versuch
    assert sum("cyclic-497" in str(u) for u in fake.anfragen) == n
    s.nachholen()                    # nachgeholt wird nur bei Kanälen mit Werten; Hub (nur Fehler) bleibt liegen
    assert s.speicher.offen_s() == 50 * 60


def test_luecken_werden_zusammengefasst(tmp_path):
    sp = Speicher(tmp_path / "pm.sqlite3")
    sp.luecke_merken("1", "t1", "B", 5, 0, 100)
    sp.luecke_merken("1", "t1", "B", 5, 50, 200)
    sp.luecke_merken("1", "t1", "B", 5, 10, 150)
    sp.luecke_merken("1", "t2", "B", 6, 0, 100)
    assert sp.offen_s() == 300
    with sp._c() as c:                                             # Altbestand mit Überlappungen
        c.execute("INSERT INTO luecke VALUES ('2', 't1', 'B', '5', 0, 100)")
        c.execute("INSERT INTO luecke VALUES ('2', 't1', 'B', '5', 30, 100)")
    sp.luecken_aufraeumen()
    assert sp.offen_s() == 400


def test_messen_erkennt_zeitzone(tmp_path):
    """Liefert PM-QUALITY lokale Zeit ohne Zeitzone, liegen die Werte scheinbar in der Zukunft."""
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)

    def lokal(req):
        if req.url.path.endswith("/data") and "From" in req.url.params:
            von = _iso(req.url.params["From"])
            bis = _iso(req.url.params["To"])
            jetzt = dt.datetime.now(UTC)
            if bis - von < dt.timedelta(hours=1):
                return httpx.Response(200, json=[])                # "jetzt" (UTC) gibt es nichts
            t = (jetzt + dt.timedelta(hours=1)).replace(tzinfo=None, microsecond=0)
            return httpx.Response(200, json=[{"timestamp": t.isoformat(), "value": "350"}])
        return fake(req)
    s.klient.s = httpx.Client(transport=httpx.MockTransport(lokal))
    text = "\n".join(s.messen("17469"))
    assert "keine Werte in den letzten 2 min" in text and "ZUKUNFT" in text


def test_zeitstempel_lokal():
    from ramex.pmquality import _zeit
    naiv = "2026-12-15T10:00:00"
    erwartet = dt.datetime(2026, 12, 15, 10, 0).astimezone().timestamp()
    assert _zeit(naiv, lokal=True) == erwartet
    assert _zeit(naiv) == dt.datetime(2026, 12, 15, 10, 0, tzinfo=UTC).timestamp()
    assert _zeit("2026-12-15T10:00:00Z", lokal=True) == dt.datetime(2026, 12, 15, 10, 0, tzinfo=UTC).timestamp()


def test_messen_findet_extruder_ueber_nummer(tmp_path):
    fake = FakePm()
    e, s = _sammler(tmp_path, fake)
    s.hinweise["17469"] = "EX13"
    assert s.maschine_zu("13") == s.maschine_zu("EX13") == s.maschine_zu("17469") == "17469"
    assert "Extruder EX13 – Maschinennummer 17469" in s.messen("13")[0]


def test_standard_haelt_abfragen_klein_und_nachholen_begrenzt(tmp_path):
    """PM-QUALITY braucht ~60 ms je Wert und bricht nach ~30 s ab: kleine Fenster, nur die letzten Stunden."""
    e = PmEinstellungen.aus_dict({})
    assert e.aktuell_min <= 1 and e.fenster_min <= 5 and e.max_luecke_h <= 6
    sp = Speicher(tmp_path / "pm.sqlite3")
    sp.luecke_merken("1", "t1", "B", 5, 0, 1000)
    sp.luecke_merken("1", "t2", "B", 5, 0, 100)
    sp.luecken_begrenzen(500)
    assert sp.offen_s() == 500


def test_ruhige_signale_werden_selten_und_im_hintergrund_geprueft(tmp_path):
    """Abfragen ohne Daten dauern bei PM-QUALITY bis ~30 s – sie dürfen laufende Signale nicht aufhalten.
    Je Signal: ein warmer Extruder ohne Druck liefert Temperaturen, der Druck bleibt ruhig."""
    import time
    fake = FakePm()
    e, s = _sammler(tmp_path, fake, ruhe_pruefen_s=120)

    def ohne_druck(req):                     # warm, aber kein Druck: Druck-Datenpunkt (11) liefert nichts
        if req.url.path.endswith("/data"):
            fake.anfragen.append(req.url)
            if "/11/" in req.url.path:
                time.sleep(0.3)              # leere Abfragen sind langsam
                return httpx.Response(200, json=[])
        return fake(req)
    s.klient.s = httpx.Client(transport=httpx.MockTransport(ohne_druck))
    jetzt = dt.datetime.now(dt.timezone.utc)
    s.einmal(jetzt)                                                   # erste Runde: alles wird geprüft
    staende = {x["kanal"]: x for x in s.speicher.staende()}
    assert staende["t1"]["letzte_zeit"] and not staende["druck"]["letzte_zeit"]
    assert "17469" not in s.aus                                       # Temperaturen da -> nicht aus
    vorher = len(fake.anfragen)
    t0 = time.perf_counter()
    s.einmal(jetzt + dt.timedelta(seconds=10), warten=False)
    assert time.perf_counter() - t0 < 0.25                            # Druck (ruhig) wird nicht abgewartet …
    neu = fake.anfragen[vorher:]
    assert neu and not any("/11/" in u.path for u in neu)             # … und innerhalb 120 s gar nicht gefragt
    s._ruhig_geprueft[("17469", "druck")] = 0                         # 120 s später: wieder geprüft
    s.einmal(jetzt + dt.timedelta(seconds=20))
    assert any("/11/" in u.path for u in fake.anfragen[vorher:])
    s.stoppen()


class DatenPm(FakePm):
    """Wie FakePm, aber mit festen Werten je Datenpunkt – Werte lassen sich nachträglich eintragen."""

    def __init__(self):
        super().__init__()
        self.werte: dict[int, list[tuple[dt.datetime, float]]] = {11: [], 12: [], 13: [], 14: []}
        self.fehler: set[int] = set()

    def __call__(self, req):
        if "From" not in req.url.params:
            return super().__call__(req)
        self.anfragen.append(req.url)
        punkt = int(req.url.path.split("/")[-2])
        if punkt in self.fehler:
            return httpx.Response(500, text="Serverfehler")
        von, bis = _iso(req.url.params["From"]), _iso(req.url.params["To"])
        w = [{"timestamp": t.isoformat().replace("+00:00", "Z"), "value": str(x)}
             for t, x in sorted(self.werte[punkt]) if von <= t <= bis]
        seite, groesse = int(req.url.params["PageNumber"]), int(req.url.params["PageSize"])
        return httpx.Response(200, json=w[(seite - 1) * groesse: seite * groesse])


def _froms(fake, punkt):
    return [_iso(u.params["From"]) for u in fake.anfragen if "From" in u.params and f"/datapoints/{punkt}/" in u.path]


def test_live_holt_nur_neues_und_spaeter_verspaetete_werte(tmp_path):
    fake = DatenPm()
    e, s = _sammler(tmp_path, fake, verzug_s=20)
    jetzt = dt.datetime.now(UTC).replace(microsecond=0)
    fake.werte[12] = [(jetzt - dt.timedelta(seconds=i), 350.0 + i) for i in range(30, 0, -1)]
    s._kanal("17469", "B42", "t1", 12, jetzt)                              # Runde
    letzte = s.speicher.stand("17469", "t1")["letzte_zeit"]
    assert letzte == (jetzt - dt.timedelta(seconds=1)).timestamp()
    s._kanal("17469", "B42", "t1", 12, jetzt + dt.timedelta(seconds=1), live=True)   # erster Live-Abruf: Nachlese
    assert _froms(fake, 12)[-1] == jetzt - dt.timedelta(seconds=20)          # 20 s vor dem letzten Abruf
    fake.werte[12].append((jetzt + dt.timedelta(seconds=1), 999.0))
    s._kanal("17469", "B42", "t1", 12, jetzt + dt.timedelta(seconds=2), live=True)   # danach: nur ab letztem Wert
    assert _froms(fake, 12)[-1] >= jetzt - dt.timedelta(seconds=1)
    assert s.speicher.stand("17469", "t1")["letzte_zeit"] == (jetzt + dt.timedelta(seconds=1)).timestamp()
    # PM-QUALITY trägt einen älteren Wert verspätet ein: der schnelle Abruf sieht ihn nicht, die Nachlese schon
    spaet = jetzt - dt.timedelta(seconds=5, milliseconds=500)
    fake.werte[12].append((spaet, 123.0))
    s._kanal("17469", "B42", "t1", 12, jetzt + dt.timedelta(seconds=3), live=True)
    roh = dict(s.speicher.lesen("17469", 0, 2e10, roh=True)["t1"])
    assert spaet.timestamp() not in roh
    s._nachlese.clear()
    s._kanal("17469", "B42", "t1", 12, jetzt + dt.timedelta(seconds=4), live=True)
    roh = dict(s.speicher.lesen("17469", 0, 2e10, roh=True)["t1"])
    assert roh[spaet.timestamp()] == 123.0


def test_rasterfeld_aus_allen_rohwerten(tmp_path):
    sp = Speicher(tmp_path / "pm.sqlite3")
    t0 = 1_800_000_000.0
    for t, w in ((t0, 5.0), (t0 + 3, 9.0), (t0 + 6, 2.0)):               # einzeln geholt, wie Live
        sp.schreiben("M", "druck", 10, [(t, w)])
        sp.schreiben("M", "t1", 10, [(t, w * 10)])
    werte = sp.lesen("M", 0, 2e10)
    assert werte["druck"] == [(t0, 9.0)]                                  # Maximum über alle drei
    assert len(werte["t1"]) == 1 and abs(werte["t1"][0][1] - 160 / 3 * 10 / 10) < 1e-9   # Mittel über alle drei


def test_wartende_runde_blockiert_live_nicht_und_runde_laesst_live_extruder_aus(tmp_path):
    fake = DatenPm()
    e, s = _sammler(tmp_path, fake)
    jetzt = dt.datetime.now(UTC)
    s._wartend.add(("runde", "17469", "t1"))                              # steht noch in der Warteschlange
    f = s._abfrage("live", "17469", "B42", "t1", 12, jetzt)
    assert f is not None
    f.result()
    s._laeuft.add(("17469", "t1"))                                        # läuft gerade: Live nicht doppelt
    assert s._abfrage("live", "17469", "B42", "t1", 12, jetzt) is None
    s._laeuft.clear()
    s.live_maschinen = lambda: ["17469"]
    n = len(fake.anfragen)
    assert s.einmal(jetzt)["17469"] == "live" and len(fake.anfragen) == n


def test_live_setzt_nach_fehler_nur_kurz_aus(tmp_path):
    import time
    import pytest
    from ramex.pmquality import PmFehler
    fake = DatenPm()
    e, s = _sammler(tmp_path, fake)
    fake.fehler.add(12)
    jetzt = dt.datetime.now(UTC)
    with pytest.raises(PmFehler):
        s._kanal("17469", "B42", "t1", 12, jetzt, live=True)
    assert s._live_pause[("17469", "t1")] - time.time() <= e.live_fehler_pause_s
    assert ("17469", "t1") not in s._pause                                # die Runde fragt weiter
    with pytest.raises(PmFehler):
        s._kanal("17469", "B42", "t1", 12, jetzt)
    assert s._pause[("17469", "t1")] - time.time() > 60                   # Runde: lange Pause wie bisher
    fake.fehler.clear()
    s._live_pause.clear()
    s._kanal("17469", "B42", "t1", 12, jetzt, live=True)
    assert ("17469", "t1") not in s._pause                                # Live klappt: Runde auch wieder frei


def test_live_test_erkennt_verspaetete_werte(tmp_path):
    fake = DatenPm()
    e, s = _sammler(tmp_path, fake, verzug_s=20)
    uhr = [dt.datetime.now(UTC).timestamp()]
    basis = dt.datetime.fromtimestamp(uhr[0], UTC)
    fake.werte[12] = [(basis - dt.timedelta(seconds=2), 1.0)]

    def schlafen(x):
        uhr[0] += max(x, 1.0)
        if len(fake.anfragen) == 3:                                       # Wert 30 s verspätet eingetragen
            fake.werte[12].append((basis - dt.timedelta(seconds=30 - 3), 2.0))
            fake.werte[12].append((basis + dt.timedelta(seconds=2), 3.0))
    zeilen = []
    erg = s.live_test("17469", sekunden=6, fenster_s=40, ausgabe=zeilen.append, schlafen=schlafen,
                      uhr=lambda: uhr[0])
    assert erg["abrufe"] >= 5 and erg["nachgetragen"] == 1 and erg["nach_max_s"] > 20
    assert any("bitte erhöhen" in z for z in zeilen)
