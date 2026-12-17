import datetime as dt

import pytest
from fastapi.testclient import TestClient

from ramex.auftrag import auftrag_uebersicht, merkmal_statistik
from ramex.betrieb import (Abschnitt, StillstandRepo, abschnitte, anteile, gruende_zuordnen, signale)
from ramex.prozessdaten import Betrieb, Simulation
from ramex.web import create_app
from ramex.web.halle import abtastung_s, dauer_text, produktion

from test_hallenplan import anlagen_mit_position, lk  # noqa: F401

START = dt.datetime(2026, 12, 3, 10, 0)
SIM = Simulation({"steht": "steht", "auf": "aufheizen", "anlauf": "anlauf", "unruhig": "unruhig",
                  "ab": "abkuehlen"}, start=START)


def _sig(nr):
    grob = SIM.verlauf(nr, START - dt.timedelta(hours=24), START, 120)
    fein = SIM.verlauf(nr, START - dt.timedelta(minutes=60), START, 10)
    return signale(grob, fein, START)


def test_signale_je_szenario():
    s = _sig("17469")
    assert s.betrieb is Betrieb.LAEUFT and not s.anlauf and s.stabil == "ruhig" and s.druck_cv < 6
    assert _sig("unruhig").stabil == "stark"
    a = _sig("anlauf")
    assert a.betrieb is Betrieb.LAEUFT and a.anlauf and not a.seit_offen
    st = _sig("steht")
    assert st.stillstand and st.seit_offen and st.stabil == ""
    au = _sig("auf")
    assert au.betrieb is Betrieb.AUFHEIZEN and au.stillstand and START - au.seit < dt.timedelta(hours=2)


def test_abschnitte_glatt_ohne_nachfuellluecken():
    v = SIM.verlauf("anlauf", START - dt.timedelta(hours=24), START, 60)
    ab = abschnitte(v, START)
    # Nachfüllen zwischen zwei Hüben (Druck kurz ~0) darf keinen Stillstand erzeugen
    assert [a.betrieb for a in ab] == [Betrieb.LAEUFT, Betrieb.ABKUEHLEN, Betrieb.STEHT, Betrieb.AUFHEIZEN,
                                       Betrieb.LAEUFT]
    assert ab[0].offen_links and ab[-1].bis == START
    teile = anteile(ab, START - dt.timedelta(hours=8), START)
    assert abs(sum(t["breite"] for t in teile) - 100) < 0.5


def test_grund_gilt_fuer_den_stillstand_in_dem_er_erfasst_wurde():
    ab = [Abschnitt(START - dt.timedelta(hours=5), START - dt.timedelta(hours=3), Betrieb.STEHT),
          Abschnitt(START - dt.timedelta(hours=3), START - dt.timedelta(hours=1), Betrieb.LAEUFT),
          Abschnitt(START - dt.timedelta(hours=1), START, Betrieb.STEHT)]
    g = [{"ZEIT": START - dt.timedelta(hours=4), "GRUND": "Prüfung", "BEMERKUNG": None, "ERFASST_AM": START},
         {"ZEIT": START - dt.timedelta(minutes=20), "GRUND": "Hubrisse", "BEMERKUNG": "x", "ERFASST_AM": START},
         {"ZEIT": START - dt.timedelta(minutes=10), "GRUND": "Rohrwechsel", "BEMERKUNG": None,
          "ERFASST_AM": START + dt.timedelta(minutes=1)}]
    gruende_zuordnen(ab, g)
    assert [a.grund for a in ab] == ["Prüfung", None, "Rohrwechsel"]   # zuletzt erfasst gewinnt
    p = produktion(ab)
    assert round(p["anteil"]) == 40 and dict(p["je_grund"])["Prüfung"] == dt.timedelta(hours=2)


def test_stillstand_repo(repo):
    s = StillstandRepo(repo.engine)
    s.init_tabellen()
    s.setze("EX1", "Prüfung", zeit=START, benutzer="Max")
    with pytest.raises(ValueError):
        s.setze("EX1", "Kaffeepause")
    assert [g["GRUND"] for g in s.gruende("EX1", START - dt.timedelta(hours=1), START)] == ["Prüfung"]
    assert s.gruende("EX2", START - dt.timedelta(hours=1), START) == []


def test_hilfen():
    assert dauer_text(dt.timedelta(minutes=75)) == "1 h 15 min" and dauer_text(dt.timedelta(hours=50)) == "2 d 2 h"
    assert abtastung_s(dt.timedelta(hours=1)) == 5 and abtastung_s(dt.timedelta(days=30)) == 600
    st = merkmal_statistik([{"SAP_Merkmal": "AußenØ", "Messwert": "31,8"}, {"SAP_Merkmal": "AußenØ", "Messwert": "32.0"},
                            {"SAP_Merkmal": "Sicht", "Messwert": "X"}])
    assert st[0]["anzahl"] == 2 and st[0]["min"] == 31.8 and st[1]["mittel"] is None


def test_auftrag_uebersicht(repo, stamm, lk):  # noqa: F811
    from ramex.proben import probe_anlegen
    from ramex.config import Konfig
    anlagen_mit_position(stamm)
    jetzt = dt.datetime.now()
    assert auftrag_uebersicht("gibtsnicht", repo=repo, stamm=stamm, lk=lk) is None
    a = auftrag_uebersicht("A2", repo=repo, stamm=stamm, lk=lk, jetzt=jetzt)   # Messung aus der lk-Fixture
    assert a["anlagen"] == ["EX1"] and len(a["messungen"]) == 1 and a["teile"] == ["70789518"]
    assert a["bis"] <= jetzt and a["von"] < a["messungen"][0].datum


def test_detailseite_zeitraum_auftrag_und_zoom(cfg, repo, stamm, lk):  # noqa: F811
    anlagen_mit_position(stamm)
    c = TestClient(create_app(cfg, repo, stamm, lk, prozess=Simulation({"7772": "steht"})))
    bid = stamm.bereiche()[0]["ID"]
    plan = c.get(f"/halle/{bid}").text
    assert 'class="maschine b-laeuft' in plan and 'class="maschine b-steht"' in plan
    assert "Grund fehlt" not in plan                     # Stillstandsgrund nur noch als Info in „Jetzt zu tun“
    assert "Jetzt zu tun" in plan and 'class="strahl"' in plan
    d = c.get(f"/halle/{bid}?anlage=EX4").text
    assert 'id="stillstand"' in d and 'value="Kein Auftrag"' in d and "Stillstand melden" not in d
    c.post(f"/halle/{bid}/stillstand", data={"anlage": "EX4", "grund": "Kein Auftrag"})
    plan = c.get(f"/halle/{bid}").text
    assert "Kein Auftrag" in plan and "ohne-grund" not in plan
    jetzt = dt.datetime.now()
    von = (jetzt - dt.timedelta(hours=3)).strftime("%Y-%m-%dT%H:%M")
    bis = (jetzt - dt.timedelta(hours=1)).strftime("%Y-%m-%dT%H:%M")
    d = c.get(f"/halle/{bid}?anlage=EX1&von={von}&bis={bis}").text
    assert f'value="{von}"' in d and "Zurück zu „jetzt“" in d and "location.reload" not in d
    assert "Im gewählten Zeitraum" in d and 'class="band b-laeuft' in d
    d = c.get(f"/halle/{bid}?anlage=EX1&auftrag=A2").text
    assert "Auftrag A2" in d and "Zwischenprüfung" in d
    assert "keine Daten gefunden" in c.get(f"/halle/{bid}?anlage=EX1&auftrag=nix").text
    api = c.get(f"/api/halle/{bid}").json()["anlagen"]
    assert {x["key"]: x["betrieb"] for x in api}["EX4"] == "steht"


def test_marker_anklicken_zeigt_messwerte_und_probe(cfg, repo, stamm, lk):  # noqa: F811
    """Messung/Probe im Prozessverlauf anklicken: Fenster mit Messwerten bzw. Prüfungen, Link zur Proben-ID."""
    import types
    from ramex.proben import probe_anlegen
    anlagen_mit_position(stamm)
    m = lk.auftrag_messungen("A2")[0]
    nr = stamm.anlage("EX1").maschinennr

    class Mw:
        def nach_auftrag(self, auftrag):
            basis = {"Auftrag": auftrag, "Maschine": nr, "Teilenummer": "70789518", "Messreihe": 3}
            return [{**basis, "SAP_Merkmal": "10", "Messwert": "4,1", "Datum": m.datum},
                    {**basis, "SAP_Merkmal": "10", "Messwert": "4,3", "Datum": m.datum},
                    {**basis, "SAP_Merkmal": "20", "Messwert": "X", "Datum": m.datum},
                    {**basis, "SAP_Merkmal": "10", "Messwert": "9,9", "Messreihe": 2,         # frühere Messreihe
                     "Datum": m.datum - dt.timedelta(minutes=5)},
                    {**basis, "SAP_Merkmal": "10", "Messwert": "7,7",                         # ganz andere Messung
                     "Datum": m.datum - dt.timedelta(hours=4)}]
    c = TestClient(create_app(cfg, repo, stamm, lk, mess=types.SimpleNamespace(mw=Mw()),
                              prozess=Simulation({})))
    p = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="70789518", material="PTFE",
                      verfahren=cfg.verfahren, charge="C1", auftrag="A2", benutzer="t", drucken=False)
    pid = p.pid
    bid = stamm.bereiche()[0]["ID"]
    d = c.get(f"/halle/{bid}?anlage=EX1&auftrag=A2").text
    assert 'marker messung_io klickbar' in d or 'marker messung_nio klickbar' in d
    assert 'data-ref="A2"' in d and 'class="ereignis-link"' in d and 'data-ereignis="/halle/ereignis/EX1"' in d
    zeit = int(m.datum.timestamp() * 1000)
    h = c.get("/halle/ereignis/EX1", params={"art": "messung_io", "zeit": zeit, "ref": "A2"}).text
    assert "Messung" in h and "4,1 · 4,3" in h and "X" in h and "9,9" not in h and "7,7" not in h
    assert "<html" not in h.lower()                                        # nur der Ausschnitt
    h = c.get("/halle/ereignis/EX1", params={"art": "probe", "zeit": zeit, "ref": pid}).text
    assert f'href="/probe/{pid}"' in h and "Zur Probe" in h
    assert c.get("/halle/ereignis/EX1", params={"art": "probe", "zeit": zeit, "ref": "nix"}).status_code == 404


def test_auftragsseite_zeigt_zwischenpruefung_ohne_laborwerte(cfg, repo, stamm, lk):  # noqa: F811
    """Messwerte der Zwischenprüfung (EKTB_Messwerte) erscheinen auf /auftrag/…, auch ohne Laborwerte."""
    import types
    from ramex.auftrag_labor import auftrag_varianten
    anlagen_mit_position(stamm)
    nr = stamm.anlage("EX1").maschinennr

    class Mw:
        def nach_auftrag(self, auftrag):
            if auftrag != "000001234567":
                return []
            b = {"Auftrag": auftrag, "Maschine": nr, "Teilenummer": "70789518", "Messreihe": 1,
                 "Datum": dt.datetime(2026, 12, 17, 9, 0)}
            return [{**b, "SAP_Merkmal": "10", "Messwert": "4,1"}, {**b, "SAP_Merkmal": "10", "Messwert": "4,5"}]
    assert auftrag_varianten("1234567") == ["1234567", "000001234567"]
    c = TestClient(create_app(cfg, repo, stamm, lk, mess=types.SimpleNamespace(mw=Mw()), prozess=Simulation({})))
    h = c.get("/auftrag/1234567").text
    assert "Zwischenprüfung an der Maschine" in h and "2 Messwerte" in h and "EX1" in h
    assert "Laborwerte aus der Materialdatenbank gibt es zu diesem Auftrag noch nicht" in h
    assert "Prozessverlauf an der Maschine" in h
    assert 'class="zp-auf" aria-expanded="false"' in h and '<tr class="zp-einzeln" id="zp-1" hidden>' in h
    assert '<span class="zp-wert">4,1</span><span class="zp-wert">4,5</span>' in h and "17.12.2026 09:00" in h


def test_seiten_mit_wenigen_abfragen_und_zeitmessung(cfg, repo, stamm, lk):  # noqa: F811
    """Übers Firmennetz kostet jede Abfrage Zeit: Hallenplan ohne Abfragen je Anlage, Messung im Kopf."""
    anlagen_mit_position(stamm)
    c = TestClient(create_app(cfg, repo, stamm, lk, prozess=Simulation({})))
    bid = stamm.bereiche()[0]["ID"]
    c.get(f"/halle/{bid}")
    r = c.get(f"/halle/{bid}")
    anzahl = int(r.headers["Server-Timing"].split('"')[1].split()[0])
    assert anzahl <= 25 and "gesamt;dur=" in r.headers["Server-Timing"]
    assert 'type="speculationrules"' in r.text


def test_stammdaten_zwischenspeicher_sieht_aenderungen_sofort(stamm):
    a = stamm.anlagen()[0]
    assert stamm.anlage(a.key).name == a.name
    stamm.setze_anlage_felder(a.key, maschinennr="99999")
    assert stamm.anlage(a.key).maschinennr == "99999"           # Schreiben leert den Speicher
    x = stamm.anlage(a.key)
    x.maschinennr = "nur lokal"
    assert stamm.anlage(a.key).maschinennr == "99999"           # Kopien – Änderungen bleiben lokal
