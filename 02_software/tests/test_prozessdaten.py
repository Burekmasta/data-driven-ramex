import datetime as dt

import pytest
from fastapi.testclient import TestClient

from ramex.kurven import Marker, diagramm
from ramex.prozessdaten import (KANAELE, Betrieb, Simulation, Verlauf, aktuelle_werte, betrieb, quelle_aus_konfig,
                                verdichten)
from ramex.web import create_app

from test_hallenplan import anlagen_mit_position, lk  # noqa: F401  (Fixture wiederverwenden)

START = dt.datetime(2026, 11, 26, 8, 0)
SIM = Simulation({"a": "aufheizen", "b": "abkuehlen", "c": "bereit", "d": "steht"}, start=START)


@pytest.mark.parametrize("nr, erwartet", [("17469", Betrieb.LAEUFT), ("a", Betrieb.AUFHEIZEN),
                                          ("b", Betrieb.ABKUEHLEN), ("c", Betrieb.BEREIT), ("d", Betrieb.STEHT)])
def test_betriebszustand_aus_kurven(nr, erwartet):
    v = SIM.verlauf(nr, START - dt.timedelta(hours=1), START, schritt_s=30)
    assert betrieb(v, START) is erwartet


def test_aufheizen_endet_im_betrieb():
    """Nach rund 2 h Aufheizen erreicht die Anlage die Sollwerte und presst wieder."""
    spaeter = START + dt.timedelta(hours=2)
    v = SIM.verlauf("a", spaeter - dt.timedelta(minutes=30), spaeter, schritt_s=30)
    assert betrieb(v, spaeter) is Betrieb.LAEUFT


def test_simulation_deterministisch_und_ohne_spruenge():
    v1 = SIM.verlauf("17469", START - dt.timedelta(days=7), START, schritt_s=300)
    v2 = SIM.verlauf("17469", START - dt.timedelta(days=7), START, schritt_s=300)
    assert v1.werte == v2.werte
    t = v1.werte["t3"]
    assert max(abs(b - a) for a, b in zip(t, t[1:])) < 20      # kein Temperatursprung beim Phasenwechsel
    assert min(t) < 150                                         # Stillstand mit Abkühlen in der Woche


def test_verdichten_behaelt_spitzendruck():
    v = SIM.verlauf("17469", START - dt.timedelta(hours=2), START, schritt_s=10)
    k = verdichten(v, 50)
    assert len(k) == 50
    assert max(k.werte["druck"]) == max(v.werte["druck"])
    assert aktuelle_werte(v)["druck"] > 100                    # Spitze der letzten 10 min, nicht der Momentanwert


def test_leerer_verlauf():
    assert betrieb(Verlauf()) is Betrieb.UNBEKANNT
    assert all(w is None for w in aktuelle_werte(Verlauf()).values())


def test_quelle_aus_konfig():
    assert quelle_aus_konfig("") is None
    assert isinstance(quelle_aus_konfig("simulation"), Simulation)
    from ramex.pmquality import PmQualityQuelle
    assert isinstance(quelle_aus_konfig("pm_quality", einstellungen={"speicher": ":memory:"}), PmQualityQuelle)
    with pytest.raises(ValueError):
        quelle_aus_konfig("xyz")


def test_diagramm_svg_mit_markern():
    von, bis = START - dt.timedelta(hours=8), START + dt.timedelta(hours=2)
    v = SIM.verlauf("17469", von, START, schritt_s=60)
    svg = diagramm(v, von, bis, START, [
        Marker(START - dt.timedelta(hours=3), "messung_io", "Messung i.O."),
        Marker(START - dt.timedelta(hours=1), "messung_nio", "Messung n.i.O."),
        Marker(START + dt.timedelta(hours=1), "faellig", "fällig"),
        Marker(START + dt.timedelta(hours=9), "probe", "außerhalb")])
    assert svg.startswith("<svg") and svg.count('class="linie') == len(KANAELE)
    assert "messung_io" in svg and "messung_nio" in svg and "Messung fällig 09:00" in svg
    assert "außerhalb" not in svg and "Zone 4" in svg and "jetzt" in svg
    # fällige Messung hinter dem Fenster: Hinweis am Rand
    weit = diagramm(v, von, bis, START, [Marker(START + dt.timedelta(hours=20), "faellig", "x")])
    assert "nächste Messung 27.11. 04:00 →" in weit


def test_hallenplan_und_detail_mit_kurven(cfg, repo, stamm, lk):  # noqa: F811
    anlagen_mit_position(stamm)
    c = TestClient(create_app(cfg, repo, stamm, lk, prozess=Simulation({"7772": "steht"})))
    bid = stamm.bereiche()[0]["ID"]
    plan = c.get(f"/halle/{bid}").text
    assert 'id="leitstand"' in plan and plan.count('class="strahl"') == 3 and "b-steht" in plan
    assert "Balken = letzte 8 h" in plan and 'preserveAspectRatio="none"' in plan
    d = c.get(f"/halle/{bid}?anlage=EX1&zeitraum=24h").text
    assert 'class="kurve"' in d and 'id="kurve-daten"' in d and 'aria-current="true">24 h' in d
    assert "Laborprobe & Labels" in d and "Werte als Tabelle" in d
    api = c.get("/api/prozess/EX4?stunden=1").json()
    assert api["betrieb"] == "steht" and len(api["zeiten"]) == len(api["werte"]["t1"]) > 50
    assert c.get(f"/api/halle/{bid}").json()["anlagen"][0]["betrieb"] in {b.value for b in Betrieb}


def test_ohne_quelle_keine_kurven(cfg, repo, stamm, lk):  # noqa: F811
    anlagen_mit_position(stamm)
    c = TestClient(create_app(cfg, repo, stamm, lk))
    bid = stamm.bereiche()[0]["ID"]
    plan = c.get(f"/halle/{bid}").text
    assert 'id="leitstand"' in plan and "class=\"strahl\"" not in plan and "Jetzt zu tun" in plan
    assert "Prozesskurven sind nicht eingerichtet" in c.get(f"/halle/{bid}?anlage=EX1").text
    assert c.get("/api/prozess/EX1").status_code == 404


def test_kacheln_wachsen_ohne_ueberlappung():
    from ramex.web.halle import kachel_geometrie
    pos = {"A": (100, 100), "B": (300, 100), "C": (100, 250), "D": (180, 440)}
    g = kachel_geometrie(pos)["kacheln"]
    assert g["A"]["breite"] > 0 and g["A"]["hoehe"] > 0
    for a in g:
        for b in g:
            if a < b:
                ka, kb = g[a], g[b]
                ueber_x = ka["links"] < kb["links"] + kb["breite"] and kb["links"] < ka["links"] + ka["breite"]
                ueber_y = ka["oben"] < kb["oben"] + kb["hoehe"] and kb["oben"] < ka["oben"] + ka["hoehe"]
                assert not (ueber_x and ueber_y), (a, b)


def test_verdichten_behaelt_jeden_hub():
    """Druck 1× je Sekunde, Hub alle 40 s (kurz auf 0): nach dem Verdichten ist jeder Hub noch sichtbar."""
    import datetime as dt
    from ramex.prozessdaten import Verlauf, verdichten
    t0 = dt.datetime(2026, 12, 17, 9, 0)
    v = Verlauf()
    for s in range(6 * 3600):
        v.zeiten.append(t0 + dt.timedelta(seconds=s))
        v.werte.setdefault("druck", []).append(0.0 if s % 40 < 3 else 20.0)
        v.werte.setdefault("zyklus", []).append(float(s % 40))
        v.werte.setdefault("t1", []).append(360.0)
    k = verdichten(v, 3000)
    assert len(k) <= 3000 and len(k.werte["druck"]) == len(k.zeiten)
    assert min(k.werte["druck"]) == 0.0 and max(k.werte["druck"]) == 20.0
    # in jedem Abschnitt mit Hub (≥ 1 Nullstelle) bleibt die 0 erhalten – keine „sporadischen“ Einbrüche
    nullen = sum(1 for w in k.werte["druck"] if w == 0.0)
    assert nullen >= 6 * 3600 // 40 * 0.95
    assert max(k.werte["zyklus"]) == 39.0 and set(k.werte["t1"]) == {360.0}
