import datetime as dt

import pytest
import sqlalchemy as sa
from fastapi.testclient import TestClient

from ramex.hallenplan import (LeistungskennwerteRepo, Zustand, berechne_status, hallenstatus, LetzteMessung,
                              normalisiere_teilenummer, stunden_grenzen)
from ramex.web import create_app

from conftest import lk_messung, lk_schema

JETZT = dt.datetime(2026, 11, 25, 12, 30)      # feste Zeit für die reinen Logiktests (Stundengrenzen!)
# Datenbank-Daten für die Webseiten relativ zur echten Uhrzeit – die Seite rechnet mit datetime.now()
BASIS = dt.datetime.now().replace(second=0, microsecond=0)


def test_teilenummer_wie_vba():
    assert normalisiere_teilenummer(" 70 789\xa0518\t") == "70789518"
    assert normalisiere_teilenummer(70789518.0) == "70789518"
    assert normalisiere_teilenummer("abc") == "ABC" and normalisiere_teilenummer(None) == ""


def test_datediff_zaehlt_stundengrenzen():
    assert stunden_grenzen(dt.datetime(2026, 1, 1, 10, 59), dt.datetime(2026, 1, 1, 11, 1)) == 1
    assert stunden_grenzen(dt.datetime(2026, 1, 1, 10, 0), dt.datetime(2026, 1, 1, 10, 59)) == 0


@pytest.mark.parametrize("datum,nio,still,intervalle,zustand,rest", [
    (JETZT - dt.timedelta(hours=2), "", False, {}, Zustand.IO, 22),
    (JETZT - dt.timedelta(hours=2), "NIO", False, {}, Zustand.NIO, 22),
    (JETZT - dt.timedelta(hours=9), " nio ", False, {}, Zustand.NIO, 15),
    (JETZT - dt.timedelta(hours=9), "", False, {"70789518": 8.0}, Zustand.FAELLIG, -1),
    # 7 h 59 min: noch grün, aber der Timer zeigt schon 0 h (VBA DateDiff zählt 8 Stundengrenzen)
    (JETZT - dt.timedelta(hours=7, minutes=59), "", False, {"70789518": 8.0}, Zustand.IO, 0),
    (JETZT - dt.timedelta(hours=2), "", True, {}, Zustand.STILLSTAND, 22),
])
def test_status_wie_main_ram(datum, nio, still, intervalle, zustand, rest):
    st = berechne_status("17469", LetzteMessung("17469", "70789518", datum, nio), still, intervalle, JETZT)
    assert st.zustand is zustand and st.rest_h == rest


def test_ohne_messung_blau_ohne_timer():
    st = berechne_status("17469", None, False, {}, JETZT)
    assert st.zustand is Zustand.KEINE_DATEN and st.rest_h is None and st.timer_text == ""


@pytest.fixture
def lk(repo) -> LeistungskennwerteRepo:
    lk_schema(repo.engine)
    e = repo.engine
    lk_messung(e, "17469", "A1", "70789518", BASIS - dt.timedelta(hours=30))
    lk_messung(e, "17469", "A2", "70789518", BASIS - dt.timedelta(hours=3))        # jüngste zählt
    lk_messung(e, "8169", "B1", "70000001", BASIS - dt.timedelta(hours=2), "NIO")
    lk_messung(e, "8169", "B1", "70000001", None)    # leeres Datum: ORDER BY sortiert es nach vorn
    lk_messung(e, "7772", "C1", "70000002", BASIS, abteilung="Andere Insel")         # andere Abteilung
    with e.begin() as c:
        c.execute(sa.text("INSERT INTO RAMEX (Maschine, Stillstand) VALUES ('17469', 0), ('8169', 0), ('7772', 1)"))
    return LeistungskennwerteRepo(e)


def test_letzte_messung_je_maschine(lk):
    m = lk.letzte_messungen("Insel 4 RAM")
    assert set(m) == {"17469", "8169"}
    assert m["17469"].auftrag == "A2"
    assert m["8169"].datum == BASIS - dt.timedelta(hours=2) and m["8169"].nio == "NIO"
    h = hallenstatus(lk, "Insel 4 RAM", ["17469", "8169", "7772"], {"70789518": 8.0}, BASIS)
    assert h.status["17469"].zustand is Zustand.IO and h.status["17469"].rest_h == 5
    assert h.status["7772"].zustand is Zustand.STILLSTAND


def test_ohne_datenbank_trotzdem_plan():
    h = hallenstatus(None, "Insel 4 RAM", ["1"], {}, JETZT)
    assert h.fehler and h.status == {}


def anlagen_mit_position(stamm) -> None:
    b = stamm.bereiche()[0]
    stamm.speichere_bereich(b["ID"], name=b["NAME"], abteilung_id=b["ABTEILUNG_ID"], drucker_id=b["DRUCKER_ID"],
                            lk_abteilung="Insel 4 RAM")
    for key, nr, x, y in (("EX1", "17469", 885, 157), ("EX2", "8169", 664, 158), ("EX4", "7772", 466, 306)):
        stamm.speichere_anlage(key, name=f"Extruder {key}", bereich_id=b["ID"], pruefungen=["Flachzug"],
                               maschinennr=nr, pos_x=x, pos_y=y)


@pytest.fixture
def client(cfg, repo, stamm, lk):
    anlagen_mit_position(stamm)
    return TestClient(create_app(cfg, repo, stamm, lk))


def test_hallenplan_seite(client, stamm):
    r = client.get("/halle", follow_redirects=True)
    assert r.status_code == 200 and "EX4" in r.text and "Nächste Messungen" in r.text and "z-io" in r.text
    bid = stamm.bereiche()[0]["ID"]
    d = client.get(f"/halle/{bid}?anlage=EX1")
    assert "Laborprobe & Labels" in d.text and "/anlage/EX1?teil=70789518" in d.text and "17469.xlsm" in d.text
    api = client.get(f"/api/halle/{bid}").json()
    assert {a["key"]: a["zustand"] for a in api["anlagen"]} == {"EX1": "io", "EX2": "nio", "EX4": "stillstand"}


def test_stillstandsgrund_erfassen(client, stamm):
    bid = stamm.bereiche()[0]["ID"]
    r = client.post(f"/halle/{bid}/stillstand", data={"anlage": "EX1", "grund": "Kein Auftrag"})
    assert "Stillstandsgrund „Kein Auftrag“ gespeichert" in r.text
    r = client.post(f"/halle/{bid}/stillstand", data={"anlage": "EX1", "grund": "Erfunden"})
    assert "Grund aus der Liste" in r.text


def test_ohne_prozessdaten_gilt_alter_schalter(lk):
    h = hallenstatus(lk, "Insel 4 RAM", ["7772"], {}, BASIS)
    assert h.status["7772"].zustand is Zustand.STILLSTAND
    h = hallenstatus(lk, "Insel 4 RAM", ["7772", "17469"], {}, BASIS, stillstand_auto={"7772": False, "17469": True})
    assert h.status["7772"].zustand is not Zustand.STILLSTAND and h.status["17469"].zustand is Zustand.STILLSTAND


def test_pruefung_starten_belegt_teil_vor(client):
    r = client.get("/anlage/EX1?teil=T-FRR")
    assert 'value="T-FRR"' in r.text and 'value="EPDM70"' in r.text
