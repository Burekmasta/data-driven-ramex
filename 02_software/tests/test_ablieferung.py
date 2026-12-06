import datetime as dt

import openpyxl
import pytest
from fastapi.testclient import TestClient

from ramex.ablieferung import AblieferungFehler, AblieferungRepo, datum, importiere_ablieferungen, zahl
from ramex.planung import PlanungRepo
from ramex.web import create_app


@pytest.fixture
def ab(repo):
    a = AblieferungRepo(repo.rx_engine)
    a.init_tabellen()
    return a


def test_werte_aus_der_excel():
    assert [zahl(x) for x in (1100, 31.5, "31,5", "250 Stück", "20m", "12+130", "-", "ohne", None, "ohne Matkompo")] == \
        [1100, 31.5, 31.5, 250, 20, 142, None, None, None, None]
    assert datum("03.01.2022") == dt.date(2022, 1, 3) and datum(dt.datetime(1900, 1, 7)) is None
    assert datum("1.2.23") == dt.date(2023, 2, 1) and datum("31.02.2024") is None and datum("12.03.20222") is None


def test_erfassen_und_auswerten(ab):
    ab.speichern(None, {"datum": "2026-11-02", "fa": "8964366", "teilenummer": "70064858", "anlage": "EX1",
                        "menge": "900", "ausschuss": "100", "teillieferung": True, "rohstoff_soll_kg": "400",
                        "rohstoff_ist_kg": "440", "soll": "1800"})
    ab.speichern(None, {"datum": "05.12.2026", "fa": "8964366", "teilenummer": "70064858", "anlage": "EX1",
                        "menge": "950", "ausschuss": "50"})
    ab.speichern(None, {"datum": "2026-12-01", "fa": "9000185", "teilenummer": "70054108", "anlage": "EX8",
                        "menge": "1000", "ausschuss": "0"})
    a = ab.auswertung()
    assert (a["gesamt"].menge, a["gesamt"].ausschuss) == (2850, 150) and a["gesamt"].quote == pytest.approx(5.0)
    a_vorher = a
    assert a["gesamt"].roh_abweichung == pytest.approx(10.0)
    ab.speichern(None, {"fa": "X", "menge": "1", "rohstoff_soll_kg": "449008", "rohstoff_ist_kg": "450"})
    a = ab.auswertung()
    assert a["gesamt"].roh_abweichung == pytest.approx(10.0) and a["gesamt"].roh_unplausibel == 1
    a = a_vorher
    assert [m for m, _ in a["monate"]] == ["2026-11", "2026-12"]
    fa = dict(a["auftraege"])["8964366"]
    assert fa["summe"].menge == 1850 and fa["soll"] == 1800 and not fa["offen"] and fa["datum"] == dt.date(2026, 12, 5)
    assert dict(a["extruder"])["EX1"].quote == pytest.approx(150 / 2000 * 100)
    assert len(ab.liste(anlage="EX8")) == 1 and len(ab.liste(suche="7006")) == 2
    assert len(ab.liste(von=dt.date(2026, 12, 1), bis=dt.date(2026, 12, 31), suche="700")) == 2
    with pytest.raises(AblieferungFehler, match="FA oder Teilenummer"):
        ab.speichern(None, {"menge": "5"})
    with pytest.raises(AblieferungFehler, match="Liefermenge oder Ausschuss"):
        ab.speichern(None, {"fa": "1"})
    with pytest.raises(AblieferungFehler, match="Zahl"):
        ab.speichern(None, {"fa": "1", "menge": "viel"})


def ablieferungen(pfad):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Aufträge abgeliefert"
    ws.append(["Datum", "Name", " Teillieferung", "Teilenummer", "Auftragnummer", "Lieferung", "Ausschuß", "Extruder",
               "Rohstoff", "SOLL gesamt ", "Rohstoff Soll (kg)", "Rohstoff IST (kg)", "Ist gewogen", "Bemerkung"])
    ws.append([dt.datetime(2022, 1, 3), None, None, 70093563, 7514935, 1100, 0, 12, "HS22219", 1000, 413.68, 248.66, 360, "Chargenbezogen"])
    ws.append(["04.01.2022", "Werker", "X", 70596000, 7511266, 401, 50, 3, "Inoflon510", 351, "395,25", "537", "-", None])
    ws.append([dt.datetime(1900, 1, 7), None, "nein", 70000295, 8142459, "156 Stück", "12+3", 7, "HS22167", "-", "-", "-", "-", None])
    ws.append([None, None, None, None, None, None, None, None, None, None, None, None, None, None])
    wb.save(pfad)
    return pfad


def test_import(tmp_path, ab):
    datei = ablieferungen(tmp_path / "RAM Planung.xlsx")
    ab.speichern(None, {"fa": "1", "menge": "1"})                   # in RAMEX erfasst -> bleibt
    assert importiere_ablieferungen(datei, ab) == {"zeilen": 3, "ohne_datum": 1}
    assert importiere_ablieferungen(datei, ab)["zeilen"] == 3        # erneut: ersetzt, verdoppelt nicht
    rows = {r["FA"]: r for r in ab.liste()}
    assert len(rows) == 4
    assert (rows["7511266"]["TEILLIEFERUNG"], rows["7511266"]["ROHSTOFF_SOLL_KG"], rows["7511266"]["ANLAGE"]) == (True, 395.25, "EX3")
    assert (rows["8142459"]["MENGE"], rows["8142459"]["AUSSCHUSS"], rows["8142459"]["DATUM"]) == (156, 15, None)
    assert rows["7514935"]["DATUM"] == dt.date(2022, 1, 3) and rows["7514935"]["QUELLE"] == "excel"


def test_im_browser_mit_planung(cfg, repo, stamm, ab):
    plan = PlanungRepo(repo.rx_engine)
    plan.init_tabellen()
    plan.speichern("9014720", {"teilenummer": "T-FRR", "anlage": "EX1", "menge": "500"})
    c = TestClient(create_app(cfg, repo, stamm))
    form = c.get("/ablieferung/neu?fa=9014720").text
    assert 'value="T-FRR"' in form and 'value="500"' in form and "Auftrag in der Planung abschließen" in form
    r = c.post("/ablieferung/neu", data={"fa": "9014720", "teilenummer": "T-FRR", "anlage": "EX1", "menge": "480",
                                        "ausschuss": "20", "abschliessen": "1", "datum": dt.date.today().isoformat()},
               follow_redirects=False)
    assert r.status_code == 303 and "abgeschlossen" in r.headers["location"]
    assert plan.auftrag("9014720").erledigt_am is not None
    seite = c.get("/ablieferung").text
    assert "9014720" in seite and "4,0 %" in seite
    eid = ab.liste()[0]["ID"]
    assert "Ablieferung bearbeiten" in c.get(f"/ablieferung/{eid}").text
    c.post(f"/ablieferung/{eid}", data={"aktion": "loeschen"})
    assert ab.liste() == []
    assert "Liefermenge oder Ausschuss" in c.post("/ablieferung/neu", data={"fa": "1"}).text


def test_einzelpositionen_mit_uhrzeit(cfg, repo, stamm, ab):
    import datetime as dt
    heute = dt.date.today().isoformat()
    ab.speichern(None, {"fa": "9001", "teilenummer": "T", "menge": "40", "teillieferung": True, "datum": heute,
                        "bemerkung": "aus Lager: 1-1, 1-2 · 20 Stk / 40 m"})
    ab.speichern(None, {"fa": "9001", "teilenummer": "T", "menge": "10", "datum": "2026-11-02"})   # nachträglich
    a = ab.auswertung()
    pos = dict(a["auftraege"])["9001"]["positionen"]
    assert [p["herkunft"] for p in pos] == ["Formular", "Lager"]                     # zeitlich sortiert
    assert pos[1]["mit_uhrzeit"] and pos[1]["faecher"] == "1-1, 1-2" and not pos[0]["mit_uhrzeit"]
    c = TestClient(create_app(cfg, repo, stamm))
    seite = c.get("/ablieferung?zeitraum=alle").text
    assert "Einzelpositionen" in seite and 'class="ab-pos"' in seite and "1-1, 1-2" in seite
    assert dt.datetime.now().strftime("%d.%m.%y ") in seite                         # Datum mit Uhrzeit
