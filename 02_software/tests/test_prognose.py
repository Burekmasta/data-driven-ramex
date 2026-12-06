import datetime as dt
from types import SimpleNamespace as NS

import pytest
from fastapi.testclient import TestClient

from ramex.ablieferung import AblieferungRepo
from ramex.belegung import Belegung, BelegungRepo
from ramex.planung import PlanungRepo
from ramex.prognose import berechnen, kavitaeten, plus_arbeitszeit
from ramex.web import create_app

MO = dt.datetime(2026, 12, 7, 8, 0)          # Montag


def test_kavitaeten_und_arbeitszeit():
    assert [kavitaeten(x) for x in ("6-Fach kurz", "10-Fach lang", "1 - Fach", "12 fach", "", None)] == [6, 10, 1, 12, None, None]
    assert plus_arbeitszeit(MO, 10, 24, 7) == MO + dt.timedelta(hours=10)
    assert plus_arbeitszeit(MO, 16, 24, 5) == dt.datetime(2026, 12, 8, 0, 0)       # Mo 8:00 + 16 h
    fr = dt.datetime(2026, 12, 11, 20, 0)
    assert plus_arbeitszeit(fr, 10, 24, 5) == dt.datetime(2026, 12, 14, 6, 0)      # Wochenende übersprungen
    assert plus_arbeitszeit(dt.datetime(2026, 12, 7, 15, 0), 4, 16, 5) == dt.datetime(2026, 12, 8, 3, 0)  # 2 Schichten
    # 3 Schichten Mo–Fr: Freitag-Nachtschicht läuft bis Samstag 6:00, weiter geht es Montag 6:00
    assert plus_arbeitszeit(dt.datetime(2026, 12, 11, 22, 0), 10, 24, 5, 6) == dt.datetime(2026, 12, 14, 8, 0)
    assert plus_arbeitszeit(dt.datetime(2026, 12, 7, 2, 0), 1, 24, 5, 6) == dt.datetime(2026, 12, 7, 7, 0)  # Mo 2 Uhr: noch Wochenende


def _auftrag(fa, extruder, menge, teil="T1", rohre="6-Fach", sl=None, termin=None):
    return NS(fa=fa, extruder=extruder, menge=menge, teilenummer=teil, laeuft_auf="", termin=termin,
              teil={"ROHRE": rohre, "STUNDENLEISTUNG": sl}, erledigt_am=None)


def test_berechnen_laufend_und_geplant():
    anlagen = [NS(key="EX1"), NS(key="EX2")]
    bel = {"EX1": Belegung("EX1", fa="100", teilenummer="T1", rohre="6-Fach", stundenleistung=10),
           "EX2": Belegung("EX2", fa="200", teilenummer="T2", rohre="4-Fach")}
    auftraege = [_auftrag("100", "EX1", 1200), _auftrag("101", "EX1", 600), _auftrag("102", "EX1", 300, teil="T9", sl=5, rohre="2-Fach"),
                 _auftrag("103", "EX1", 100, teil="T8"), _auftrag("201", "EX2", 100)]
    out, frei = berechnen(anlagen=anlagen, belegung=bel, auftraege=auftraege, geliefert={"100": 600},
                          soll_aus_ablieferung={}, gemessen={}, jetzt=MO, stunden_pro_tag=24, tage_pro_woche=7,
                          ruestzeit_h=2)
    p = out["100"]                                     # Rest 600 bei 10 × 6 = 60/h -> 10 h
    assert (p.rest, p.leistung_h, p.quelle, p.ende) == (600, 60, "Belegung", MO + dt.timedelta(hours=10))
    assert out["101"].start == MO + dt.timedelta(hours=12) and out["101"].ende == MO + dt.timedelta(hours=22)  # gleiches Teil
    assert out["102"].quelle == "Stammdaten" and out["102"].ende == MO + dt.timedelta(hours=24 + 30)
    assert out["103"].fehlt.startswith("Stundenleistung fehlt") and frei["EX1"] is None
    assert out["200"].fehlt == "Menge des laufenden Auftrags fehlt"
    assert out["201"].fehlt.startswith("Stundenleistung fehlt") and "FA 200" in out["201"].unsicher   # ab jetzt gerechnet
    out, _ = berechnen(anlagen=anlagen, belegung=bel, auftraege=auftraege, geliefert={"100": 600}, soll_aus_ablieferung={},
                       gemessen={"EX1": (20.0, MO)}, jetzt=MO, stunden_pro_tag=24, tage_pro_woche=7)
    assert out["100"].quelle == "gemessen" and out["100"].ende == MO + dt.timedelta(hours=5)    # Messwert hat Vorrang


@pytest.fixture
def repos(repo):
    b, p, a = BelegungRepo(repo.rx_engine), PlanungRepo(repo.rx_engine), AblieferungRepo(repo.rx_engine)
    for x in (b, p, a):
        x.init_tabellen()
    return b, p, a


def test_planung_zeigt_prognose_und_verfehlten_termin(cfg, repo, stamm, repos):
    bel, plan, ab = repos
    cfg.planung_tage_pro_woche = 7
    stamm.speichere_teil("T-NEU", stundenleistung="2", rohre="1-Fach", neu=True)
    bel.speichern("EX1", {"fa": "9000001", "teilenummer": "T-FRR", "rohre": "6-Fach", "stundenleistung": "10"})
    plan.speichern("9000001", {"anlage": "EX1", "menge": "600", "teilenummer": "T-FRR"})
    plan.speichern("9000002", {"anlage": "EX1", "menge": "200", "teilenummer": "T-NEU",
                               "termin": dt.date.today().isoformat()})
    ab.speichern(None, {"fa": "9000001", "menge": "300"})
    c = TestClient(create_app(cfg, repo, stamm))
    seite = c.get("/planung").text
    assert "fertig ca." in seite and "nach Termin fertig" in seite        # 300 Rest / 60 h = 5 h; dann 2 h Rüsten + 100 h
    ex = c.get("/planung?ansicht=extruder").text
    assert 'class="pl-balken laeuft"' in ex and "pl-balken verfehlt" in ex and "frei ab" in ex
    assert "fertig ca." in c.get("/planung/9000001").text


def test_messung_und_pruefung_aus_belegung_vorbelegt(cfg, repo, stamm, repos):
    bel, plan, _ = repos
    bel.speichern("EX1", {"fa": "8964366", "teilenummer": "T-FRR"})
    c = TestClient(create_app(cfg, repo, stamm))
    form = c.get("/anlage/EX1").text
    assert 'value="T-FRR"' in form and 'value="8964366"' in form
    assert "/static/auswahl.js" in form                                    # eigene Auswahlliste statt datalist


def test_schicht_jetzt_zu_tun(cfg, repo, stamm, repos):
    from ramex.proben import probe_anlegen
    bel, plan, _ = repos
    stamm.speichere_anlage("EX1", name="Extruder 1", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], pos_x=10, pos_y=10)
    pid = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-FRR", material="EPDM70", verfahren="RAM-Ex",
                        charge="C1", drucken=False).pid
    plan.speichern("9000009", {"anlage": "EX1", "druck_offen": True, "termin": dt.date.today().isoformat()})
    c = TestClient(create_app(cfg, repo, stamm))
    assert c.get("/schicht", follow_redirects=False).status_code == 303
    seite = c.get(f"/halle/{stamm.anlage('EX1').bereich_id}/schicht").text
    assert "Jetzt zu tun" in seite and f"Laborprüfung offen" in seite and pid in seite
    assert "FA 9000009 muss noch gedruckt werden" in seite and "Messplan der nächsten 8 Stunden" in seite
