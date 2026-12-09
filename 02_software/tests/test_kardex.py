import pytest
import sqlalchemy as sa
from fastapi.testclient import TestClient

from ramex.kardex import KardexRepo, _haelften
from ramex.rohre import AKTIV, LAGER_RAMEX, NEU, RX_ROHRSATZ, STRAHLEN, RohrFehler, RohrRepo
from ramex.web import create_app


@pytest.fixture
def rohre(repo) -> RohrRepo:
    r = RohrRepo(repo.engine)
    r.init_tabellen()
    return r


@pytest.fixture
def kardex(rohre) -> KardexRepo:
    return KardexRepo(rohre)


def _typ(rohre, sid):
    return rohre.satz(sid)["TYP_ID"]


def test_einlagern_entnehmen_umlagern(rohre, kardex):
    ids = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=3)
    t119 = kardex.speichere_tablar(None, nummer="119", geraet="G8", faecher=8, typ_id=_typ(rohre, ids[0]))
    t120 = kardex.speichere_tablar(None, nummer="120", faecher=4)

    assert "S3" in kardex.einlagern(ids[0], t119, "S3")
    s = rohre.satz(ids[0])
    assert (s["TABLAR_ID"], s["FACH"], s["ORT"]) == (t119, 3, "Kardex Tablar 119 · S3")
    with pytest.raises(RohrFehler, match="schon belegt"):
        kardex.einlagern(ids[1], t119, 3)
    with pytest.raises(RohrFehler, match="nur die Fächer"):
        kardex.einlagern(ids[1], t119, 9)
    kardex.einlagern(ids[1], t119, None)                      # ohne Fach: erstes freies
    assert rohre.satz(ids[1])["FACH"] == 1

    t = kardex.tablar(t119)
    assert (t["belegt"], t["frei"], t["typ_text"]) == (2, 6, "15x28x1160 · 10x")
    assert [f["satz"]["ID"] if f["satz"] else None for f in t["faecher"]][:3] == [ids[1], None, ids[0]]
    assert t["haelften"] == [[4, 3, 2, 1], [8, 7, 6, 5]]   # S1 vorne links, S5 vorne rechts

    kardex.umlagern(ids[0], t120, 2)
    assert rohre.satz(ids[0])["ORT"] == "Kardex Tablar 120 · S2"
    assert kardex.tablar(t119)["belegt"] == 1

    kardex.entnehmen(ids[0])
    s = rohre.satz(ids[0])
    assert (s["ORT"], s["TABLAR_ID"], s["FACH"]) == (LAGER_RAMEX, None, None)
    arten = [e["ART"] for e in rohre.ereignisse(ids[0])]
    assert arten[:3] == ["entnommen", "umgelagert", "eingelagert"]


def test_einbauen_macht_fach_frei_und_strahlen_beim_einlagern(rohre, kardex):
    sid = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=1)[0]
    tid = kardex.speichere_tablar(None, nummer="119", typ_id=_typ(rohre, sid))
    kardex.einlagern(sid, tid, 5)
    rohre.aktion(sid, "strahlen_einbauen", anlage="EX1")
    s = rohre.satz(sid)
    assert (s["ZUSTAND"], s["TABLAR_ID"], s["FACH"]) == (AKTIV, None, None)
    with pytest.raises(RohrFehler, match="eingebaut"):
        kardex.einlagern(sid, tid, 5)
    rohre.aktion(sid, "ausbauen", meter=500)
    assert rohre.satz(sid)["ZUSTAND"] == STRAHLEN
    # liegt an der Ramex -> Vorschlag; beim Einlagern wird gestrahlt gebucht
    vorschlag = kardex.zum_einlagern()[0]["vorschlag"]
    assert vorschlag == {"tablar_id": tid, "nummer": "119", "fach": 1}
    kardex.einlagern(sid, tid, vorschlag["fach"])
    s = rohre.satz(sid)
    assert (s["SANDSTRAHLUNGEN"], s["METER_ZYKLUS"], s["FACH"]) == (2, 0, 1)


def test_aus_bestand_und_fach_bestaetigen(rohre, kardex):
    ids = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=2)
    with rohre.engine.begin() as c:   # Altdaten: nur „Kardex Tablar 119“ ohne Fach
        c.execute(RX_ROHRSATZ.update().where(RX_ROHRSATZ.c.ID.in_(ids)).values(ORT="Kardex Tablar 119"))
    b = kardex.aus_bestand_anlegen()
    assert b == {"tablare": 1, "zugeordnet": 2}
    t = kardex.tablare()[0]
    assert t["NUMMER"] == "119" and t["belegt"] == 0 and len(t["ohne_fach"]) == 2 and t["TYP_ID"]
    kardex.umlagern(ids[0], t["ID"], 4)                          # „liegt hier“ = Fach bestätigen
    t = kardex.tablar(t["ID"])
    assert t["faecher"][3]["satz"]["ID"] == ids[0] and len(t["ohne_fach"]) == 1
    assert kardex.aus_bestand_anlegen() == {"tablare": 0, "zugeordnet": 0}   # zweimal ausführen schadet nicht


def test_tablar_pflege(rohre, kardex):
    sid = rohre.anlegen(masse="8x22x1160", groesse="12x", anzahl=1)[0]
    tid = kardex.speichere_tablar(None, nummer="114", faecher=8)
    kardex.einlagern(sid, tid, 7)
    with pytest.raises(RohrFehler, match="S7 ist belegt"):
        kardex.speichere_tablar(tid, nummer="114", faecher=6)
    with pytest.raises(RohrFehler, match="gibt es schon"):
        kardex.speichere_tablar(None, nummer="114")
    kardex.speichere_tablar(tid, nummer="114a", faecher=8)      # Umbenennen zieht den Ort mit
    assert rohre.satz(sid)["ORT"] == "Kardex Tablar 114a · S7"
    assert _haelften(3) == [[3, 2, 1]] and _haelften(6) == [[3, 2, 1], [6, 5, 4]]


def test_altes_tablar_ohne_stammdatum_bleibt_text(rohre):
    sid = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=1)[0]
    rohre.aktion(sid, "einlagern")                                # Standard-Tablar 119, nicht angelegt
    assert rohre.satz(sid)["ORT"] == "Kardex Tablar 119"
    with pytest.raises(RohrFehler, match="nicht angelegt"):
        rohre.aktion(sid, "einlagern", tablar="200", fach=1)


@pytest.mark.skipif(bool(__import__("os").environ.get("RAMEX_TEST_MSSQL")),
                    reason="baut eine alte SQLite-Tabelle nach")
def test_spalten_werden_bei_alter_tabelle_ergaenzt(repo):
    with repo.engine.begin() as c:
        c.execute(sa.text("DROP TABLE RX_RohrEreignis"))
        c.execute(sa.text("DROP TABLE RX_Rohrsatz"))
        c.execute(sa.text("CREATE TABLE RX_Rohrsatz (ID INTEGER PRIMARY KEY, BEZEICHNUNG VARCHAR(60))"))
    RohrRepo(repo.engine).init_tabellen()
    spalten = {s["name"] for s in sa.inspect(repo.engine).get_columns("RX_Rohrsatz")}
    assert {"TABLAR_ID", "FACH"} <= spalten


def test_browser(cfg, repo, stamm, rohre, kardex):
    cfg.admin_passwort = "geheim"
    ids = rohre.anlegen(masse="15x28x1160", groesse="10x", anzahl=2)
    c = TestClient(create_app(cfg, repo, stamm, rohre=rohre))
    assert "Noch keine Tablare" in c.get("/rohre/kardex").text
    assert c.post("/rohre/kardex/speichern", data={"nummer": "119"}, follow_redirects=False).status_code == 303
    r = c.post("/rohre/kardex/speichern", auth=("x", "geheim"),
               data={"nummer": "119", "geraet": "G8", "faecher": "8", "typ_id": str(_typ(rohre, ids[0]))})
    tid = kardex.tablare()[0]["ID"]
    assert r.status_code == 200 and "Tablar gespeichert" in r.text

    ueb = c.get("/rohre/kardex").text
    assert "T 119" in ueb and "Einlagern → T 119 · S1" in ueb and ueb.count('class="kx-mini-f frei"') == 8
    r = c.post("/rohre/kardex/einlagern", data={"satz_id": ids[0], "tablar_id": tid, "fach": 1})
    assert "S1" in r.text and "markiert" in r.text

    seite = c.get(f"/rohre/kardex/{tid}").text
    assert seite.count('class="kx-dialog"') == 8 and "Entnehmen" in seite and "15x28x1160 S1–4" in seite
    r = c.post(f"/rohre/kardex/{tid}/fach/2", data={"was": "einlagern", "satz_id": ids[1]})
    assert rohre.satz(ids[1])["FACH"] == 2
    r = c.post(f"/rohre/kardex/{tid}/fach/2", data={"was": "einlagern", "satz_id": ids[0]})
    assert "schon belegt" in r.text                               # Fehler landet als Meldung auf der Seite
    c.post(f"/rohre/kardex/{tid}/fach/1", data={"was": "umlagern", "satz_id": ids[0], "ziel": f"{tid}:8"})
    assert rohre.satz(ids[0])["FACH"] == 8
    r = c.post(f"/rohre/kardex/{tid}/fach/8", data={"was": "einbauen", "satz_id": ids[0], "anlage": "EX1"})
    assert "gesandstrahlt" in r.text and rohre.satz(ids[0])["FACH"] == 8     # neu: erst strahlen
    c.post(f"/rohre/kardex/{tid}/fach/8", data={"was": "strahlen_einbauen", "satz_id": ids[0], "anlage": "EX1"})
    assert rohre.satz(ids[0])["ANLAGE"] == "EX1" and kardex.tablar(tid)["belegt"] == 1
    c.post(f"/rohre/kardex/{tid}/fach/2", data={"was": "entnehmen", "satz_id": ids[1]})
    assert rohre.satz(ids[1])["ORT"] == LAGER_RAMEX and rohre.satz(ids[1])["ZUSTAND"] == NEU
    assert 'href="/rohre/kardex"' in c.get("/rohre").text
