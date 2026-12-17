import pytest
from fastapi.testclient import TestClient

from ramex.lager import LagerFehler, LagerRepo
from ramex.proben import probe_anlegen
from ramex.web import create_app


@pytest.fixture
def lager(repo):
    lg = LagerRepo(repo.rx_engine)
    lg.init_tabellen()
    return lg


@pytest.fixture
def lid(lager):
    return lager.speichere_lager(None, name="Stangenlager", reihen=3, faecher=4, stangenlaenge=2,
                                 reihen_anlagen={1: "EX1"})


def _probe(cfg, repo, stamm, charge="C1"):
    return probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-FRR", material="EPDM70", verfahren="RAM-Ex",
                         charge=charge, auftrag="4711", drucken=False).pid


def test_einlagern_verknuepft_probe_und_zeigt_pruefstatus(cfg, repo, stamm, lager, lid):
    pid = _probe(cfg, repo, stamm)
    b = lager.einlagern(lid, reihe=1, spalte=2, anlage="EX1", teilenummer="T-FRR", charge="C1", meter="8")
    f = lager.faecher(lid)[(1, 2)]
    assert (f.stueck, f.meter, f.status) == (4, 8.0, "ausstehend") and f.buchungen[0].probeid == pid
    with repo.rx_transaktion() as c:                                 # Prüfung n.i.O.
        repo.setze_pruefauftrag(c, pid, "Flachzug", "nio", "17469", "Nest 2: Zugfestigkeit 5 < 10")
    f = lager.faecher(lid)[(1, 2)]
    assert f.status == "nio" and "Zugfestigkeit" in f.buchungen[0].pruef_text
    pid2 = _probe(cfg, repo, stamm, charge="C2")
    lager.einlagern(lid, reihe=1, spalte=3, anlage="EX1", teilenummer="T-FRR", charge="C2", stueck=5)
    auftraege = [a["PRUEFMETHODE"] for a in repo.pruefauftraege(pid2)]
    with repo.rx_transaktion() as c:                                 # erst eine Prüfung i.O. -> noch ausstehend
        repo.setze_pruefauftrag(c, pid2, auftraege[0], "io", "17469", "")
    assert lager.faecher(lid)[(1, 3)].status == ("io" if len(auftraege) == 1 else "ausstehend")
    with repo.rx_transaktion() as c:                                 # alle Prüfungen i.O.
        for m in auftraege:
            repo.setze_pruefauftrag(c, pid2, m, "io", "17469", "")
    assert lager.faecher(lid)[(1, 3)].status == "io"
    lager.einlagern(lid, reihe=2, spalte=1, teilenummer="T-X", charge="ohne", stueck=1)
    assert lager.faecher(lid)[(2, 1)].status == "ohne" and lager.faecher(lid)[(3, 4)].status == "leer"
    assert lager.buchung(b).probeid == pid


def test_falsche_eingaben(lager, lid):
    with pytest.raises(LagerFehler, match="Teilenummer"):
        lager.einlagern(lid, reihe=1, spalte=1, teilenummer="", stueck=1)
    with pytest.raises(LagerFehler, match="Fach gibt es nicht"):
        lager.einlagern(lid, reihe=9, spalte=1, teilenummer="T", stueck=1)
    with pytest.raises(LagerFehler, match="Stück oder Meter"):
        lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T")
    with pytest.raises(LagerFehler, match="bereits|gibt es schon"):
        lager.speichere_lager(None, name="Stangenlager", reihen=1, faecher=1)


def test_umlagern_teilweise_entnehmen_ausschuss_quote(lager, lid):
    b = lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T", stueck=10)
    lager.umlagern(b, reihe=None, spalte=None, stueck=4)               # 4 Stück auf den Wagen
    k = lager.kennzahlen(lid)
    assert lager.faecher(lid)[(1, 1)].stueck == 6 and sum(x.stueck for x in k["wagen"]) == 4
    with pytest.raises(LagerFehler, match="Ausschussgrund"):
        lager.abgang(b, art="ausschuss")
    assert lager.abgang(b, art="ausschuss", grund="Oberfläche / Optik", stueck=1) == 1
    rest = lager.faecher(lid)[(1, 1)].buchungen[0].id
    lager.abgang(rest, art="entnommen", grund="Versand")
    k = lager.kennzahlen(lid)
    assert k["stueck"] == 3 and k["ausschuss_m"] == 2.0 and k["gruende"] == [("Oberfläche / Optik", 2.0)]
    assert k["quote"] == pytest.approx(100.0)       # nur Ausschuss ist bewertet (keine Prüfung)
    with pytest.raises(LagerFehler, match="nur 3 Stück|nicht im Lager"):
        lager.abgang(b, art="entnommen", stueck=99)


def test_lager_verkleinern_nur_wenn_frei(lager, lid):
    lager.einlagern(lid, reihe=3, spalte=4, teilenummer="T", stueck=1)
    with pytest.raises(LagerFehler, match="noch belegt"):
        lager.speichere_lager(lid, name="Stangenlager", reihen=2, faecher=4)
    lager.speichere_lager(lid, name="Stangenlager", reihen=4, faecher=6, versatz=False)
    assert len(lager.faecher(lid)) == 24


def test_zaehlung_kamera(lager, lid):
    lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T", stueck=3)
    lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T", stueck=2)
    assert "5 -> 4" in lager.zaehlung(lid, 1, 1, 4)
    assert lager.faecher(lid)[(1, 1)].stueck == 4
    assert lager.zaehlung(lid, 1, 1, 0) and lager.faecher(lid)[(1, 1)].status == "leer"
    with pytest.raises(LagerFehler, match="leer"):
        lager.zaehlung(lid, 2, 2, 3)


def test_lager_im_browser_und_api(cfg, repo, stamm, lager, lid):
    pid = _probe(cfg, repo, stamm)
    c = TestClient(create_app(cfg, repo, stamm))
    assert c.get("/lager", follow_redirects=False).headers["location"] == f"/lager/{lid}"
    seite = c.get(f"/lager/{lid}?fach=1-1").text
    assert 'class="wabe mit-text"' in seite and "Fach 1-1" in seite and 'value="T-FRR"' in seite   # vorbelegt
    r = c.post(f"/lager/{lid}/einlagern", data={"fach": "1-1", "anlage": "EX1", "teilenummer": "T-FRR",
                                                 "charge": "C1", "meter": "8"}, follow_redirects=False)
    assert r.status_code == 303 and pid in r.headers["location"]
    assert "Prüfung ausstehend" in c.get(f"/lager/{lid}?fach=1-1").text
    r = c.post(f"/lager/{lid}/einlagern", data={"fach": "1-1", "teilenummer": "", "stueck": "1"})
    assert "Teilenummer fehlt" in r.text
    bid = lager.faecher(lid)[(1, 1)].buchungen[0].id
    r = c.post(f"/lager/{lid}/buchung/{bid}", data={"aktion": "ausschuss", "grund_aus": "Beschädigt", "stueck": "1",
                                                   "fach": "1-1"}, follow_redirects=False)
    assert r.status_code == 303 and lager.faecher(lid)[(1, 1)].stueck == 3
    api = c.get(f"/api/lager/{lid}").json()
    f11 = next(f for f in api if (f["reihe"], f["spalte"]) == (1, 1))
    assert f11["status"] == "ausstehend" and f11["farbe"] == "#0000FF" and f11["stueck"] == 3
    assert c.post(f"/api/lager/{lid}/zaehlung", json={"reihe": 1, "spalte": 1, "stueck": 2}).status_code == 200
    assert c.post(f"/api/lager/{lid}/zaehlung", json={"reihe": 3, "spalte": 3, "stueck": 2}).status_code == 422
    assert c.get("/lager/einrichten", follow_redirects=False).status_code in (200, 303)


def test_probe_aus_transfer_und_spaeter_angelegt(repo, lager, lid):
    """Zwick-Transfer legt Proben ohne Extruder an (auch alte VBA-PIDs); Probe kann auch nach dem Einlagern kommen."""
    b = lager.einlagern(lid, reihe=1, spalte=1, anlage="EX1", teilenummer="T-FRR", charge="C9", stueck=4)
    assert lager.buchung(b).probeid == "" and lager.faecher(lid)[(1, 1)].status == "ohne"
    with repo.rx_transaktion() as c:                     # wie TransferService: ohne ANLAGE
        repo.lege_probe_an(c, "P0999001", "transfer", TEILENUMMER="T-FRR", CHARGE="C9", STATUS="in_pruefung")
        repo.setze_pruefauftrag(c, "P0999001", "Flachzug", "nio", "17469", "Nest 1: Zugfestigkeit 5 < 10")
    f = lager.faecher(lid)[(1, 1)]
    assert f.status == "nio" and f.buchungen[0].probeid == "P0999001"          # nachträglich zugeordnet
    b2 = lager.einlagern(lid, reihe=1, spalte=2, anlage="EX1", teilenummer="T-FRR", charge="C9", stueck=2)
    assert lager.buchung(b2).probeid == "P0999001"                             # sofort gefunden


def test_mehrere_faecher_abliefern(cfg, repo, stamm, lager, lid):
    from ramex.ablieferung import AblieferungRepo
    from ramex.planung import PlanungRepo
    ab, plan = AblieferungRepo(repo.rx_engine), PlanungRepo(repo.rx_engine)
    ab.init_tabellen(), plan.init_tabellen()
    plan.speichern("4711", {"teilenummer": "T-FRR", "anlage": "EX1", "menge": "16"})
    pid = _probe(cfg, repo, stamm, charge="C1")
    with repo.rx_transaktion() as c:                                  # alles i.O.
        for a in repo.pruefauftraege(pid):
            repo.setze_pruefauftrag(c, pid, a["PRUEFMETHODE"], "io", "17469", "")
    for s in (1, 2):
        lager.einlagern(lid, reihe=1, spalte=s, anlage="EX1", teilenummer="T-FRR", charge="C1", auftrag="4711", stueck=4)
    lager.einlagern(lid, reihe=None, spalte=None, anlage="EX1", teilenummer="T-X", charge="ohne", stueck=1)  # Wagen, ohne Probe
    c = TestClient(create_app(cfg, repo, stamm))
    seite = c.get(f"/lager/{lid}").text
    assert 'data-fach="1-1"' in seite and 'id="auswahl-start">Abliefern<' in seite and "/einrichten" not in seite
    r = c.post(f"/lager/{lid}/abliefern", data={"faecher": "1-1,1-2", "abschliessen": "1"}, follow_redirects=False)
    assert r.status_code == 303 and "Abgeliefert" in r.headers["location"]            # alles frei -> sofort
    assert lager.faecher(lid)[(1, 1)].status == "leer" and lager.faecher(lid)[(1, 2)].status == "leer"
    a = ab.liste()[0]
    assert (a["FA"], a["MENGE"], a["TEILLIEFERUNG"]) == ("4711", 16.0, False) and "aus Lager: 1-1, 1-2" in a["BEMERKUNG"]
    assert plan.auftrag("4711").erledigt_am is not None                               # FA abgeschlossen
    r = c.post(f"/lager/{lid}/abliefern", data={"faecher": "wagen"})                   # ohne Freigabe -> Rückfrage
    assert "Wirklich abliefern?" in r.text and "Trotzdem alles abliefern" in r.text
    assert "Nur freigegebene" not in r.text                                         # nur der Wagen gewählt
    assert sum(b.stueck for b in lager.kennzahlen(lid)["wagen"]) == 1                 # noch nichts gebucht
    r = c.post(f"/lager/{lid}/abliefern", data={"faecher": "wagen", "bestaetigt": "1"}, follow_redirects=False)
    assert r.status_code == 303 and lager.kennzahlen(lid)["wagen"] == []
    neu = ab.liste(suche="T-X")[0]
    assert "OHNE FREIGABE" in neu["BEMERKUNG"] and neu["TEILLIEFERUNG"] is True
    assert "Bitte Fächer" in c.post(f"/lager/{lid}/abliefern", data={"faecher": "3-3"}).text


def test_stangenlaenge_je_teil(stamm, lager, lid):
    from ramex.stammdaten import stangenlaenge
    assert stangenlaenge({"WERKZEUG": "8,3x18,5x3000"}) == (3.0, "Werkzeugmaß")
    assert stangenlaenge({"WERKZEUG": "19,4x1580"}) == (1.58, "Werkzeugmaß")
    assert stangenlaenge({"WERKZEUG": "15x3000", "STANGENLAENGE_M": 2.5}) == (2.5, "Stammdaten")
    assert stangenlaenge({"WERKZEUG": "31,7"}) == (None, "") and stangenlaenge(None) == (None, "")
    stamm.speichere_teil("T-3M", werkzeug="4x15x3000", neu=True)
    stamm.speichere_teil("T-FEST", werkzeug="4x15x3000", stangenlaenge="1,5", neu=True)
    a = lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T-3M", meter="12")          # 12 m / 3 m = 4 Stück
    b = lager.einlagern(lid, reihe=1, spalte=2, teilenummer="T-FEST", stueck=4)           # eingetragen schlägt Werkzeug
    c = lager.einlagern(lid, reihe=1, spalte=3, teilenummer="T-OHNE", stueck=4)           # unbekannt: Standard Lager 2 m
    d = lager.einlagern(lid, reihe=1, spalte=4, teilenummer="T-3M", stueck=2, laenge_m="2,75")  # von Hand
    assert [(lager.buchung(x).stueck, lager.buchung(x).laenge_m) for x in (a, b, c, d)] == \
        [(4, 3.0), (4, 1.5), (4, 2.0), (2, 2.75)]
    assert lager.faecher(lid)[(1, 1)].meter == 12


def test_ring_faecher_je_schicht(cfg, repo, stamm, lager):
    import datetime as dt
    from ramex.lager import regale_anlegen, schicht_von
    assert [schicht_von(dt.datetime(2026, 12, 16, h)) for h in (5, 6, 13, 14, 21, 22, 0)] == \
        ["N", "F", "F", "S", "S", "N", "N"]
    assert regale_anlegen(lager) == ["Regal 1", "Regal 2", "Regal 3", "Musterregal"]
    assert regale_anlegen(lager) == []                                   # zweimal: nichts doppelt
    ids = {x["NAME"]: x["ID"] for x in lager.lager_liste()}
    r1 = lager.lager(ids["Regal 1"])
    assert (r1["REIHEN"], r1["FAECHER"]) == (10, 12)
    assert sorted(r for r, x in r1["reihen"].items() if x["SCHICHTEN"]) == [1, 2, 3, 4, 5, 6]
    assert lager.lager(ids["Musterregal"])["SPALTEN_NAMEN"] == "Mo,Di,Mi,Do,Fr,Sa"
    lid = ids["Regal 1"]
    tag = dt.datetime(2026, 12, 15)
    lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T1", stueck=3, zeit=tag.replace(hour=9))      # Früh
    lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T1", stueck=2, zeit=tag.replace(hour=23))     # Nacht
    lager.einlagern(lid, reihe=1, spalte=1, teilenummer="T1", stueck=4, schicht="S", zeit=tag.replace(hour=9))
    b = lager.einlagern(lid, reihe=7, spalte=1, teilenummer="T1", stueck=5, zeit=tag.replace(hour=9))  # ohne Ring
    assert lager.buchung(b).schicht == ""
    f = lager.faecher(lid)[(1, 1)]
    assert f.schichten and {k: v["stueck"] for k, v in f.je_schicht.items()} == {"F": 3, "S": 4, "N": 2}
    assert not lager.faecher(lid)[(7, 1)].schichten
    lager.umlagern(b, reihe=2, spalte=3)                                 # in Ring-Fach: Schicht aus Einlagerzeit
    assert lager.buchung(b).schicht == "F"
    lager.umlagern(b, reihe=2, spalte=3, schicht="N")
    assert lager.buchung(b).schicht == "N"
    assert lager.kennzahlen(lid)["je_schicht"]["N"]["stueck"] == 7
    with pytest.raises(LagerFehler):
        lager.einlagern(lid, reihe=1, spalte=2, teilenummer="T1", stueck=1, schicht="X")
    c = TestClient(create_app(cfg, repo, stamm))
    html = c.get(f"/lager/{lid}?fach=1-1").text
    assert "w-drittel" in html and "Früh 3 Stk" in html and 'name="schicht"' in html and "Stk Früh · Spät · Nacht" in html
    assert ">Mo<" in c.get(f"/lager/{ids['Musterregal']}").text
    api = {(x["reihe"], x["spalte"]): x for x in c.get(f"/api/lager/{lid}").json()}
    assert api[(1, 1)]["schichten"]["Spät"]["stueck"] == 4 and api[(7, 1)]["schichten"] is None


def test_alte_datenbank_ohne_schichtspalten(repo):
    import sqlalchemy as sa
    from ramex.lager import RX_LAGER_BUCHUNG, LagerRepo
    lr = LagerRepo(repo.rx_engine)
    lr.init_tabellen()
    with repo.rx_engine.begin() as c:                                    # Stand vor dem Update simulieren
        c.execute(sa.text("ALTER TABLE RX_LagerBuchung DROP COLUMN SCHICHT"))
    alt = LagerRepo(repo.rx_engine)
    lid = alt.speichere_lager(None, name="Alt", reihen=2, faecher=2, reihen_schichten={1})
    alt.einlagern(lid, reihe=1, spalte=1, teilenummer="T1", stueck=2)
    assert alt.faecher(lid)[(1, 1)].stueck == 2 and not alt.mit_schichten
    alt.init_tabellen()                                                  # ergänzt die Spalte wieder
    assert "SCHICHT" in {c["name"] for c in sa.inspect(repo.rx_engine).get_columns(RX_LAGER_BUCHUNG.name)}


def test_regale_anlegen_nach_anmeldung(cfg, repo, stamm):
    """Knopf „Regale anlegen“ ohne Anmeldung -> Anmelden -> zurück auf /lager/vorlage (GET) ohne Fehler."""
    cfg.admin_passwort = "geheim"
    c = TestClient(create_app(cfg, repo, stamm))
    r = c.post("/lager/vorlage", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/anmelden?weiter=%2Flager%2Fvorlage"
    r = c.post("/anmelden", data={"passwort": "geheim", "weiter": "/lager/vorlage"})
    assert r.status_code == 200 and "Angemeldet. Jetzt" in r.text and 'action="/lager/vorlage"' in r.text
    r = c.post("/lager/vorlage")
    assert r.status_code == 200 and "Angelegt: " in r.text


def test_buehne_regal_im_fokus_nachbarn_links_und_rechts(cfg, repo, stamm, lager, lid):
    """Lagerseite: gewähltes Regal groß in der Mitte, die übrigen reihum klein links und rechts zum Umschalten."""
    b = lager.speichere_lager(None, name="Regal B", reihen=2, faecher=3)
    c_id = lager.speichere_lager(None, name="Regal C", reihen=2, faecher=3)
    lager.einlagern(b, reihe=1, spalte=1, teilenummer="T1", stueck=3)
    c = TestClient(create_app(cfg, repo, stamm))
    html = c.get(f"/lager/{lid}").text
    links = html.split('class="buehne-seite links"')[1].split('class="wabe-rahmen"')[0]
    rechts = html.split('class="buehne-seite rechts"')[1]
    assert "neben-regal" not in links                                     # erstes Regal: links nichts, kein Kreis
    assert f'data-lager="{b}" data-seite="rechts"' in rechts and "3 Stk" in rechts
    assert f'class="neben-regal n-2" data-lager="{c_id}"' in rechts         # alle sichtbar, weiter weg kleiner
    html_c = c.get(f"/lager/{c_id}").text                                  # letztes Regal: rechts nichts
    assert "neben-regal" not in html_c.split('class="buehne-seite rechts"')[1].split("</div>")[0]
    assert f'data-lager="{b}" data-seite="links"' in html_c and f'data-lager="{lid}" data-seite="links"' in html_c
    assert c.get("/lager", follow_redirects=False).headers["location"] == f"/lager/{b}"   # Start: zweites Regal
    assert html.count('class="neben-regal') == 2 and f'id="lager-inhalt" data-lager="{lid}"' in html
    assert f"view-transition-name: regal-{lid}" in html and 'class="m-fach s-' in html
    html = c.get(f"/lager/{b}").text                                    # B in der Mitte: Stangenlager links, C rechts
    assert f'data-lager="{lid}" data-seite="links"' in html and f'data-lager="{c_id}" data-seite="rechts"' in html
