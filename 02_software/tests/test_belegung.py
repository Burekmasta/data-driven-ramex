import openpyxl
import pytest
from fastapi.testclient import TestClient

from ramex.belegung import BelegungFehler, BelegungRepo, importiere_planung, lese_planung, status_art
from ramex.web import create_app

BESCHRIFTUNG = ["Hierachie ", "Mögliches Werkzeug", "Status der Maschine ", "aktueller FA", "Teilenummer", "Rohstoff",
                "Rohre", "Werkzeugmaße", "Neue Rohre", "Infozeile Status Auftrag", "Folge FA laut System ",
                "FA manuelle Absprache", "Prio Dispo"]


def planung(pfad, bloecke):
    """Nachbau des Blatts Extruderbelegung: Block = Zeile mit 'Extruder N/Nr', darunter 13 Werte je Spalte."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extruderbelegung"
    ws["A1"] = "RAM-Extruderbelegung"
    ws["B5"] = "Extruderbezeichnung"
    for i, t in enumerate(BESCHRIFTUNG, start=6):
        ws.cell(i, 2, t)
    for zeile, spalten in bloecke:
        for spalte, (name, werte) in spalten.items():
            ws.cell(zeile, spalte, name)
            for k, w in enumerate(werte, start=1):
                ws.cell(zeile + k, spalte, w)
    ws["M6"] = "Läuft"                      # Legende rechts – darf nicht stören
    wb.create_sheet("Prio-Liste")
    wb.save(pfad)
    return pfad


@pytest.fixture
def bel(repo):
    b = BelegungRepo(repo.rx_engine)
    b.init_tabellen()
    return b


def test_status_art():
    assert [status_art(s) for s in ("Läuft", "Anlauf neue Chg", "Neue Einstellungen", "Materialprüfung",
                                    "Prüfung n.i.O.", "Werkzeugwechsel", "Fehlender Rohstoff", "")] == \
        ["laeuft", "anlauf", "anlauf", "pruefung", "nio", "steht", "steht", ""]


def test_speichern_mit_verlauf(bel):
    assert bel.speichern("EX1", {"status": "Läuft", "fa": "8964366", "teilenummer": " 70064858 ", "prio": "2"},
                         benutzer="MR")
    assert not bel.speichern("EX1", {"status": "Läuft"})                 # keine Änderung -> kein Verlauf
    bel.speichern("EX1", {"status": "Werkzeugwechsel"})
    b = bel.fuer("EX1")
    assert (b.status, b.fa, b.teilenummer, b.prio, b.art) == ("Werkzeugwechsel", "8964366", "70064858", 2, "steht")
    assert [v["STATUS"] for v in bel.verlauf("EX1")] == ["Werkzeugwechsel", "Läuft"]
    assert bel.fuer("EX9").leer
    with pytest.raises(BelegungFehler, match="Prio"):
        bel.speichern("EX1", {"prio": "hoch"})


def test_import_aus_planung(tmp_path, stamm, bel):
    stamm.speichere_anlage("EX13", name="RAM-Extruder 13", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], maschinennr="18762", neu=True)
    datei = planung(tmp_path / "RAM Planung.xlsx", [
        (5, {4: ("Extruder 13/18762", [18013, "1/4/6/10/12-Fach", "Steht", None, None, "In Infozeile 2 angeben",
                                       None, None, None, None, "nach Absprache", None, 3]),
             8: ("Extruder 1/17469", [18001, "1/4/6/10/12-Fach", "Läuft", 8964366, 70064858, "HS22116 neu",
                                      "10-Fach lang", "4x15x3000", "Neue Rohre 26.11", "Update Temperatur", 8959742,
                                      None, 2])}),
        (20, {4: ("Extruder 99/12345", [18099, None, "Läuft"] + [None] * 10)}),
    ])
    zeilen = lese_planung(datei)
    assert [(z.nummer, z.maschinennr) for z in zeilen] == [(13, "18762"), (1, "17469"), (99, "12345")]
    assert zeilen[1].werte["fa"] == "8964366" and zeilen[0].werte["rohstoff"] == ""     # Platzhalter -> leer
    erg = importiere_planung(datei, stamm, bel, benutzer="test")
    assert erg == {"uebernommen": ["EX13", "EX1"], "unbekannt": ["Extruder 99/12345"]}
    b = bel.fuer("EX1")
    assert (b.status, b.fa, b.teilenummer, b.rohre, b.folge_fa, b.prio) == \
        ("Läuft", "8964366", "70064858", "10-Fach lang", "8959742", 2)
    assert (stamm.anlage("EX1").arbeitsplatz, stamm.anlage("EX13").werkzeuge) == ("18001", "1/4/6/10/12-Fach")
    assert bel.fuer("EX13").folge_fa == "nach Absprache" and bel.verlauf("EX1")[0]["QUELLE"] == "import"


def test_umbenennen_zieht_belegung_mit(stamm, bel):
    bel.speichern("EX1", {"status": "Läuft"})
    stamm.umbenennen("EX1", "EX1A")
    assert bel.fuer("EX1A").status == "Läuft" and bel.verlauf("EX1A")


def test_belegung_im_browser(cfg, repo, stamm, bel):
    stamm.speichere_anlage("EX1", name="Extruder 1", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], pos_x=10, pos_y=10)
    c = TestClient(create_app(cfg, repo, stamm))
    assert "Extruderbelegung" in c.get("/belegung").text
    form = c.get("/belegung/EX1").text
    assert "Werkzeugwechsel" in form and "Status der Maschine" in form
    r = c.post("/belegung/EX1", data={"status": "Werkzeugwechsel", "fa": "8964366", "teilenummer": "70064858",
                                      "prio": "1", "zurueck": "/belegung"}, follow_redirects=False)
    assert r.status_code == 303 and "beleg_ok" in r.headers["location"]
    assert "Werkzeugwechsel" in c.get("/belegung").text
    plan = c.get(f"/halle/{stamm.anlage('EX1').bereich_id}").text
    assert '<span class="m-btext">Werkzeugwechsel</span>' in plan          # ohne Prozessdaten: Status im Kopf
    assert "Prio: bitte eine Zahl" in c.post("/belegung/EX1", data={"prio": "x"}).text
    assert c.get("/belegung/GIBTSNICHT").status_code == 404


def zuordnung(pfad):
    """Nachbau des Blatts Extruderzuordnung: Überschriften (Insel, Kunde) und Teilezeilen."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extruderzuordnung"
    for z in [(None, "Rohstoff", "Extruder", "Werkzeug", "Anzahl Rohre"), ("Insel 4",), (), ("Faltenbalg",),
              (70045708, "807NX", "5, 6", "35,5x2000", "4-Fach lang"), (70036068, "807NX", 4, "19,4x1580", "6-Fach  kurz"),
              ("Siemens",), (70036093, "TF4303", 1.13, "9x18x2000", "1 - Fach"), (70050497, "HS17019EM", None, "9x21,5", None)]:
        ws.append(list(z))
    wb.save(pfad)
    return pfad


def test_teile_aus_extruderzuordnung(tmp_path, stamm):
    from ramex.belegung import importiere_teile, lese_zuordnung
    datei = zuordnung(tmp_path / "RAM Planung.xlsx")
    z = lese_zuordnung(datei)
    assert [(t.teilenummer, t.extruder, t.rohre, t.gruppe, t.insel) for t in z] == [
        ("70045708", [5, 6], "4-Fach lang", "Faltenbalg", "Insel 4"), ("70036068", [4], "6-Fach kurz", "Faltenbalg", "Insel 4"),
        ("70036093", [1, 13], "1-Fach", "Siemens", "Insel 4"), ("70050497", [], "", "Siemens", "Insel 4")]
    stamm.speichere_teil("70036068", bezeichnung="Faltenbalg klein", material="ANDERS", pruef_intervall_h=8, neu=True)
    erg = importiere_teile(datei, stamm)
    assert (erg["neu"], erg["aktualisiert"]) == (3, 1) and erg["material_abweichend"] == ["70036068: ANDERS ≠ 807NX"]
    t = stamm.zeile(__import__("ramex.stammdaten", fromlist=["RX_TEIL"]).RX_TEIL, "70036068")
    assert (t["BEZEICHNUNG"], t["MATERIAL"], t["PRUEF_INTERVALL_H"], t["EXTRUDER"], t["ROHRE"], t["KUNDE"]) == \
        ("Faltenbalg klein", "ANDERS", 8, "EX4", "6-Fach kurz", "Faltenbalg")
    neu = {x["TEILENUMMER"]: x for x in stamm.teile()}
    assert neu["70045708"]["MATERIAL"] == "807NX" and neu["70045708"]["VERFAHREN"] == "RAM-Ex"
    assert neu["70036093"]["EXTRUDER"] == "EX1, EX13" and neu["70036093"]["BEREICH_ID"] == stamm.anlage("EX1").bereich_id
    importiere_teile(datei, stamm, material_ueberschreiben=True)
    assert {x["TEILENUMMER"]: x for x in stamm.teile()}["70036068"]["MATERIAL"] == "807NX"


def test_alte_db_ohne_neue_teilespalten(repo, stamm):
    stamm._fehlende_teil = {"KUNDE", "EXTRUDER", "WERKZEUG", "ROHRE"}
    stamm.speichere_teil("T-ALT", material="X", kunde="egal", neu=True)
    assert any(t["TEILENUMMER"] == "T-ALT" for t in stamm.teile())


def test_status_abschnitte(bel):
    import datetime as dt
    t0 = dt.datetime(2026, 12, 5, 0, 0)
    bel.speichern("EX1", {"status": "Läuft"}, zeit=t0)
    bel.speichern("EX1", {"fa": "123"}, zeit=t0 + dt.timedelta(hours=3))           # gleicher Status
    bel.speichern("EX1", {"status": "Werkzeugwechsel"}, zeit=t0 + dt.timedelta(hours=6))
    bel.speichern("EX1", {"status": "Anlauf neuer FA"}, zeit=t0 + dt.timedelta(hours=7))
    ab = bel.status_abschnitte(["EX1", "EX9"], t0 + dt.timedelta(hours=2), t0 + dt.timedelta(hours=8))
    assert [(a.status, a.von.hour, a.bis.hour) for a in ab["EX1"]] == [("Läuft", 2, 6), ("Werkzeugwechsel", 6, 7),
                                                                      ("Anlauf neuer FA", 7, 8)]
    assert ab["EX1"][0].beginn == t0 and ab["EX1"][1].betrieb.value == "steht" and "EX9" not in ab


def test_kachel_strahl_aus_belegung_ohne_prozessdaten(cfg, repo, stamm, bel):
    import datetime as dt
    stamm.speichere_anlage("EX1", name="Extruder 1", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], pos_x=10, pos_y=10)
    jetzt = dt.datetime.now()
    bel.speichern("EX1", {"status": "Läuft", "teilenummer": "70064858"}, zeit=jetzt - dt.timedelta(hours=6))
    bel.speichern("EX1", {"status": "Werkzeugwechsel"}, zeit=jetzt - dt.timedelta(hours=2))
    c = TestClient(create_app(cfg, repo, stamm))
    plan = c.get(f"/halle/{stamm.anlage('EX1').bereich_id}").text
    assert 'class="strahl"' in plan and "Strahl: Status der Belegung" in plan
    assert ">Werkzeugwechsel</span>" in plan and "2 h" in plan and "67 %" in plan
    assert "<b>0</b> laufen · <b>1</b> stehen" in plan
