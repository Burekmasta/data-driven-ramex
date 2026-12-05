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
    assert 'class="m-bstatus bs-steht"' in plan
    assert "Prio: bitte eine Zahl" in c.post("/belegung/EX1", data={"prio": "x"}).text
    assert c.get("/belegung/GIBTSNICHT").status_code == 404
