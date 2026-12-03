from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from ramex.proben import labels_drucken, probe_anlegen
from ramex.stammdaten import StammdatenFehler, StammdatenRepo
from ramex.web import create_app

BEISPIEL = Path(__file__).resolve().parents[1] / "stammdaten.example.toml"


@pytest.fixture
def leer(repo, tmp_path) -> StammdatenRepo:
    st = StammdatenRepo(repo.engine, tmp_path / "labels")
    st.init_tabellen()
    return st


def test_beispieldatei_importieren_und_wiederholen(leer):
    erg = leer.importiere_toml(BEISPIEL)
    assert erg.angelegt == {"Drucker": 1, "Abteilungen": 1, "Bereiche": 1, "Anlagen": 14, "Teile": 20}
    ex2 = leer.anlage("EX2")
    assert ex2.bereich == "Insel 4 RAM" and ex2.abteilung == "Extrusion" and ex2.maschinennr == "8169"
    assert (ex2.pos_x, ex2.pos_y) == (664, 158) and ex2.lk_abteilung == "Insel 4 RAM"
    assert ex2.drucker.name == "Zebra Insel 4" and ex2.drucker_quelle == "Bereich"
    assert ex2.drucker.konfig.host == "10.0.0.51"
    assert leer.intervalle()["70789518"] == 8
    erg2 = leer.importiere_toml(BEISPIEL)          # idempotent
    assert erg2.angelegt == {} and erg2.geaendert["Anlagen"] == 14


def test_drucker_der_anlage_vor_bereich(stamm):
    eigen = stamm.speichere_drucker(None, name="Eigener", art="datei", ordner="/tmp/eigen")
    a = stamm.anlage("EX1")
    stamm.speichere_anlage("EX1", name=a.name, bereich_id=a.bereich_id, pruefungen=a.pruefungen, drucker_id=eigen)
    a = stamm.anlage("EX1")
    assert a.drucker.name == "Eigener" and a.drucker_quelle == "Anlage"
    stamm.speichere_drucker(eigen, name="Eigener", art="datei", aktiv=False)   # deaktiviert -> Bereich greift
    assert stamm.anlage("EX1").drucker.name == "Testdrucker"


@pytest.mark.parametrize("kwargs,meldung", [
    (dict(pruefungen=["Rundzug"]), "Unbekannte Prüfung"),
    (dict(pruefungen=[]), "Mindestens eine"),
    (dict(labels_pro_pruefung=0), "Labels je Prüfung"),
])
def test_anlage_validierung(stamm, kwargs, meldung):
    a = stamm.anlage("EX1")
    args = dict(name="X", bereich_id=a.bereich_id, pruefungen=["Flachzug"]) | kwargs
    with pytest.raises(StammdatenFehler, match=meldung):
        stamm.speichere_anlage("EX9", neu=True, **args)


def test_doppelte_namen_und_kuerzel(stamm):
    with pytest.raises(StammdatenFehler):
        stamm.speichere_abteilung(None, name="Extrusion")
    with pytest.raises(StammdatenFehler, match="bereits vergeben"):
        stamm.speichere_anlage("ex1", name="Y", bereich_id=stamm.anlage("EX1").bereich_id,
                               pruefungen=["Flachzug"], neu=True)
    with pytest.raises(StammdatenFehler, match="IP-Adresse"):
        stamm.speichere_drucker(None, name="Z", art="netzwerk")


def test_deaktivierte_anlage_nimmt_keine_proben(cfg, repo, stamm):
    a = stamm.anlage("EX1")
    stamm.speichere_anlage("EX1", name=a.name, bereich_id=a.bereich_id, pruefungen=a.pruefungen, aktiv=False)
    with pytest.raises(ValueError, match="deaktiviert"):
        probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T", material="EPDM70", verfahren="RAM-Ex",
                      charge="C")


def test_ohne_drucker_kein_druck_aber_probe(cfg, repo, stamm):
    a = stamm.anlage("EX1")
    b = stamm.bereiche()[0]
    stamm.speichere_bereich(b["ID"], name=b["NAME"], abteilung_id=b["ABTEILUNG_ID"], drucker_id=None)
    p = probe_anlegen(cfg, repo, stamm, anlage=a.key, teilenummer="T", material="EPDM70", verfahren="RAM-Ex",
                      charge="C", drucken=False)
    assert any("kein Labeldrucker" in w for w in p.warnungen)
    with pytest.raises(ValueError, match="kein aktiver Labeldrucker"):
        labels_drucken(cfg, repo, stamm, p.pid)


# ---------------------------------------------------------------- Browser
@pytest.fixture
def client(cfg, repo, stamm):
    cfg.admin_passwort = "geheim"
    return TestClient(create_app(cfg, repo, stamm))


def test_stammdaten_brauchen_passwort(client, cfg):
    r = client.get("/stammdaten/teile", follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/anmelden?weiter=%2Fstammdaten%2Fteile"
    assert "Passwort" in client.get("/stammdaten").text                       # Anmeldeseite statt Fehler
    assert client.get("/stammdaten", auth=("x", "geheim")).status_code == 200  # HTTP Basic für Skripte
    # Anmelden per Formular: Cookie, danach ohne Passwort weiter
    falsch = client.post("/anmelden", data={"passwort": "falsch", "weiter": "/stammdaten"})
    assert "Passwort falsch" in falsch.text
    r = client.post("/anmelden", data={"passwort": "geheim", "weiter": "/stammdaten/teile"}, follow_redirects=False)
    assert r.status_code == 303 and r.headers["location"] == "/stammdaten/teile"
    assert "Anmelden" not in client.get("/stammdaten/teile").text.split("</nav>")[1][:400]
    assert client.post("/anmelden", data={"passwort": "geheim", "weiter": "//boese.example"},
                       follow_redirects=False).headers["location"] == "/stammdaten"     # keine fremden Ziele
    client.post("/abmelden")
    assert client.get("/stammdaten", follow_redirects=False).status_code == 303
    cfg.admin_passwort = ""                                                    # kein Passwort: klare Anleitung
    assert "RAMEX_ADMIN_PASSWORT" in client.get("/stammdaten").text


def test_anlage_im_browser_anlegen(client, stamm):
    auth = ("admin", "geheim")
    bereich = stamm.bereiche()[0]["ID"]
    r = client.post("/stammdaten/anlage/neu", auth=auth, follow_redirects=False,
                    data={"key": "ex7", "name": "Extruder 7", "bereich_id": str(bereich),
                          "pruefungen": ["Flachzug", "Schlauchzug"], "labels_pro_pruefung": "3",
                          "drucker_id": "", "aktiv": "1"})
    assert r.status_code == 303
    a = stamm.anlage("EX7")
    assert a.pruefungen == ["Flachzug", "Schlauchzug"] and a.labels_pro_pruefung == 3
    assert "Extruder 7" in client.get("/anlagen").text
    fehler = client.post("/stammdaten/anlage/neu", auth=auth, data={"key": "EX7", "name": "X",
                                                                   "bereich_id": str(bereich),
                                                                   "pruefungen": ["Flachzug"]})
    assert "bereits vergeben" in fehler.text


def test_import_und_testdruck_im_browser(client, stamm, tmp_path):
    auth = ("admin", "geheim")
    r = client.post("/stammdaten/import", auth=auth, files={"datei": ("s.toml", BEISPIEL.read_bytes())})
    assert "Import abgeschlossen" in r.text and "RAM-Extruder 14" in r.text
    kaputt = client.post("/stammdaten/import", auth=auth, files={"datei": ("s.toml", b"[[drucker]\nname=")})
    assert "Import abgebrochen" in kaputt.text
    d = [x for x in stamm.drucker_liste() if x["NAME"] == "Testdrucker"][0]["ID"]
    assert client.post(f"/stammdaten/drucker/{d}/test", auth=auth).status_code == 200
    assert len(list((tmp_path / "labels").glob("*.zpl"))) == 1


def test_teil_autovervollstaendigung_an_der_anlage(client):
    r = client.get("/anlage/EX1")
    assert '<option value="T-FRR">' in r.text and '"material": "EPDM70"' in r.text
