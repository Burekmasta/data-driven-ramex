import datetime as dt

import pytest
import sqlalchemy as sa
from fastapi.testclient import TestClient

from ramex.benachrichtigung import Mailer
from ramex.hallenplan import LeistungskennwerteRepo
from ramex.messplatz import Entscheidung, MessService
from ramex.messwerterfassung import (RX_MESSAUFTRAG, LkMessRepo, Merkmal, MessFehler, MesswerteRepo, SpcRepo,
                                     Teiledaten, cpk_berechnen, merkmal_aus_text, pruefe, uebertragungswerte,
                                     vba_text, zeitstempel_erlaubt)
from ramex.web import create_app

from conftest import TEIL_RAM, lk_schema, messwerte_schema, spc_schema


# ----------------------------------------------------------------- reine Logik
def test_merkmal_aus_spc_text():
    m = merkmal_aus_text(2, TEIL_RAM["Merkmal2"])
    assert (m.flag, m.angabe, m.anzahl, m.usg, m.osg, m.ueg, m.oeg) == (2, "Stundenleistung", 1, 0.1, 5.9, 2.7, 3.3)
    assert m.eg_aktiv and m.tol_pruefung and m.merkmalsnummer == "20"
    assert not merkmal_aus_text(5, "0").aktiv and not merkmal_aus_text(5, None).aktiv


def ram_teil() -> Teiledaten:
    ms = [merkmal_aus_text(i, TEIL_RAM.get(f"Merkmal{i}", "0")) for i in range(1, 31)]
    return Teiledaten("70054108", "S WKZ", "1009", False, ms, arbeitsgang_ram=True)


def test_keine_werte_in_erster_zeile():
    with pytest.raises(MessFehler, match="Keine Werte"):
        pruefe(ram_teil(), {1: ["", "7,5"]})


def test_nio_text_wie_vba_und_x_erlaubt():
    v = pruefe(ram_teil(), {1: ["7,5", "8,1", "X"], 2: ["3,0"], 3: ["1", "0"]})
    assert v.nio and v.nio_text == ["Außen Ø | Teil 2| Ist: 8.1 | Soll: 7,3 + 0,6",
                                    "Biegeprüfung | Teil 2| Ist: 0 | Soll: 1 0 = niO / 1 = iO"]
    assert not v.eg      # Eingriffsgrenzen nur ohne n.i.O.


def test_nicht_numerisch_und_unvollstaendig():
    with pytest.raises(MessFehler, match="nicht numerische"):
        pruefe(ram_teil(), {1: ["7,5", "abc"]})
    t = ram_teil()
    t.komplett = True
    with pytest.raises(MessFehler, match="nicht vollständig"):
        pruefe(t, {1: ["7,5"]})


def test_eingriffsgrenze():
    v = pruefe(ram_teil(), {1: ["7,5"], 2: ["3,5"]})
    assert not v.nio and v.eg and v.eg_text == ["Stundenleistung | Teil 1| Ist: 3.5 | EG: 2,7 bis 3,3"]


def test_uebertragungswerte_und_zeitstempel():
    t = ram_teil()
    w = uebertragungswerte(t, {1: ["7,45678", "X"], 3: ["1"]})
    assert [(m.nr, x, s) for m, x, s in w] == [(1, 1, "7.4568"), (1, 2, "X"), (3, 1, "1")]
    assert not zeitstempel_erlaubt(t, {3: ["1"]})          # nur Biegeprüfung -> kein Zeitstempel
    assert zeitstempel_erlaubt(t, {1: ["7,5"], 3: ["1"]})
    assert vba_text(12.0) == "12" and vba_text(-0.00001) == "0"


def test_cpk_wie_excel():
    m = merkmal_aus_text(1, "2|D|3|10|10,5|9,5|1|0|0|x|0|1|10|0|0")
    werte = [("10.0", 1), ("10.1", 1), ("9.9", 1), ("10.2", 7), ("10.0", 7), ("10.1", 7)]
    e = cpk_berechnen(m, werte)
    s1, s2 = 0.1, 0.1
    sigma = ((s1 ** 2 + s2 ** 2) / 2) ** 0.5
    assert e.messfolgen == 2 and e.teilgruppen == 3 and e.n == 6
    assert e.sigma == pytest.approx(sigma)
    assert e.cpk == pytest.approx(min((e.mittelwert - 9.5) / (3 * sigma), (10.5 - e.mittelwert) / (3 * sigma)))
    assert e.cp == pytest.approx(0.2 / (6 * sigma))     # Excel rechnet mit fester Toleranz 0,2
    assert cpk_berechnen(m, werte[:3]).cpk is None       # erst eine Messfolge


# ----------------------------------------------------------------- Ablauf mit Datenbanken
@pytest.fixture
def mess(cfg, repo, stamm, tmp_path):
    lk_schema(repo.engine)
    spc_e = sa.create_engine(f"sqlite:///{tmp_path / 'spc.db'}")
    mw_e = sa.create_engine(f"sqlite:///{tmp_path / 'mw.db'}")
    spc_schema(spc_e)
    messwerte_schema(mw_e)
    RX_MESSAUFTRAG.create(repo.engine, checkfirst=True)
    with repo.engine.begin() as c:
        c.execute(sa.text("INSERT INTO Data (Maschine, Auftrag, Abteilung) VALUES ('100660', 'ALT', 'Insel 4 RAM')"))
        c.execute(sa.text("INSERT INTO Settings (id, EMAIL_NIO_INSEL4) VALUES (1, 'qs4@example.invalid;b@example.invalid')"))
        c.execute(sa.text("INSERT INTO EmailTable (ID, EmailTo) VALUES (3, 'freigabe@example.invalid')"))
    b = stamm.bereiche()[0]
    stamm.speichere_bereich(b["ID"], name=b["NAME"], abteilung_id=b["ABTEILUNG_ID"], drucker_id=b["DRUCKER_ID"],
                            lk_abteilung="Insel 4 RAM")
    stamm.speichere_anlage("EX14", name="RAM-Extruder 14", bereich_id=b["ID"], pruefungen=["Flachzug"],
                           maschinennr="100660", pos_x=1090, pos_y=307, neu=True, mw_insel="4")
    cfg.ram_eg_empfaenger = ["ramex-eg@example.invalid"]
    return MessService(cfg, repo, stamm, lk=LkMessRepo(repo.engine), spc=SpcRepo(spc_e), mw=MesswerteRepo(mw_e),
                       mailer=Mailer(cfg.mail))


def _rows(engine, sql, **p):
    with engine.connect() as c:
        return [dict(r) for r in c.execute(sa.text(sql), p).mappings()]


def _mails(cfg):
    import email
    from email import policy
    out = []
    for p in sorted(cfg.mail.ordner.glob("*.eml")) if cfg.mail.ordner.exists() else []:
        m = email.message_from_bytes(p.read_bytes(), policy=policy.default)
        out.append(f"{m['To']} {m['Subject']} {m.get_body(('plain',)).get_content()}")
    return out


ESP = Entscheidung(esp_kommentar="Schichtbezogene ESP")


def test_auftrag_starten_schreibt_leistungskennwerte(mess, repo):
    mp = mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="0000978877")
    assert mp.aktiv and [m.angabe for m in mp.teil.aktive] == ["Außen Ø", "Stundenleistung", "Biegeprüfung"]
    d = _rows(repo.engine, "SELECT * FROM Data WHERE Maschine='100660'")[0]
    assert (d["Auftrag"], d["Teilenummer"], d["Charge"], d["CPK_1"]) == ("9006778", "70054108", "0000978877", "")
    with pytest.raises(MessFehler, match="Teilenummer"):
        mess.auftrag_starten("EX14", auftrag="1", teilenummer="GIBTSNICHT", charge="")


def test_io_uebertragung_mit_esp_grund(mess, repo, cfg):
    mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="C1")
    eingabe = {1: ["7,5", "7,6"], 2: ["3,0"], 3: ["1", "1"]}
    mp, b = mess.bewerten("EX14", eingabe, 0)
    assert b.entscheidung_noetig and b.esp_kommentare[1] == "Schichtbezogene ESP" and not b.vor.nio
    with pytest.raises(MessFehler, match="Erststückprüfung"):
        mess.uebertragen("EX14", eingabe, 0, Entscheidung())
    erg = mess.uebertragen("EX14", eingabe, 0, ESP)
    assert erg["anzahl"] == 5 and erg["zeitstempel"]
    mw = _rows(mess.mw.engine, "SELECT * FROM Messwerte ORDER BY ID")
    assert [r["Messwert"] for r in mw] == ["7.5", "7.6", "3", "1", "1"]
    assert {r["Messfolge"] for r in mw} == {str(mw[0]["ID"])} and mw[1]["Messreihe"] == "2"
    assert mw[0]["SAP_Merkmal"] == "10" and mw[0]["SAP_Vorgang"] == "1009"
    assert mw[0]["KommentarESP"] == "Schichtbezogene ESP" and mw[0]["Maschine"] == "100660"
    z = _rows(repo.engine, "SELECT * FROM ZeitArchiv")
    assert len(z) == 1 and z[0]["PPlan"] == "ESP" and z[0]["Teilenummer"] == "70054108"
    assert mess.messplatz("EX14").uebertragungen == 1
    with pytest.raises(MessFehler, match="inzwischen"):              # doppeltes Absenden
        mess.uebertragen("EX14", eingabe, 0, ESP)
    assert _mails(cfg) == []


def test_nio_sperrt_prozess_und_freigabe(mess, repo, cfg):
    mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="C1")
    nio = {1: ["8,5"], 3: ["1"]}
    _, b = mess.bewerten("EX14", nio, 0)
    assert b.vor.nio and not b.gesperrt
    erg = mess.uebertragen("EX14", nio, 0, Entscheidung(nio_aktion="uebertragen", esp_kommentar="Reparatur ESP"))
    assert erg["nio"]
    sperre = _rows(repo.engine, "SELECT * FROM NioArchiv")
    assert len(sperre) == 1 and sperre[0]["Status"] == "Prozess gesperrt"
    assert any("qs4@example.invalid" in m and "Außen Ø | Teil 1" in m for m in _mails(cfg))

    # gesperrt + wieder n.i.O. -> blockiert
    _, b = mess.bewerten("EX14", nio, 1)
    assert b.blockiert
    with pytest.raises(MessFehler, match="gesperrt"):
        mess.uebertragen("EX14", nio, 1, Entscheidung(nio_aktion="uebertragen"))

    # i.O.-Messung gibt mit Maßnahme frei
    io = {1: ["7,5"], 3: ["1"]}
    _, b = mess.bewerten("EX14", io, 1)
    assert b.freigabe_noetig
    with pytest.raises(MessFehler, match="Maßnahme"):
        mess.uebertragen("EX14", io, 1, ESP)
    mess.uebertragen("EX14", io, 1, Entscheidung(freigabe_massnahme="Werkzeugwechsel", esp_kommentar="Reparatur ESP"))
    s = _rows(repo.engine, "SELECT * FROM NioArchiv")[0]
    assert s["Status"] == "Prozess Freigabe" and s["Massnahme"] == "Werkzeugwechsel"
    assert any("freigabe@example.invalid" in m for m in _mails(cfg))


def test_nio_verwerfen_speichert_nichts(mess):
    mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="C1")
    erg = mess.uebertragen("EX14", {1: ["9"]}, 0, Entscheidung(nio_aktion="verwerfen", esp_kommentar="Reparatur ESP"))
    assert erg["verworfen"] and _rows(mess.mw.engine, "SELECT * FROM Messwerte") == []


def test_eingriffsgrenze_ram_mail(mess, cfg):
    mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="C1")
    eingabe = {1: ["7,5"], 2: ["3,6"]}
    mess.uebertragen("EX14", eingabe, 0, Entscheidung(eg_aktion="uebertragen", esp_kommentar="Reparatur ESP"))
    assert any("ramex-eg@example.invalid" in m and "RAM-Ex Stundenleistung" in m for m in _mails(cfg))


def test_cpk_wird_an_leistungskennwerte_gesendet(mess, repo):
    mess.auftrag_starten("EX14", auftrag="1234567", teilenummer="T-SPC", charge="C9")
    for stand, werte in enumerate((["10", "10,1", "9,9"], ["10,2", "10", "10,1"])):
        mess.uebertragen("EX14", {1: werte}, stand, ESP)
    mp = mess.messplatz("EX14")
    assert mp.cpk[0].cpk is not None
    assert _rows(repo.engine, "SELECT CPK_1 FROM Data WHERE Maschine='100660'")[0]["CPK_1"] == f"{mp.cpk[0].cpk:.2f}"


# ----------------------------------------------------------------- Browser
def test_messung_im_browser(cfg, repo, stamm, mess):
    client = TestClient(create_app(cfg, repo, stamm, LeistungskennwerteRepo(repo.engine), mess))
    r = client.get("/messung/EX14")
    assert "Ein neuer Auftrag muss gestartet werden" in r.text
    r = client.post("/messung/EX14/auftrag", data={"auftrag": "12345", "teilenummer": "70054108", "charge": "C1"})
    assert "Standardlänge" in r.text
    r = client.post("/messung/EX14/auftrag", data={"auftrag": "12345", "teilenummer": "70054108", "charge": "C1",
                                                    "bestaetigt": "1"})
    assert "Auftrag gestartet" in r.text and 'name="w_1_12"' in r.text and 'name="w_2_2"' not in r.text
    r = client.post("/messung/EX14/pruefen", data={"stand": "0", "w_1_1": "7,5", "w_3_1": "1"})
    assert "Grund der Erststückprüfung" in r.text and 'name="w_1_1" value="7,5"' in r.text
    r = client.post("/messung/EX14/uebertragen", data={"stand": "0", "w_1_1": "7,5", "w_3_1": "1",
                                                        "esp": "Auftragsbezogene ESP"})
    assert "Datenübertragung erfolgreich" in r.text
    v = client.get("/messung/EX14/verlauf")
    assert "Außen Ø" in v.text and "7.5" in v.text
    h = client.get(f"/halle/{stamm.bereiche()[0]['ID']}?anlage=EX14")
    assert "/messung/EX14" in h.text
    fehler = client.post("/messung/EX14/pruefen", data={"stand": "1", "w_1_2": "7,5"})
    assert "Keine Werte vorhanden" in fehler.text


def test_lesemodus_prueft_aber_uebertraegt_nicht(mess, repo):
    from ramex.db import Repository, schreibschutz
    firma = schreibschutz(sa.create_engine(repo.engine.url), "EKTB_Leistungskennwerte")
    mess.repo = Repository(firma, rx_engine=repo.engine)          # RX_Messauftrag lokal, Rest nur lesen
    mess.lk = LkMessRepo(firma)
    mess.mw = MesswerteRepo(schreibschutz(sa.create_engine(mess.mw.engine.url), "EKTB_Messwerte"))
    mp = mess.auftrag_starten("EX14", auftrag="9006778", teilenummer="70054108", charge="C1")
    assert mp.aktiv                                                  # Auftrag nur lokal gestartet
    assert _rows(repo.engine, "SELECT Auftrag FROM Data WHERE Maschine='100660'")[0]["Auftrag"] == "ALT"
    eingabe = {1: ["7,5", "7,6"], 2: ["3,0"], 3: ["1", "1"]}
    _, b = mess.bewerten("EX14", eingabe, 0)                        # Prüfen liest nur
    assert b.esp_kommentare
    with pytest.raises(MessFehler, match="Lesemodus"):
        mess.uebertragen("EX14", eingabe, 0, ESP)
    assert _rows(mess.mw.engine, "SELECT COUNT(*) AS n FROM Messwerte")[0]["n"] == 0
