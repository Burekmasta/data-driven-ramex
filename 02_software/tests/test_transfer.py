import pytest
import sqlalchemy as sa

from ramex.proben import probe_anlegen
from ramex.transfer import Ergebnis
from ramex.watcher import Watcher
from ramex.config import Eingang
from ramex.zwick import lese_export

from conftest import FLACH_KOPF, flach_param, flach_zeilen, schreibe_export


def _rows(repo, tabelle, pid):
    with repo.engine.connect() as c:
        return [dict(r) for r in c.execute(sa.text(f"SELECT * FROM {tabelle} WHERE PROBEID = :p ORDER BY ID"),
                                           {"p": pid}).mappings()]


def _mails(cfg):
    return sorted(p.read_text(encoding="utf-8") for p in cfg.mail.ordner.glob("*.eml")) if cfg.mail.ordner.exists() else []



@pytest.fixture(params=["gemeinsam", "getrennt"])
def repo(request, tmp_path):
    """Alle Transfer-Tests laufen zweimal: RX_-Tabellen in der Materialdatenbank und in eigener Datenbank."""
    from conftest import baue_test_repo
    return baue_test_repo(tmp_path / "test.db", tmp_path / "ramex.db" if request.param == "getrennt" else None)

def test_export_lesen(tmp_path):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(ProbenID="p1013099"), FLACH_KOPF, flach_zeilen())
    e = lese_export(p)
    assert e.param("material") == "EPDM70" and e.param("probenid") == "p1013099"
    assert e.nester() == [1, 1, 1, 2, 2, 2]
    assert e.werte("ZUGFESTIGKEIT_LAENGS")[0] == 25.0


def test_nur_flachzug_ohne_label_vergibt_neue_pid(tmp_path, service, repo, cfg):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(), FLACH_KOPF, flach_zeilen())
    erg = service.verarbeite(p, "17469")
    assert erg.ergebnis is Ergebnis.IO, erg.meldung
    assert erg.pid == "P1013029"
    rows = _rows(repo, "Messungen_Material", erg.pid)
    assert len(rows) == 6 and {r["STATUS"] for r in rows} == {"Frei"}
    assert rows[0]["ZUGFESTIGKEIT_LAENGS"] == "25" and rows[0]["NESTLFDNR"] == "1" and rows[2]["NESTLFDNR"] == "3"
    assert rows[0]["DICHTE"] == "1,2" and rows[0]["MASCHINE"] == "17469"
    assert len(_rows(repo, "MaterialSpecLog", erg.pid)) == 1
    assert repo.probe(erg.pid)["STATUS"] == "frei"
    assert any("Freigabe!" in m for m in _mails(cfg))
    tab_mat = set(sa.inspect(repo.engine).get_table_names())
    assert ("RX_Probe" not in tab_mat) == repo.getrennt              # getrennt: Materialdatenbank bleibt ohne RX_


def test_nio_nest_wird_gesperrt_und_markiert(tmp_path, service, repo, cfg):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(), FLACH_KOPF, flach_zeilen(sm_nest2=5.0))
    erg = service.verarbeite(p, "17469")
    assert erg.ergebnis is Ergebnis.NIO and erg.gesperrte_nester == {2}
    rows = _rows(repo, "Messungen_Material", erg.pid)
    assert [r["STATUS"] for r in rows] == ["Frei"] * 3 + ["Gesperrt"] * 3
    assert rows[3]["ZUGFESTIGKEIT_LAENGS"] == "5*" and rows[0]["ZUGFESTIGKEIT_LAENGS"] == "25"
    assert any("Gesperrt!" in m for m in _mails(cfg))


def test_kombi_flach_ring_rueck_mit_label(tmp_path, service, repo, cfg, stamm):
    probe = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-FRR", material="EPDM70", verfahren="RAM-Ex",
                          charge="C7")
    pid = probe.pid
    # Grenzwerte in Stamm_Material (EPDM70: Zug/Dehnung + Dichte) + Stamm_Teilenummer (Kombi FL/RI/RÜ)
    assert probe.pruefungen == ["Flachzug", "Dichte", "Ringzug", "Rückstellverhalten"] and probe.labels == 8
    assert len(list((tmp_path / "labels").glob("*.zpl"))) == 4

    # 1) Flachzug
    f = schreibe_export(tmp_path / "f.xlsx", flach_param(**{"Teile-Nr.": "T-FRR", "ProbenID": pid}),
                        FLACH_KOPF, flach_zeilen())
    erg = service.verarbeite(f, "17469")
    assert erg.ergebnis is Ergebnis.TEIL_IO and erg.status == "FL IO"
    status = {a["PRUEFMETHODE"]: a["STATUS"] for a in repo.pruefauftraege(pid)}
    assert status["Flachzug"] == "io" and status["Dichte"] == "io"        # Dichte-Werte kamen mit dem Flachzug-Export

    # 2) Ringzug, Nest 2 n.i.O.
    ring_kopf = ["Nest Nr.", "smax"]
    r = schreibe_export(tmp_path / "r.xlsx", {"Teile-Nr.": "T-FRR", "Prüfmethode": "Ringzug", "Prüfkörper": "Ring",
                                              "ProbenID": pid, "Charge": "C7"},
                        ring_kopf, [[1, 20], [1, 21], [1, 22], [2, 60], [2, 61], [2, 62]])
    erg = service.verarbeite(r, "17469")
    assert erg.ergebnis is Ergebnis.NIO and erg.status == "FL RI IO" and erg.gesperrte_nester == {2}
    assert len(_rows(repo, "Messungen_Ring", pid)) == 6
    assert len(_rows(repo, "TeilenummerSpecLog", pid)) == 1

    # Ringzug ein zweites Mal -> abgelehnt
    r2 = schreibe_export(tmp_path / "r2.xlsx", {"Teile-Nr.": "T-FRR", "Prüfmethode": "Ringzug", "Prüfkörper": "Ring",
                                                "ProbenID": pid}, ring_kopf, [[1, 20]])
    assert service.verarbeite(r2, "17469").ergebnis is Ergebnis.FEHLER

    # 3) Rückstellverhalten i.O. -> Status Frei, Nest 2 bleibt gesperrt
    rue = schreibe_export(tmp_path / "rue.xlsx", {"Teile-Nr.": "T-FRR", "Prüfmethode": "Rückstellverhalten",
                                                  "Prüfkörper": "Ring", "ProbenID": pid},
                          ["Nest Nr.", "F(4 s)"], [[1, 50], [1, 50], [1, 50], [2, 50], [2, 50], [2, 50]])
    erg = service.verarbeite(rue, "17469")
    assert erg.status == "Frei" and erg.ergebnis is Ergebnis.NIO and erg.gesperrte_nester == {2}
    status = [x["STATUS"] for x in _rows(repo, "Messungen_Material", pid)]
    assert status == ["Frei"] * 3 + ["Gesperrt"] * 3
    log = _rows(repo, "TeilenummerSpecLog", pid)[0]
    assert log["Datum_Ring"] and log["Datum_Rueck"] and log["FORCE4S"] == "MN2"
    assert {a["PRUEFMETHODE"]: a["STATUS"] for a in repo.pruefauftraege(pid)} == {
        "Flachzug": "io", "Dichte": "io", "Ringzug": "nio", "Rückstellverhalten": "io"}
    assert repo.probe(pid)["STATUS"] == "gesperrt"


def test_flach_ring_ohne_rueck_loggt_ringspezifikation(tmp_path, service, repo):
    f = schreibe_export(tmp_path / "f.xlsx", flach_param(**{"Teile-Nr.": "T-FR"}), FLACH_KOPF, flach_zeilen())
    pid = service.verarbeite(f, "1").pid
    r = schreibe_export(tmp_path / "r.xlsx", {"Teile-Nr.": "T-FR", "Prüfmethode": "Ringzug", "ProbenID": pid,
                                              "Prüfkörper": "Ring"}, ["Nest Nr.", "Fmax"],
                        [[1, 20], [1, 20], [1, 20], [2, 20], [2, 20], [2, 20]])
    erg = service.verarbeite(r, "1")
    assert erg.ergebnis is Ergebnis.IO
    assert _rows(repo, "TeilenummerSpecLog", pid)[0]["ZUGFESTIGKEIT_RINGE"] == "MN2"  # im VBA: leer


def test_rueck_fuer_fl_ri_teil_wird_abgelehnt(tmp_path, service):
    p = schreibe_export(tmp_path / "x.xlsx", {"Teile-Nr.": "T-FR", "Prüfmethode": "Rückstellverhalten",
                                              "ProbenID": "P1"}, ["Nest Nr.", "F(4 s)"], [[1, 1]])
    assert service.verarbeite(p, "1").ergebnis is Ergebnis.FEHLER


def test_spezifikation_fehlt(tmp_path, service, repo, cfg):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(Werkstoff="UNBEKANNT"), FLACH_KOPF, flach_zeilen())
    erg = service.verarbeite(p, "1")
    assert erg.ergebnis is Ergebnis.FEHLER and "Keine Spezifikation" in erg.meldung
    assert _rows(repo, "Messungen_Material", "P1013029") == []
    assert any("Material nicht in der Datenbank" in m for m in _mails(cfg))


def test_fehlende_messwerte_wartet(tmp_path, service, repo):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(), ["Nest Nr.", "sM", "eB"],
                        [[r[0], r[1], r[2]] for r in flach_zeilen()])
    erg = service.verarbeite(p, "1")
    assert erg.ergebnis is Ergebnis.WARTET and "Dichte" in erg.meldung


def test_fehlende_kugel_mit_kommentar(tmp_path, service, repo):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(Werkstoff="PTFE-K"), FLACH_KOPF, flach_zeilen())
    erg = service.verarbeite(p, "1")
    assert erg.ergebnis is Ergebnis.IO, erg.meldung
    assert "normgerechte Messung" in _rows(repo, "Messungen_Material", erg.pid)[0]["BEMERKUNG"]


def test_fehlende_kugel_bei_kundenforderung(tmp_path, service, cfg):
    cfg.kugel_kundenforderung = {"T-NUR"}
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(Werkstoff="PTFE-K"), FLACH_KOPF, flach_zeilen())
    assert service.verarbeite(p, "1").ergebnis is Ergebnis.WARTET


def test_moldflon_ohne_nester(tmp_path, service, repo, cfg):
    p = schreibe_export(tmp_path / "m.xlsx", flach_param(Werkstoff="MF-1", Verfahren="Moldflon",
                                                         Prüfkörper="Flachzug gespritzt"),
                        ["sM"], [[10], [11], [12]])
    erg = service.verarbeite(p, "1")
    assert erg.ergebnis is Ergebnis.NIO and erg.status == "Gesperrt"
    assert {r["STATUS"] for r in _rows(repo, "Messungen_Material", erg.pid)} == {"Gesperrt"}


def test_duplikat_und_dry_run(tmp_path, service, repo):
    p = schreibe_export(tmp_path / "e.xlsx", flach_param(), FLACH_KOPF, flach_zeilen())
    trocken = service.verarbeite(p, "1", dry_run=True)
    assert trocken.ergebnis is Ergebnis.IO and trocken.pid is None
    assert _rows(repo, "Messungen_Material", "P1013029") == []
    assert service.verarbeite(p, "1").ergebnis is Ergebnis.IO
    assert service.verarbeite(p, "1").ergebnis is Ergebnis.DUPLIKAT


def test_watcher_verschiebt_dateien(tmp_path, service, cfg):
    eingang = tmp_path / "eingang"
    eingang.mkdir()
    schreibe_export(eingang / "ok.xlsx", flach_param(), FLACH_KOPF, flach_zeilen())
    schreibe_export(eingang / "kaputt.xlsx", flach_param(Prüfmethode="Rundzug"), FLACH_KOPF, flach_zeilen())
    cfg.eingaenge = [Eingang(eingang, "17469")]
    w = Watcher(cfg, service)
    assert w.einmal() == 0          # 1. Durchlauf: Größe merken
    assert w.einmal() == 2          # 2. Durchlauf: stabil -> verarbeiten
    assert not list(eingang.iterdir())
    assert len(list(cfg.archiv.rglob("ok.xlsx"))) == 1
    assert (cfg.fehler / "kaputt.xlsx.txt").read_text(encoding="utf-8").count("Rundzug") == 1


def test_dichte_nio_eigener_pruefauftrag(tmp_path, service, repo, cfg, stamm):
    """Dichte außerhalb der Grenzen: der Dichte-Auftrag wird n.i.O., der Flachzug-Auftrag bleibt i.O."""
    probe = probe_anlegen(cfg, repo, stamm, anlage="EX1", teilenummer="T-X", material="EPDM70", verfahren="RAM-Ex",
                          charge="C8")
    assert probe.pruefungen == ["Flachzug", "Dichte"]
    zeilen = flach_zeilen()
    zeilen[0][3], zeilen[3][3] = 1.6, 1.6                                 # Dichte 1,1–1,3
    f = schreibe_export(tmp_path / "d.xlsx", flach_param(ProbenID=probe.pid), FLACH_KOPF, zeilen)
    erg = service.verarbeite(f, "17469")
    assert erg.ergebnis is Ergebnis.NIO
    a = {x["PRUEFMETHODE"]: x for x in repo.pruefauftraege(probe.pid)}
    assert a["Dichte"]["STATUS"] == "nio" and "Dichte" in a["Dichte"]["MELDUNG"]
    assert a["Flachzug"]["STATUS"] == "io"
