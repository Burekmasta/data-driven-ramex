"""Lesemodus: Firmendatenbanken nur lesen, RX_-Tabellen in einer lokalen SQLite-Datei."""
from pathlib import Path

import pytest
import sqlalchemy as sa
from fastapi.testclient import TestClient

from conftest import flach_param, flach_zeilen, FLACH_KOPF, legacy_schema, schreibe_export
from ramex.benachrichtigung import Mailer
from ramex.cli import main
from ramex.config import lade_konfig
from ramex.db import NurLesenFehler, Repository, schreibschutz
from ramex.proben import probe_anlegen
from ramex.stammdaten import StammdatenRepo
from ramex.transfer import TransferService
from ramex.web import create_app


@pytest.fixture
def firmen_db(tmp_path: Path) -> Path:
    """Stellvertreter für die Materialdatenbank: nur Alt-Tabellen, letzte PID P1013028."""
    datei = tmp_path / "firma.db"
    e = sa.create_engine(f"sqlite:///{datei}")
    legacy_schema(e)
    with e.begin() as c:
        c.execute(sa.text("INSERT INTO Messungen_Material (PROBEID, NEST) VALUES ('P1013028', '1')"))
    e.dispose()
    return datei


@pytest.fixture
def toml(tmp_path: Path, firmen_db: Path) -> Path:
    p = tmp_path / "ramex.toml"
    p.write_text(f'[datenbank]\nurl = "sqlite:///{firmen_db.as_posix()}"\nlesemodus = true\n'
                 f'lokal_datei = "lokal/ramex_lokal.db"\n\n[transfer]\nlabel_ordner = "labels"\n', encoding="utf-8")
    return p


def _tabellen(datei: Path) -> set[str]:
    e = sa.create_engine(f"sqlite:///{datei}")
    try:
        return set(sa.inspect(e).get_table_names())
    finally:
        e.dispose()


def test_schreibschutz_laesst_nur_lesen_zu(tmp_path):
    e = schreibschutz(sa.create_engine(f"sqlite:///{tmp_path / 'x.db'}"), "Testdatenbank")
    with e.connect() as c:
        assert c.execute(sa.text("SELECT 1")).scalar() == 1
        assert c.execute(sa.text("-- Kommentar\n  /* noch einer */ WITH a AS (SELECT 2 AS x) SELECT x FROM a")).scalar() == 2
        for sql in ("CREATE TABLE t (x INT)", "insert into t values (1)", "  UPDATE t SET x = 1", "DROP TABLE t",
                    "EXEC sp_who", "/* SELECT */ DELETE FROM t"):
            with pytest.raises(NurLesenFehler, match="Lesemodus: .* auf Testdatenbank gesperrt"):
                c.execute(sa.text(sql))
    with pytest.raises(NurLesenFehler):
        sa.Table("t", sa.MetaData(), sa.Column("x", sa.Integer)).create(e)
    assert _tabellen(tmp_path / "x.db") == set()


def test_db_init_legt_alles_lokal_an_und_firmen_db_bleibt_unveraendert(toml, firmen_db, tmp_path, capsys):
    vorher = _tabellen(firmen_db)
    assert main(["--config", str(toml), "db-init"]) == 0
    assert "lokal in" in capsys.readouterr().out
    assert _tabellen(firmen_db) == vorher                       # nichts in der Firmendatenbank angelegt
    lokal = _tabellen(tmp_path / "lokal" / "ramex_lokal.db")
    assert {"RX_Probe", "RX_Anlage", "RX_Messauftrag", "RX_Rohrsatz", "RX_StillstandGrund"} <= lokal
    assert "Messungen_Material" not in lokal


def test_probe_im_lesemodus(toml, firmen_db, tmp_path):
    cfg = lade_konfig(toml)
    repo = Repository.aus_konfig(cfg)
    assert repo.nur_lesen and repo.getrennt
    repo.init_rx_tabellen()
    st = StammdatenRepo(repo.rx_engine, cfg.label_ordner)
    st.init_tabellen()
    d = st.speichere_drucker(None, name="Zebra Halle", art="netzwerk", host="192.0.2.1")   # darf nicht drucken
    abt = st.speichere_abteilung(None, name="Extrusion")
    ber = st.speichere_bereich(None, name="RAM", abteilung_id=abt, drucker_id=d)
    st.speichere_anlage("EX1", name="Extruder 1", bereich_id=ber, pruefungen=["Flachzug"], neu=True)

    p = probe_anlegen(cfg, repo, st, anlage="EX1", teilenummer="T-FRR", material="EPDM70", verfahren="RAM-Ex",
                      charge="C1")
    assert p.pid == "P1013029"                                   # nach der höchsten PID aus der Firmendatenbank
    assert p.labels == 1 and list(cfg.label_ordner.glob("*.zpl"))  # als Datei statt an den Netzwerkdrucker
    assert repo.probe("P1013029")["ANLAGE"] == "EX1"

    with pytest.raises(NurLesenFehler):
        repo.dsc_ablegen("P1013029", "kurve.txt", b"x")
    export = schreibe_export(tmp_path / "flach.xlsx", flach_param(), FLACH_KOPF, flach_zeilen())
    erg = TransferService(cfg, repo, Mailer(cfg.mail)).verarbeite(export, "17469")
    assert erg.ergebnis.value == "fehler" and "Lesemodus" in erg.meldung
    with repo.engine.connect() as c:
        assert c.execute(sa.text("SELECT COUNT(*) FROM Messungen_Material")).scalar() == 1


def test_weboberflaeche_zeigt_lesemodus(toml):
    assert main(["--config", str(toml), "db-init"]) == 0
    cfg = lade_konfig(toml)
    repo = Repository.aus_konfig(cfg)
    st = StammdatenRepo(repo.rx_engine, cfg.label_ordner)
    c = TestClient(create_app(cfg, repo, st))
    seite = c.get("/halle").text
    assert 'class="nav-lesemodus"' in seite
    assert c.get("/health").json() == {"status": "ok"}


def test_eigene_ramex_datenbank(tmp_path):
    """[datenbank] rx_url: RX_-Tabellen in eigener Datenbank (z. B. EKTB_RAM), Materialdatenbank bleibt unverändert."""
    import sqlalchemy as sa
    from types import SimpleNamespace
    from ramex.db import Repository
    from ramex.db_check import db_check
    cfg = SimpleNamespace(db_url=f"sqlite:///{tmp_path / 'mat.db'}", rx_db_url=f"sqlite:///{tmp_path / 'ram.db'}",
                          pid_sequenz="dbo.RX_ProbeID_Seq", lesemodus=False)
    repo = Repository.aus_konfig(cfg)
    assert repo.getrennt and not repo.nur_lesen
    with repo.engine.begin() as c:
        c.exec_driver_sql("CREATE TABLE Messungen_Material (ID INTEGER PRIMARY KEY, PROBEID VARCHAR(20))")
        c.exec_driver_sql("INSERT INTO Messungen_Material (PROBEID) VALUES ('P1013020')")
    b = db_check({"materialdatenbank": repo.engine, "ramex": repo.rx_engine})
    assert any(s == "FEHLT" and "[ramex] RX_-Tabellen fehlen" in t for s, t in b.zeilen)
    repo.init_rx_tabellen()
    with repo.rx_transaktion() as c:
        assert repo.naechste_pid(c) == "P1013021"                    # schließt an Materialdatenbank an
    assert "RX_Probe" not in sa.inspect(repo.engine).get_table_names()
    from ramex import db
    from ramex.db_check import rx_tabellennamen
    db.metadata.create_all(repo.rx_engine, tables=[db.metadata.tables[t] for t in rx_tabellennamen()])  # = SQL-Skript
    b = db_check({"materialdatenbank": repo.engine, "ramex": repo.rx_engine})
    assert not any("RX_-Tabellen fehlen" in t for _, t in b.zeilen)
