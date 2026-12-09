"""Testumgebung: SQLite statt MSSQL, mit nachgebauten Alt-Tabellen (Spalten wie im VBA verwendet)."""
from __future__ import annotations

import os
import uuid
from pathlib import Path
from typing import Any

import openpyxl
import pytest
import sqlalchemy as sa

from ramex import kennwerte as kw
from ramex.benachrichtigung import Mailer
from ramex.config import Konfig, Mail
from ramex.db import Repository
from ramex.stammdaten import StammdatenRepo
from ramex.transfer import TransferService

KENNWERT_SPALTEN = [k.key for k in kw.KENNWERTE if k.key != "NEST"]
KOPF = ["PROBEID", "NEST", "NESTLFDNR", "TEILENUMMER", "AUFTRAG", "CHARGE", "PRUFER", "MASCHINE",
        "PRUEFKOERPER", "BEMERKUNG", "PROBENANNAHME"]


def _spec_spalten(gruppen) -> list[sa.Column]:
    return [sa.Column(g + s, sa.String(50)) for g in gruppen for s in ("", "MIN", "MAX", "SINGLEMIN")]


def legacy_schema(engine: sa.Engine) -> None:
    md = sa.MetaData()
    for name, extra in (("Messungen_Material", ["MATERIAL", "VERFAHREN", "STATUS"]),
                        ("Messungen_Ring", ["PRUEFMETHODE"]), ("Messungen_Rueck", ["PRUEFMETHODE"])):
        sa.Table(name, md, sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
                 sa.Column("DATUM", sa.DateTime),
                 *[sa.Column(c, sa.String(200)) for c in KOPF + extra + KENNWERT_SPALTEN])
    sa.Table("Stamm_Material", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("MATERIAL", sa.String),
             sa.Column("PROCESS", sa.String), *_spec_spalten(kw.MATERIAL_SPEC_LOG_GRUPPEN),
             *[sa.Column(f, sa.Boolean) for f in kw.MATERIAL_KOMBI_FLAGS])
    sa.Table("Stamm_Teilenummer", md, sa.Column("ID", sa.Integer, primary_key=True),
             sa.Column("Teilenummer", sa.String), sa.Column("KOMBI_FL_RI_RÜ", sa.Boolean),
             *_spec_spalten(kw.RING_SPEC_LOG_GRUPPEN + kw.RUECK_SPEC_LOG_GRUPPEN))
    sa.Table("MaterialSpecLog", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("PROBEID", sa.String),
             sa.Column("DATUM", sa.DateTime), *_spec_spalten(kw.MATERIAL_SPEC_LOG_GRUPPEN),
             *[sa.Column(f, sa.String) for f in kw.MATERIAL_KOMBI_FLAGS])
    sa.Table("TeilenummerSpecLog", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("PROBEID", sa.String),
             sa.Column("Datum_Ring", sa.DateTime), sa.Column("Datum_Rueck", sa.DateTime),
             *_spec_spalten(kw.RING_SPEC_LOG_GRUPPEN + kw.RUECK_SPEC_LOG_GRUPPEN))
    sa.Table("DSC", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("PROBEID", sa.String),
             sa.Column("fileName", sa.String), sa.Column("DSCFile", sa.LargeBinary), sa.Column("Datum", sa.String))
    md.create_all(engine)


def _none_spec(gruppen) -> dict[str, Any]:
    return {g: "None" for g in gruppen}


@pytest.fixture
def repo(tmp_path: Path) -> Repository:
    return baue_test_repo(tmp_path / "test.db")


# Optional gegen einen echten SQL Server testen (z. B. Docker):
#   RAMEX_TEST_MSSQL="mssql+pymssql://sa:<passwort>@localhost:14330" pytest
# Jede Test-Datenbank wird dort neu angelegt (Name zufällig).
MSSQL = os.environ.get("RAMEX_TEST_MSSQL", "")


def _test_engine(datei: Path) -> sa.Engine:
    if not MSSQL:
        return sa.create_engine(f"sqlite:///{datei}")
    name = "t_" + uuid.uuid4().hex[:12]
    with sa.create_engine(MSSQL + "/master", isolation_level="AUTOCOMMIT").connect() as c:
        c.exec_driver_sql(f"CREATE DATABASE [{name}]")
    return sa.create_engine(f"{MSSQL}/{name}")


def baue_test_repo(db_datei: Path, rx_datei: Path | None = None) -> Repository:
    """rx_datei: RX_-Tabellen in eigener Datenbank (wie EKTB_RAM neben der Materialdatenbank)."""
    engine = _test_engine(db_datei)
    legacy_schema(engine)
    r = Repository(engine, rx_engine=_test_engine(rx_datei) if rx_datei else None)
    if True:       # wie sql/001_rx_tabellen.sql: alle RX_-Tabellen (auf SQL Server legt RAMEX selbst keine an)
        from ramex import db
        from ramex.db_check import rx_tabellennamen
        db.metadata.create_all(r.rx_engine, tables=[db.metadata.tables[t] for t in rx_tabellennamen()])
    r.init_rx_tabellen(pid_start=1013029)
    with engine.begin() as c:
        mat = sa.table("Stamm_Material", *[sa.column(x) for x in
                                           ["MATERIAL", "PROCESS", *[g + s for g in kw.MATERIAL_SPEC_LOG_GRUPPEN
                                                                     for s in ("", "MIN", "MAX", "SINGLEMIN")],
                                            *kw.MATERIAL_KOMBI_FLAGS]])
        basis = _none_spec(kw.MATERIAL_SPEC_LOG_GRUPPEN)
        for zeile in [
            {**basis, "MATERIAL": "EPDM70", "PROCESS": "RAM-Ex",
             "DICHTE": "MN5", "DICHTEMIN": "1,1", "DICHTEMAX": "1,3",
             "ZUGFESTIGKEIT_LAENGS": "MN2", "ZUGFESTIGKEIT_LAENGSMIN": "10", "ZUGFESTIGKEIT_LAENGSMAX": "40",
             "BRUCHDEHNUNG_LAENGS": "MN3", "BRUCHDEHNUNG_LAENGSMIN": "200", "BRUCHDEHNUNG_LAENGSMAX": "900",
             "BRUCHDEHNUNG_LAENGSSINGLEMIN": "150", "KOMBI_SM_SB_LAENGS": False},
            {**basis, "MATERIAL": "PTFE-K", "PROCESS": "RAM-Ex",
             "ZUGFESTIGKEIT_LAENGS": "MN2", "ZUGFESTIGKEIT_LAENGSMIN": "10", "ZUGFESTIGKEIT_LAENGSMAX": "40",
             "KUGELDRUCK": "MN5", "KUGELDRUCKMIN": "10", "KUGELDRUCKMAX": "50"},
            {**basis, "MATERIAL": "MF-1", "PROCESS": "Moldflon",
             "ZUGFESTIGKEIT_LAENGS": "M1", "ZUGFESTIGKEIT_LAENGSMIN": "20", "ZUGFESTIGKEIT_LAENGSMAX": "40"},
        ]:
            c.execute(mat.insert().values(**zeile))
        teil = sa.table("Stamm_Teilenummer", *[sa.column(x) for x in
                                               ["Teilenummer", "KOMBI_FL_RI_RÜ",
                                                *[g + s for g in kw.RING_SPEC_LOG_GRUPPEN + kw.RUECK_SPEC_LOG_GRUPPEN
                                                  for s in ("", "MIN", "MAX", "SINGLEMIN")]]])
        tb = _none_spec(kw.RING_SPEC_LOG_GRUPPEN + kw.RUECK_SPEC_LOG_GRUPPEN)
        ring = {"ZUGFESTIGKEIT_RINGE": "MN2", "ZUGFESTIGKEIT_RINGEMIN": "5", "ZUGFESTIGKEIT_RINGEMAX": "50"}
        for zeile in [
            {**tb, **ring, "Teilenummer": "T-FRR", "KOMBI_FL_RI_RÜ": True,
             "FORCE4S": "MN2", "FORCE4SMIN": "1", "FORCE4SMAX": "100"},
            {**tb, **ring, "Teilenummer": "T-FR", "KOMBI_FL_RI_RÜ": False},
        ]:
            c.execute(teil.insert().values(**zeile))
    return r


@pytest.fixture
def cfg(tmp_path: Path, repo: Repository) -> Konfig:
    return Konfig(
        db_url="sqlite://", eingaenge=[], archiv=tmp_path / "archiv", fehler=tmp_path / "fehler",
        wartet=tmp_path / "wartet", log_ordner=tmp_path / "log",
        mail=Mail(backend="datei", ordner=tmp_path / "mails",
                  empfaenger={g: [f"{g}@example.invalid"] for g in
                              ("material_io", "material_nio", "moldflon_io", "moldflon_nio", "schlauch_nio",
                               "entwicklung", "labor")}),
        label_ordner=tmp_path / "labels",
    )


@pytest.fixture
def stamm(repo: Repository, tmp_path: Path) -> StammdatenRepo:
    return baue_stammdaten(repo, tmp_path / "labels")


def baue_stammdaten(repo: Repository, label_ordner: Path) -> StammdatenRepo:
    st = StammdatenRepo(repo.engine, label_ordner)
    st.init_tabellen()
    d = st.speichere_drucker(None, name="Testdrucker", art="datei")
    abt = st.speichere_abteilung(None, name="Extrusion")
    ber = st.speichere_bereich(None, name="RAM-Extrusion", abteilung_id=abt, drucker_id=d)
    st.speichere_anlage("EX1", name="Extruder 1", bereich_id=ber, pruefungen=["Flachzug"],
                        labels_pro_pruefung=2, neu=True)
    st.speichere_teil("T-FRR", material="EPDM70", verfahren="RAM-Ex", bereich_id=ber, neu=True)
    return st


@pytest.fixture
def service(cfg: Konfig, repo: Repository) -> TransferService:
    return TransferService(cfg, repo, Mailer(cfg.mail))


def schreibe_export(pfad: Path, parameter: dict[str, Any], kopf: list[str], zeilen: list[list[Any]]) -> Path:
    wb = openpyxl.Workbook()
    ps = wb.active
    ps.title = "Parameter serie"
    for k, v in parameter.items():
        ps.append([k, None, v])
    es = wb.create_sheet("Ergebnisse serie")
    es.append([None, *kopf])
    es.append([None, *["" for _ in kopf]])
    for i, z in enumerate(zeilen, 1):
        es.append([f"Probe {i}", *z])
    wb.save(pfad)
    return pfad


def flach_param(**extra: Any) -> dict[str, Any]:
    p = {"Auftrags-Nr.": "A-100", "Teile-Nr.": "T-NUR", "Werkstoff": "EPDM70", "Charge": "C1", "Prüfer": "MR",
         "Prüfmethode": "Flachzug", "Prüfkörper": "Flachzug gestanzt", "Verfahren": "RAM-Ex", "Bemerkung": "",
         "Probenherstellungsdatum": "20.11.2026"}
    p.update(extra)
    return p


FLACH_KOPF = ["Nest Nr.", "sM", "eB", "Dichte", "SO"]


def flach_zeilen(sm_nest2: float = 25.0) -> list[list[Any]]:
    # 2 Nester à 3 Proben, Dichte nur in der 1. Zeile je Nest (MN5)
    return [
        [1, 25.0, 500, 1.2, 9.42], [1, 26.0, 510, None, 9.42], [1, 24.5, 490, None, 9.42],
        [2, sm_nest2, 520, 1.21, 9.42], [2, sm_nest2, 505, None, 9.42], [2, sm_nest2, 515, None, 9.42],
    ]


def lk_schema(engine: sa.Engine) -> None:
    """Nachbau der von MAIN_RAM genutzten Tabellen in EKTB_Leistungskennwerte."""
    md = sa.MetaData()
    sa.Table("ZeitArchiv", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("Maschine", sa.String),
             sa.Column("Auftrag", sa.String), sa.Column("Teilenummer", sa.String), sa.Column("NIO", sa.String),
             sa.Column("PPlan", sa.String), sa.Column("Datum", sa.DateTime))
    sa.Table("Data", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("Maschine", sa.String),
             sa.Column("Auftrag", sa.String), sa.Column("Abteilung", sa.String), sa.Column("Teilenummer", sa.String),
             sa.Column("Charge", sa.String), sa.Column("UpdateTime", sa.DateTime),
             *[sa.Column(f"CPK_{i}", sa.String) for i in range(1, 31)])
    sa.Table("NioArchiv", md, sa.Column("ID", sa.Integer, primary_key=True), sa.Column("Auftrag", sa.String),
             sa.Column("Teilenummer", sa.String), sa.Column("Maschine", sa.String), sa.Column("Kommentar", sa.String),
             sa.Column("Datum", sa.DateTime), sa.Column("Massnahme", sa.String), sa.Column("Status", sa.String),
             sa.Column("Datum_Massnahme", sa.DateTime))
    sa.Table("Settings", md, sa.Column("id", sa.Integer, primary_key=True, autoincrement=False),
             *[sa.Column(f"EMAIL_NIO_INSEL{i}", sa.String) for i in range(1, 5)])
    sa.Table("EmailTable", md, sa.Column("ID", sa.Integer, primary_key=True, autoincrement=False), sa.Column("EmailTo", sa.String))
    sa.Table("RAMEX", md, sa.Column("Maschine", sa.String(50), primary_key=True), sa.Column("Stillstand", sa.Boolean))
    md.create_all(engine)


def lk_messung(engine: sa.Engine, maschine: str, auftrag: str, teil: Any, datum: Any, nio: str | None = None,
               abteilung: str = "Insel 4 RAM") -> None:
    with engine.begin() as c:
        c.execute(sa.text("INSERT INTO ZeitArchiv (Maschine, Auftrag, Teilenummer, NIO, Datum) "
                          "VALUES (:m, :a, :t, :n, :d)"), dict(m=maschine, a=auftrag, t=teil, n=nio, d=datum))
        if not c.execute(sa.text("SELECT 1 FROM Data WHERE Maschine=:m AND Auftrag=:a"),
                         dict(m=maschine, a=auftrag)).first():
            c.execute(sa.text("INSERT INTO Data (Maschine, Auftrag, Abteilung) VALUES (:m, :a, :ab)"),
                      dict(m=maschine, a=auftrag, ab=abteilung))


# Spalten von EKTB_SPC_Teilenummer.Data in der Reihenfolge, wie das VBA sie per Index liest
SPC_SPALTEN = (["ID", "Teilenummer", "Arbeitsgang", "Prüfart", "Bezeichnung", "Vorgang", "Komplett"]
               + [f"Merkmal{i}" for i in range(1, 31)]
               + ["QuadraXY", "TI_Variante", "TI_Verzeichnis", "TI_Datei", "TI_Code", "Insel", "X1", "X2", "X3",
                  "Transmission", "Pruefung100", "Raster"])

TEIL_RAM = {  # 1:1 aus 100660.xlsm (Blatt Data, Spalten J/O/T)
    "Teilenummer": "70054108", "Arbeitsgang": "RAM-Ex", "Prüfart": "ZP", "Bezeichnung": "S WKZ 8x2750 RU 71201 NG",
    "Vorgang": "1009", "Komplett": "0", "Insel": "4", "Transmission": "0", "Pruefung100": "0", "Raster": "0",
    "Merkmal1": "2|Außen Ø|12|7,3|7,9|7,3|0|0|0|+ 0,6|0|1|10|0|0",
    "Merkmal2": "2|Stundenleistung|1|3,0|5,9|0,1|0|0|0|± 2,9|0|1|20|3,3|2,7",
    "Merkmal3": "2|Biegeprüfung|12|1|1|1|0|0|0|0 = niO / 1 = iO|0|1|30|0|0",
}
TEIL_SPC = {
    "Teilenummer": "T-SPC", "Arbeitsgang": "CNC", "Prüfart": "ZP", "Bezeichnung": "Testteil SPC", "Vorgang": "0010",
    "Komplett": "1", "Insel": "1", "Transmission": "0", "Pruefung100": "0", "Raster": "0",
    "Merkmal1": "2|Durchmesser|3|10|10,5|9,5|1|60|5|± 0,5|0|1|10|10,3|9,7",
}


def spc_schema(engine: sa.Engine, teile=(TEIL_RAM, TEIL_SPC)) -> None:
    md = sa.MetaData()
    data = sa.Table("Data", md, *[sa.Column(n, sa.String, primary_key=(n == "ID")) for n in SPC_SPALTEN])
    komm = sa.Table("Kommentare", md, sa.Column("ID", sa.Integer, primary_key=True),
                    sa.Column("KommentESP", sa.String), sa.Column("Komment", sa.String))
    md.create_all(engine)
    with engine.begin() as c:
        for i, t in enumerate(teile, 1):
            c.execute(data.insert().values({n: t.get(n, "0") for n in SPC_SPALTEN} | {"ID": str(i)}))
        for k in ("Auftragsbezogene ESP", "Schichtbezogene ESP", "Werkzeugwechsel ESP", "Reparatur ESP",
                  "Stillstand ESP"):
            c.execute(komm.insert().values(KommentESP=k))


def messwerte_schema(engine: sa.Engine) -> None:
    md = sa.MetaData()
    sa.Table("Messwerte", md, sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
             *[sa.Column(n, sa.String) for n in ("Auftrag", "SAP_Merkmal", "SAP_Vorgang")],
             sa.Column("Datum", sa.DateTime),
             *[sa.Column(n, sa.String) for n in ("Teilenummer", "Maschine", "Charge", "Messwert", "KommentarESP",
                                                 "KommentarZeit", "Messfolge", "Messreihe")])
    md.create_all(engine)
