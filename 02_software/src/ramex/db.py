"""Datenbankzugriff (MSSQL über SQLAlchemy/pyodbc).

Unterschiede zum VBA:
  * Alle Werte als gebundene Parameter – keine zusammengesetzten SQL-Strings (SQL-Injection,
    Abstürze bei Apostroph in der Bemerkung).
  * Ein Transfer = eine Transaktion. Entweder alles ist gespeichert oder nichts.
  * Proben-IDs aus einer SQL-SEQUENCE statt "letzte ID + 1" (keine Doppelvergabe bei parallelem Zugriff).
  * Bestehende Tabellen (Messungen_*, Stamm_*, *SpecLog) werden nur so beschrieben wie bisher,
    damit der DataViewer unverändert weiterläuft. Neue Tabellen tragen das Präfix RX_.
"""
from __future__ import annotations

import datetime as dt
import re
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator, Mapping

import sqlalchemy as sa
from sqlalchemy.engine import Connection, Engine

metadata = sa.MetaData()

def synonyme(engine: Engine) -> dict[str, str]:
    """MSSQL-Synonyme der Datenbank: kleingeschriebener Name -> Ziel (z. B. rx_probe -> [EKTB_Materialdatenbank].[dbo].[ProbenID])."""
    if engine.dialect.name != "mssql":
        return {}
    with engine.connect() as c:
        return {r[0].lower(): r[1] for r in c.execute(sa.text("SELECT name, base_object_name FROM sys.synonyms"))}


RX_PROBE = sa.Table(
    "RX_Probe", metadata,
    sa.Column("PROBEID", sa.String(20), primary_key=True),
    sa.Column("ERSTELLT_AM", sa.DateTime, nullable=False, server_default=sa.func.current_timestamp()),
    sa.Column("ERSTELLT_VON", sa.Unicode(100)),
    sa.Column("QUELLE", sa.String(20), nullable=False),          # 'label' | 'transfer'
    sa.Column("ANLAGE", sa.Unicode(50)),
    sa.Column("TEILENUMMER", sa.Unicode(50)),
    sa.Column("MATERIAL", sa.Unicode(100)),
    sa.Column("VERFAHREN", sa.Unicode(50)),
    sa.Column("CHARGE", sa.Unicode(50)),
    sa.Column("AUFTRAG", sa.Unicode(50)),
    # In der Datenbank heißt die Spalte BEARBEITUNGSSTATUS (Tabelle ProbenID in der Materialdatenbank),
    # im Code weiter STATUS. Werte: angelegt | in_pruefung | frei | gesperrt
    sa.Column("BEARBEITUNGSSTATUS", sa.Unicode(30), nullable=False, key="STATUS"),
)
# Für SELECTs: Ergebnis-Schlüssel = Name im Code (STATUS statt BEARBEITUNGSSTATUS)
def setze_proben_tabelle(voll: str) -> None:
    """RX_PROBE auf eine Tabelle in einer anderen Datenbank lenken, z. B. "EKTB_Materialdatenbank_TEST.dbo.ProbenID".

    Nur für SQL Server (dreiteiliger Name). Ersetzt das Synonym dbo.RX_Probe, damit Test/Produktiv per
    ramex.toml umschaltbar ist. Leer = zurück auf RX_Probe.
    """
    teile = [t.strip("[] ") for t in voll.split(".")] if voll.strip() else []
    if teile and (len(teile) != 3 or not all(teile)):
        raise ValueError(f"proben_tabelle muss Datenbank.Schema.Tabelle sein, nicht {voll!r}")
    RX_PROBE.name, RX_PROBE.schema = (teile[2], f"{teile[0]}.{teile[1]}") if teile else ("RX_Probe", None)
    RX_PROBE.fullname = f"{RX_PROBE.schema}.{RX_PROBE.name}" if RX_PROBE.schema else RX_PROBE.name


# Bearbeitungsstatus einer Probe (so steht er in der Datenbank)
PROBE_ANGELEGT, PROBE_IN_PRUEFUNG, PROBE_FREI, PROBE_GESPERRT = "Angelegt", "In Prüfung", "Frei", "Gesperrt"

# RX_Probe.ANLAGE enthält die Maschinennummer (z. B. 17469); im Code wird mit dem Anlagen-Kürzel (EX1) gearbeitet.
# Ältere Zeilen mit Kürzel werden weiter verstanden.
_RXA = sa.table("RX_Anlage", sa.column("KEY"), sa.column("MASCHINENNR"))


def anlage_ist(spalte: Any, key: str) -> Any:
    """Bedingung: Spalte enthält das Kürzel oder die Maschinennummer dieser Anlage."""
    return sa.or_(spalte == key, spalte.in_(sa.select(_RXA.c.MASCHINENNR).where(
        _RXA.c.KEY == key, _RXA.c.MASCHINENNR.is_not(None), _RXA.c.MASCHINENNR != "")))


def anlage_als_key(spalte: Any) -> Any:
    """Maschinennummer -> Anlagen-Kürzel (für Anzeige und Verknüpfungen); unbekannte Werte bleiben, wie sie sind."""
    key = (sa.select(_RXA.c.KEY).where(_RXA.c.MASCHINENNR == spalte, _RXA.c.MASCHINENNR != "")
           .order_by(_RXA.c.KEY).limit(1).scalar_subquery())
    return sa.func.coalesce(key, spalte)


# Für SELECTs: Ergebnis-Schlüssel = Name im Code (STATUS statt BEARBEITUNGSSTATUS, ANLAGE als Kürzel)
PROBE_SPALTEN = [anlage_als_key(c).label("ANLAGE") if c.key == "ANLAGE" else c.label(c.key) for c in RX_PROBE.c]

RX_PRUEFAUFTRAG = sa.Table(
    "RX_Pruefauftrag", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("PROBEID", sa.String(20), sa.ForeignKey("RX_Probe.PROBEID"), nullable=False),
    sa.Column("PRUEFMETHODE", sa.Unicode(40), nullable=False),
    sa.Column("STATUS", sa.Unicode(30), nullable=False),           # offen | wartet_auf_werte | io | nio
    sa.Column("ANGELEGT_AM", sa.DateTime, nullable=False, server_default=sa.func.current_timestamp()),
    sa.Column("ERLEDIGT_AM", sa.DateTime),
    sa.Column("MASCHINE", sa.Unicode(20)),
    sa.Column("MELDUNG", sa.Unicode(2000)),
    sa.UniqueConstraint("PROBEID", "PRUEFMETHODE", name="UQ_RX_Pruefauftrag"),
)

RX_TRANSFER = sa.Table(
    "RX_Transfer", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("ZEITPUNKT", sa.DateTime, nullable=False, server_default=sa.func.current_timestamp()),
    sa.Column("DATEINAME", sa.Unicode(260), nullable=False),
    sa.Column("DATEI_HASH", sa.String(64), nullable=False, index=True),
    sa.Column("PROBEID", sa.String(20)),
    sa.Column("PRUEFMETHODE", sa.Unicode(40)),
    sa.Column("MASCHINE", sa.Unicode(20)),
    sa.Column("ERGEBNIS", sa.String(30), nullable=False),
    sa.Column("MELDUNG", sa.Unicode(4000)),
)

RX_LABELDRUCK = sa.Table(
    "RX_Labeldruck", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("ZEITPUNKT", sa.DateTime, nullable=False, server_default=sa.func.current_timestamp()),
    sa.Column("PROBEID", sa.String(20), nullable=False),
    sa.Column("PRUEFMETHODE", sa.Unicode(40)),
    sa.Column("ANZAHL", sa.Integer, nullable=False),
    sa.Column("DRUCKER", sa.Unicode(50)),
    sa.Column("BENUTZER", sa.Unicode(100)),
)

# Nur für Nicht-MSSQL (Tests mit SQLite). Auf MSSQL wird die SEQUENCE verwendet.
RX_PID_ZAEHLER = sa.Table(
    "RX_PidZaehler", metadata,
    sa.Column("NAME", sa.String(30), primary_key=True),
    sa.Column("WERT", sa.Integer, nullable=False),
)

ERFOLGREICH = ("io", "nio", "teil_io")


class NurLesenFehler(RuntimeError):
    """Lesemodus: In die Firmendatenbanken darf nicht geschrieben werden."""


# Erlaubt sind nur lesende Anweisungen (Kommentare am Anfang werden übersprungen).
_LESEND = re.compile(r"^\s*(?:(?:--[^\n]*(?:\n|$)|/\*.*?\*/)\s*)*(SELECT|WITH|SET|PRAGMA)\b", re.I | re.S)


def schreibschutz(engine: Engine, name: str = "") -> Engine:
    """Sperrt alle schreibenden SQL-Anweisungen auf dieser Verbindung (INSERT, UPDATE, CREATE, EXEC …).

    Zweite Absicherung neben einem Login, das nur lesen darf: Selbst wenn RAMEX versehentlich schreiben will,
    geht keine Anweisung an den Server."""
    ziel = name or (engine.url.database or "Datenbank")

    @sa.event.listens_for(engine, "before_cursor_execute")
    def _pruefen(conn, cursor, statement, parameters, context, executemany):  # noqa: ANN001
        if not _LESEND.match(statement or ""):
            erstes = (statement or "").strip().split(None, 1)[0:1]
            raise NurLesenFehler(f"Lesemodus: {erstes[0].upper() if erstes else 'Anweisung'} auf {ziel} "
                                 "gesperrt – RAMEX liest die Firmendatenbanken nur.")
    engine._ramex_nur_lesen = True  # type: ignore[attr-defined]
    return engine


def ist_schreibgeschuetzt(engine: Engine | None) -> bool:
    return bool(getattr(engine, "_ramex_nur_lesen", False))


def _tab(name: str, spalten: list[str]) -> sa.TableClause:
    return sa.table(name, *[sa.column(s) for s in spalten])


def erzeuge_engine(url: str) -> Engine:
    kwargs: dict[str, Any] = {"pool_pre_ping": True}
    if url.startswith("mssql"):
        kwargs["fast_executemany"] = True
    return sa.create_engine(url, **kwargs)


class Repository:
    """engine = Materialdatenbank (Messungen_*, Stamm_*, *SpecLog, DSC).
    rx_engine = Ort der neuen RX_-Tabellen: dieselbe Datenbank, eine eigene (z. B. EKTB_RAM, `[datenbank] rx_url`)
    oder im Lesemodus eine lokale SQLite-Datei (dann ist `engine` schreibgeschützt)."""

    def __init__(self, engine: Engine, pid_sequenz: str = "dbo.RX_ProbeID_Seq", rx_engine: Engine | None = None):
        self.engine = engine
        self.rx_engine = rx_engine or engine
        self.pid_sequenz = pid_sequenz

    @classmethod
    def aus_url(cls, url: str, pid_sequenz: str = "dbo.RX_ProbeID_Seq") -> "Repository":
        return cls(erzeuge_engine(url), pid_sequenz)

    @classmethod
    def aus_konfig(cls, cfg: Any) -> "Repository":
        rx_url = getattr(cfg, "rx_db_url", "")
        if not cfg.lesemodus and getattr(cfg, "proben_tabelle", "") and cfg.db_url.startswith("mssql"):
            setze_proben_tabelle(cfg.proben_tabelle)
        if not cfg.lesemodus:
            if rx_url:                         # RX_-Tabellen in eigener Datenbank (z. B. EKTB_RAM)
                return cls(erzeuge_engine(cfg.db_url), cfg.pid_sequenz, rx_engine=erzeuge_engine(rx_url))
            return cls.aus_url(cfg.db_url, cfg.pid_sequenz)
        Path(cfg.lokal_datei).parent.mkdir(parents=True, exist_ok=True)
        return cls(schreibschutz(erzeuge_engine(cfg.db_url), "Materialdatenbank"), cfg.pid_sequenz,
                   rx_engine=sa.create_engine(f"sqlite:///{cfg.lokal_datei}"))

    @property
    def nur_lesen(self) -> bool:
        return ist_schreibgeschuetzt(self.engine)

    @property
    def getrennt(self) -> bool:
        return self.rx_engine is not self.engine

    @property
    def ist_mssql(self) -> bool:
        """Bezieht sich auf die RX_-Tabellen (PID aus SEQUENCE oder Zählertabelle)."""
        return self.rx_engine.dialect.name == "mssql"

    @contextmanager
    def transaktion(self) -> Iterator[Connection]:
        """Transaktion auf der Materialdatenbank (im Normalbetrieb liegen dort auch die RX_-Tabellen)."""
        with self.engine.begin() as conn:
            yield conn

    @contextmanager
    def rx_transaktion(self) -> Iterator[Connection]:
        """Transaktion nur für RX_-Tabellen."""
        with self.rx_engine.begin() as conn:
            yield conn

    @contextmanager
    def beide_transaktionen(self) -> Iterator[tuple[Connection, Connection]]:
        """(Materialdatenbank, RX_-Tabellen). Liegt beides in einer Datenbank, ist es eine Transaktion.
        Getrennt: erst wird die Materialdatenbank bestätigt, dann die RX_-Tabellen; scheitert die
        Materialdatenbank, wird auch in den RX_-Tabellen nichts gespeichert."""
        if not self.getrennt:
            with self.engine.begin() as c:
                yield c, c
            return
        with self.rx_engine.begin() as rc, self.engine.begin() as mc:
            yield mc, rc

    def init_rx_tabellen(self, pid_start: int | None = None) -> None:
        """Legt die neuen RX_-Tabellen (und auf MSSQL die PID-Sequenz) an. Bestehende Tabellen bleiben unberührt."""
        # RX_Probe kann auf MSSQL ein Synonym auf eine Tabelle in einer anderen Datenbank sein
        # (z. B. EKTB_Materialdatenbank.dbo.ProbenID) – dann nicht anlegen.
        probe = [] if RX_PROBE.schema or synonyme(self.rx_engine).get("rx_probe") else [RX_PROBE]
        metadata.create_all(self.rx_engine, tables=[*probe, RX_PRUEFAUFTRAG, RX_TRANSFER, RX_LABELDRUCK,
                                                 *( [] if self.ist_mssql else [RX_PID_ZAEHLER])])
        start = pid_start or (self._hoechste_legacy_pid() + 1)
        with self.rx_transaktion() as c:
            if self.ist_mssql:
                existiert = c.execute(sa.text("SELECT 1 FROM sys.sequences WHERE name = :n"),
                                      {"n": self.pid_sequenz.split(".")[-1]}).first()
                if not existiert:
                    c.exec_driver_sql(f"CREATE SEQUENCE {self.pid_sequenz} AS INT START WITH {int(start)} INCREMENT BY 1")
            elif not c.execute(sa.select(RX_PID_ZAEHLER).where(RX_PID_ZAEHLER.c.NAME == "PROBEID")).first():
                c.execute(RX_PID_ZAEHLER.insert().values(NAME="PROBEID", WERT=start - 1))

    # ------------------------------------------------------------------ Lesen
    def _eine_zeile(self, sql: str, **params: Any) -> dict[str, Any] | None:
        with self.engine.connect() as c:
            row = c.execute(sa.text(sql), params).mappings().first()
            return dict(row) if row else None

    def material_spec(self, material: str, verfahren: str) -> dict[str, Any] | None:
        return self._eine_zeile("SELECT * FROM Stamm_Material WHERE MATERIAL = :m AND PROCESS = :p",
                                m=material, p=verfahren)

    def teil_stamm(self, teilenummer: str) -> dict[str, Any] | None:
        if not teilenummer:
            return None
        return self._eine_zeile("SELECT * FROM Stamm_Teilenummer WHERE Teilenummer = :t", t=teilenummer)

    def material_zu_teil(self, teilenummer: str) -> str:
        """Material der letzten Messung bzw. Probe dieser Teilenummer ('' wenn unbekannt)."""
        if not teilenummer:
            return ""
        mm = _tab("Messungen_Material", ["ID", "TEILENUMMER", "MATERIAL"])
        try:
            with self.engine.connect() as c:
                m = c.execute(sa.select(mm.c.MATERIAL).where(mm.c.TEILENUMMER == teilenummer, mm.c.MATERIAL.is_not(None),
                                                             mm.c.MATERIAL != "")
                              .order_by(mm.c.ID.desc()).limit(1)).scalar()
        except Exception:
            m = None
        if not m:
            with self.rx_engine.connect() as c:
                m = c.execute(sa.select(RX_PROBE.c.MATERIAL).where(RX_PROBE.c.TEILENUMMER == teilenummer,
                                                                   RX_PROBE.c.MATERIAL.is_not(None),
                                                                   RX_PROBE.c.MATERIAL != "")
                              .order_by(RX_PROBE.c.ERSTELLT_AM.desc()).limit(1)).scalar()
        return str(m or "").strip()

    def probe_kopf(self, pid: str) -> dict[str, Any] | None:
        """Kopfdaten der Probe aus dem Flachzug (VBA CHECK_ProbenID)."""
        mm = _tab("Messungen_Material", ["ID", "PROBEID", "DATUM", "AUFTRAG", "MATERIAL", "CHARGE",
                                         "TEILENUMMER", "VERFAHREN"])
        q = (sa.select(mm.c.DATUM, mm.c.AUFTRAG, mm.c.MATERIAL, mm.c.CHARGE, mm.c.TEILENUMMER, mm.c.VERFAHREN)
             .where(mm.c.PROBEID == pid).order_by(mm.c.ID.desc()).limit(1))
        with self.engine.connect() as c:
            row = c.execute(q).mappings().first()
            return dict(row) if row else None

    def _existiert(self, tabelle: str, pid: str, methode: str | None = None) -> bool:
        t = _tab(tabelle, ["PROBEID", "PRUEFMETHODE"])
        q = sa.select(sa.literal(1)).select_from(t).where(t.c.PROBEID == pid)
        if methode:
            q = q.where(t.c.PRUEFMETHODE == methode)
        with self.engine.connect() as c:
            return c.execute(q.limit(1)).first() is not None

    def hat_flachzug(self, pid: str) -> bool:
        return self._existiert("Messungen_Material", pid)

    def hat_ringzug(self, pid: str) -> bool:
        return self._existiert("Messungen_Ring", pid, "Ringzug")

    def hat_rueck(self, pid: str) -> bool:
        return self._existiert("Messungen_Rueck", pid, "Rückstellverhalten")

    def gesperrte_nester(self, pid: str) -> set[int]:
        mm = _tab("Messungen_Material", ["PROBEID", "NEST", "STATUS"])
        with self.engine.connect() as c:
            rows = c.execute(sa.select(mm.c.NEST).where(mm.c.PROBEID == pid, mm.c.STATUS == "Gesperrt")).all()
        out = set()
        for (n,) in rows:
            try:
                out.add(int(float(str(n).replace(",", ".").rstrip("*"))))
            except ValueError:
                pass
        return out

    def probe(self, pid: str) -> dict[str, Any] | None:
        with self.rx_engine.connect() as c:
            row = c.execute(sa.select(*PROBE_SPALTEN).select_from(RX_PROBE).where(RX_PROBE.c.PROBEID == pid)).mappings().first()
            return dict(row) if row else None

    def pruefauftraege(self, pid: str) -> list[dict[str, Any]]:
        with self.rx_engine.connect() as c:
            return [dict(r) for r in c.execute(
                sa.select(RX_PRUEFAUFTRAG).where(RX_PRUEFAUFTRAG.c.PROBEID == pid)
                .order_by(RX_PRUEFAUFTRAG.c.ID)).mappings()]

    def offene_pruefauftraege(self, anlage: str | None = None) -> list[dict[str, Any]]:
        q = (sa.select(RX_PRUEFAUFTRAG.c.PROBEID, RX_PRUEFAUFTRAG.c.PRUEFMETHODE, RX_PRUEFAUFTRAG.c.STATUS,
                       RX_PRUEFAUFTRAG.c.ANGELEGT_AM, anlage_als_key(RX_PROBE.c.ANLAGE).label("ANLAGE"),
                       RX_PROBE.c.TEILENUMMER,
                       RX_PROBE.c.CHARGE, RX_PROBE.c.MATERIAL)
             .join_from(RX_PRUEFAUFTRAG, RX_PROBE)
             .where(RX_PRUEFAUFTRAG.c.STATUS.in_(("offen", "wartet_auf_werte")))
             .order_by(RX_PRUEFAUFTRAG.c.ANGELEGT_AM))
        if anlage:
            q = q.where(anlage_ist(RX_PROBE.c.ANLAGE, anlage))
        with self.rx_engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]

    def letzte_probe(self, anlage: str) -> dict[str, Any] | None:
        """Für Vorbelegung des Formulars: zuletzt an dieser Anlage angelegte Probe."""
        with self.rx_engine.connect() as c:
            row = c.execute(sa.select(*PROBE_SPALTEN).select_from(RX_PROBE).where(anlage_ist(RX_PROBE.c.ANLAGE, anlage))
                            .order_by(RX_PROBE.c.ERSTELLT_AM.desc(), RX_PROBE.c.PROBEID.desc()).limit(1)).mappings().first()
            return dict(row) if row else None

    def offene_je_anlage(self) -> dict[str, int]:
        q = (sa.select(RX_PROBE.c.ANLAGE, sa.func.count())
             .join_from(RX_PRUEFAUFTRAG, RX_PROBE)
             .where(RX_PRUEFAUFTRAG.c.STATUS.in_(("offen", "wartet_auf_werte")))
             .group_by(RX_PROBE.c.ANLAGE))
        with self.rx_engine.connect() as c:          # SQL Server: keine Unterabfrage im GROUP BY -> in Python
            nr_zu_key: dict[str, str] = {}
            for key, nr in c.execute(sa.select(_RXA.c.KEY, _RXA.c.MASCHINENNR).order_by(_RXA.c.KEY.desc())).all():
                if nr:
                    nr_zu_key[str(nr)] = key
            out: dict[str, int] = {}
            for a, n in c.execute(q).all():
                k = nr_zu_key.get(a or "", a or "")
                out[k] = out.get(k, 0) + n
            return out

    def suche_proben(self, text: str = "", anlage: str | None = None, limit: int = 50, *,
                     von: Any = None, bis: Any = None, status: list[str] | None = None,
                     material: str = "") -> list[dict[str, Any]]:
        """Freitext über Proben-ID, Charge, Teilenummer, Auftrag, Material und Anlage (Kürzel oder
        Maschinennummer); dazu Filter Anlage, Material, Zeitraum (angelegt von/bis) und Status."""
        q = sa.select(*PROBE_SPALTEN).select_from(RX_PROBE).order_by(RX_PROBE.c.ERSTELLT_AM.desc(), RX_PROBE.c.PROBEID.desc()).limit(limit)
        if text:
            muster = f"%{text.strip()}%"
            q = q.where(sa.or_(RX_PROBE.c.PROBEID.ilike(muster), RX_PROBE.c.CHARGE.ilike(muster),
                               RX_PROBE.c.TEILENUMMER.ilike(muster), RX_PROBE.c.AUFTRAG.ilike(muster),
                               RX_PROBE.c.MATERIAL.ilike(muster), RX_PROBE.c.ANLAGE.ilike(muster),
                               anlage_ist(RX_PROBE.c.ANLAGE, text.strip().upper())))
        if anlage:
            q = q.where(anlage_ist(RX_PROBE.c.ANLAGE, anlage))
        if material:
            q = q.where(RX_PROBE.c.MATERIAL.ilike(f"%{material.strip()}%"))
        if von is not None:
            q = q.where(RX_PROBE.c.ERSTELLT_AM >= von)
        if bis is not None:
            q = q.where(RX_PROBE.c.ERSTELLT_AM < bis)
        if status:
            q = q.where(RX_PROBE.c.STATUS.in_(status))
        with self.rx_engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]

    def labeldrucke(self, pid: str) -> list[dict[str, Any]]:
        with self.rx_engine.connect() as c:
            return [dict(r) for r in c.execute(sa.select(RX_LABELDRUCK).where(RX_LABELDRUCK.c.PROBEID == pid)
                                               .order_by(RX_LABELDRUCK.c.ID)).mappings()]

    def bereits_uebertragen(self, datei_hash: str) -> bool:
        with self.rx_engine.connect() as c:
            return c.execute(sa.select(RX_TRANSFER.c.ID).where(
                RX_TRANSFER.c.DATEI_HASH == datei_hash, RX_TRANSFER.c.ERGEBNIS.in_(ERFOLGREICH)).limit(1)
            ).first() is not None

    def _hoechste_legacy_pid(self) -> int:
        mm = _tab("Messungen_Material", ["PROBEID"])
        with self.engine.connect() as c:
            werte = [r[0] for r in c.execute(sa.select(mm.c.PROBEID).where(mm.c.PROBEID.like("P%"))).all()]
        nums = [int(w[1:]) for w in werte if w and w[1:].isdigit()]
        return max(nums, default=0)

    # ------------------------------------------------------------------ Schreiben
    def naechste_pid(self, c: Connection) -> str:
        for _ in range(1000):
            if self.ist_mssql:
                n = c.execute(sa.text(f"SELECT NEXT VALUE FOR {self.pid_sequenz}")).scalar_one()
            else:
                c.execute(RX_PID_ZAEHLER.update().where(RX_PID_ZAEHLER.c.NAME == "PROBEID")
                          .values(WERT=RX_PID_ZAEHLER.c.WERT + 1))
                n = c.execute(sa.select(RX_PID_ZAEHLER.c.WERT).where(RX_PID_ZAEHLER.c.NAME == "PROBEID")).scalar_one()
            pid = f"P{int(n):07d}"
            # Schutz, solange noch das alte VBA parallel IDs vergibt
            belegt = self._legacy_pid_belegt(c, pid)
            belegt = belegt or c.execute(sa.select(RX_PROBE.c.PROBEID).where(RX_PROBE.c.PROBEID == pid)).first()
            if not belegt:
                return pid
        raise RuntimeError("Keine freie Proben-ID gefunden – PID-Sequenz prüfen")

    def _legacy_pid_belegt(self, c: Connection, pid: str) -> bool:
        mm = _tab("Messungen_Material", ["PROBEID"])
        q = sa.select(sa.literal(1)).select_from(mm).where(mm.c.PROBEID == pid).limit(1)
        if not self.getrennt:
            return c.execute(q).first() is not None
        with self.engine.connect() as lc:
            return lc.execute(q).first() is not None

    def probe_existiert(self, c: Connection, pid: str) -> bool:
        return c.execute(sa.select(RX_PROBE.c.PROBEID).where(RX_PROBE.c.PROBEID == pid)).first() is not None

    def lege_probe_an(self, c: Connection, pid: str, quelle: str, **felder: Any) -> None:
        c.execute(RX_PROBE.insert().values(PROBEID=pid, QUELLE=quelle, STATUS=felder.pop("STATUS", PROBE_ANGELEGT),
                                           **felder))

    def lege_pruefauftraege_an(self, c: Connection, pid: str, methoden: list[str]) -> None:
        vorhanden = {r[0] for r in c.execute(sa.select(RX_PRUEFAUFTRAG.c.PRUEFMETHODE)
                                             .where(RX_PRUEFAUFTRAG.c.PROBEID == pid)).all()}
        for m in methoden:
            if m not in vorhanden:
                c.execute(RX_PRUEFAUFTRAG.insert().values(PROBEID=pid, PRUEFMETHODE=m, STATUS="offen"))

    def setze_pruefauftrag(self, c: Connection, pid: str, methode: str, status: str,
                           maschine: str | None = None, meldung: str | None = None) -> None:
        self.lege_pruefauftraege_an(c, pid, [methode])
        werte: dict[str, Any] = {"STATUS": status, "MASCHINE": maschine, "MELDUNG": (meldung or "")[:2000]}
        if status in ("io", "nio"):
            werte["ERLEDIGT_AM"] = sa.func.current_timestamp()
        c.execute(RX_PRUEFAUFTRAG.update().where(RX_PRUEFAUFTRAG.c.PROBEID == pid,
                                                 RX_PRUEFAUFTRAG.c.PRUEFMETHODE == methode).values(**werte))

    def setze_probe_status(self, c: Connection, pid: str, status: str) -> None:
        c.execute(RX_PROBE.update().where(RX_PROBE.c.PROBEID == pid).values(STATUS=status))

    def fuege_messungen_ein(self, c: Connection, tabelle: str, zeilen: list[dict[str, Any]]) -> None:
        if not zeilen:
            return
        spalten = sorted({k for z in zeilen for k in z})
        t = _tab(tabelle, spalten)
        c.execute(t.insert(), [{s: z.get(s) for s in spalten} for z in zeilen])

    def setze_status(self, c: Connection, pid: str, status: str, gesperrte_nester: set[int]) -> None:
        """VBA: erst alle Zeilen der Probe auf Status, dann gesperrte Nester auf 'Gesperrt'."""
        mm = _tab("Messungen_Material", ["PROBEID", "NEST", "STATUS"])
        c.execute(mm.update().where(mm.c.PROBEID == pid).values(STATUS=status))
        for n in sorted(gesperrte_nester):
            c.execute(mm.update().where(mm.c.PROBEID == pid, mm.c.NEST == str(n)).values(STATUS="Gesperrt"))

    def material_spec_log(self, c: Connection, pid: str, werte: Mapping[str, Any]) -> None:
        t = _tab("MaterialSpecLog", ["PROBEID", "DATUM", *werte])
        c.execute(t.insert().values({"PROBEID": pid, "DATUM": sa.func.current_timestamp(), **werte}))

    def teil_spec_log(self, c: Connection, pid: str, datum_spalte: str, werte: Mapping[str, Any]) -> None:
        """Upsert – das VBA hat bei FL+RI-Teilen (ohne RÜ) nie eine Zeile angelegt, das UPDATE lief ins Leere."""
        t = _tab("TeilenummerSpecLog", ["PROBEID", datum_spalte, *werte])
        if not c.execute(sa.select(t.c.PROBEID).where(t.c.PROBEID == pid).limit(1)).first():
            c.execute(t.insert().values(PROBEID=pid))
        c.execute(t.update().where(t.c.PROBEID == pid)
                  .values({datum_spalte: sa.func.current_timestamp(), **werte}))

    def transfer_log(self, dateiname: str, datei_hash: str, ergebnis: str, meldung: str = "",
                     pid: str | None = None, methode: str | None = None, maschine: str | None = None) -> None:
        with self.rx_transaktion() as c:
            c.execute(RX_TRANSFER.insert().values(DATEINAME=dateiname[:260], DATEI_HASH=datei_hash, ERGEBNIS=ergebnis,
                                                  MELDUNG=meldung[:4000], PROBEID=pid, PRUEFMETHODE=methode,
                                                  MASCHINE=maschine))

    def label_log(self, c: Connection, pid: str, methode: str | None, anzahl: int, drucker: str, benutzer: str) -> None:
        c.execute(RX_LABELDRUCK.insert().values(PROBEID=pid, PRUEFMETHODE=methode, ANZAHL=anzahl,
                                                DRUCKER=drucker, BENUTZER=benutzer))

    def dsc_ablegen(self, pid: str, dateiname: str, inhalt: bytes) -> None:
        with self.transaktion() as c:
            c.execute(_tab("DSC", ["PROBEID", "fileName", "DSCFile", "Datum"]).insert().values(
                PROBEID=pid, fileName=dateiname, DSCFile=inhalt, Datum=dt.datetime.now().strftime("%d-%m-%Y")))
