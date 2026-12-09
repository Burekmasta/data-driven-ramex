"""`ramex db-check`: prüft (nur lesend), ob die Firmendatenbanken so aufgebaut sind, wie der Code sie erwartet.

Erster Schritt auf dem Firmen-PC, bevor irgendetwas geschrieben wird. Ausgabe je Datenbank:
  OK     Tabelle/Spalte vorhanden
  FEHLT  wird vom Code benutzt, fehlt in der Datenbank -> vor dem Betrieb klären
  INFO   Hinweise (Dezimaltrennzeichen, Spaltenpositionen in EKTB_SPC_Teilenummer.Data, …)
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from . import kennwerte as kw

_KOPF_MAT = ["ID", "PROBEID", "DATUM", "TEILENUMMER", "AUFTRAG", "CHARGE", "PRUFER", "MASCHINE", "PRUEFKOERPER",
             "BEMERKUNG", "PROBENANNAHME"]


def _spec(gruppen: tuple[str, ...]) -> list[str]:
    return [g + s for g in gruppen for s in ("", "MAX", "SINGLEMIN")]   # ...MIN gibt es mit Tippfehler-Varianten


ERWARTET: dict[str, dict[str, list[str]]] = {
    "materialdatenbank": {
        "Messungen_Material": _KOPF_MAT + ["MATERIAL", "VERFAHREN", "STATUS", "NEST", "NESTLFDNR"],
        "Messungen_Ring": _KOPF_MAT + ["PRUEFMETHODE", "NEST", "NESTLFDNR"],
        "Messungen_Rueck": _KOPF_MAT + ["PRUEFMETHODE"],
        "Stamm_Material": ["MATERIAL", "PROCESS"] + _spec(kw.MATERIAL_SPEC_LOG_GRUPPEN) + list(kw.MATERIAL_KOMBI_FLAGS),
        "Stamm_Teilenummer": ["Teilenummer", "KOMBI_FL_RI_RÜ"] + _spec(kw.RING_SPEC_LOG_GRUPPEN + kw.RUECK_SPEC_LOG_GRUPPEN),
        "MaterialSpecLog": ["PROBEID", "DATUM"] + _spec(kw.MATERIAL_SPEC_LOG_GRUPPEN),
        "TeilenummerSpecLog": ["PROBEID", "Datum_Ring", "Datum_Rueck"] + _spec(kw.RING_SPEC_LOG_GRUPPEN),
        "DSC": ["PROBEID", "fileName", "DSCFile", "Datum"],
    },
    "leistungskennwerte": {
        "Data": ["Maschine", "Auftrag", "Teilenummer", "Charge", "Abteilung", "UpdateTime"]
                + [f"CPK_{i}" for i in range(1, 31)],
        "ZeitArchiv": ["ID", "Maschine", "Auftrag", "Teilenummer", "NIO", "PPlan", "Datum"],
        "NioArchiv": ["ID", "Auftrag", "Teilenummer", "Maschine", "Kommentar", "Datum", "Massnahme", "Status",
                      "Datum_Massnahme"],
        "Settings": ["id"] + [f"EMAIL_NIO_INSEL{i}" for i in range(1, 5)],
        "EmailTable": ["ID", "EmailTo"],
        "RAMEX": ["Maschine", "Stillstand"],
    },
    "spc": {
        "Data": ["Teilenummer", "Arbeitsgang", "Prüfart", "Insel"],
        "Kommentare": ["KommentESP"],
    },
    "messwerte": {
        "Messwerte": ["ID", "Auftrag", "SAP_Merkmal", "SAP_Vorgang", "Datum", "Teilenummer", "Maschine", "Charge",
                      "Messwert", "KommentarESP", "KommentarZeit", "Messfolge", "Messreihe"],
    },
}


@dataclass
class Bericht:
    zeilen: list[tuple[str, str]] = field(default_factory=list)   # (Stufe, Text)

    def add(self, stufe: str, text: str) -> None:
        self.zeilen.append((stufe, text))

    @property
    def fehler(self) -> int:
        return sum(1 for s, _ in self.zeilen if s == "FEHLT")

    def __str__(self) -> str:
        return "\n".join(f"{s:<6} {t}" for s, t in self.zeilen)


def pruefe_db(name: str, engine: Engine | None, bericht: Bericht, rx_hier: bool = True) -> None:
    if engine is None:
        bericht.add("INFO", f"[{name}] keine URL konfiguriert – übersprungen")
        return
    try:
        insp = sa.inspect(engine)
        tabellen = {t.lower(): t for t in insp.get_table_names()}
    except Exception as e:
        bericht.add("FEHLT", f"[{name}] keine Verbindung: {e}")
        return
    bericht.add("OK", f"[{name}] Verbindung ({engine.url.render_as_string(hide_password=True)})")
    for tabelle, spalten in ERWARTET[name].items():
        echt = tabellen.get(tabelle.lower())
        if echt is None:
            bericht.add("FEHLT", f"[{name}] Tabelle {tabelle}")
            continue
        vorhanden = {c["name"].lower() for c in insp.get_columns(echt)}
        fehlend = [s for s in spalten if s.lower() not in vorhanden]
        if fehlend:
            bericht.add("FEHLT", f"[{name}] {tabelle}: Spalten {', '.join(fehlend)}")
        else:
            bericht.add("OK", f"[{name}] {tabelle} ({len(spalten)} Spalten geprüft)")
    if name == "materialdatenbank":
        if rx_hier:
            _rx_tabellen(engine, tabellen, bericht, "materialdatenbank")
        _materialdatenbank_extra(engine, tabellen, bericht)
    if name == "spc" and "data" in tabellen:
        spalten = [c["name"] for c in insp.get_columns(tabellen["data"])]
        bericht.add("INFO" if len(spalten) >= 49 else "FEHLT",
                    f"[spc] Data hat {len(spalten)} Spalten (Code liest per Position bis 48). Bitte prüfen: "
                    f"4={_pos(spalten, 4)}, 5={_pos(spalten, 5)}, 6={_pos(spalten, 6)}, 7={_pos(spalten, 7)}, "
                    f"36={_pos(spalten, 36)}, 46={_pos(spalten, 46)}, 47={_pos(spalten, 47)}")


def _pos(spalten: list[str], i: int) -> str:
    return spalten[i] if i < len(spalten) else "–"


def _materialdatenbank_extra(engine: Engine, tabellen: dict[str, str], bericht: Bericht) -> None:
    if "messungen_material" in tabellen:
        try:
            with engine.connect() as c:
                werte = [r[0] for r in c.execute(sa.text(
                    "SELECT ZUGFESTIGKEIT_LAENGS FROM Messungen_Material WHERE ZUGFESTIGKEIT_LAENGS IS NOT NULL "
                    "AND ZUGFESTIGKEIT_LAENGS <> ''")).fetchmany(200)]
            komma = sum(1 for w in werte if "," in str(w))
            punkt = sum(1 for w in werte if "." in str(w))
            empfehlung = "," if komma >= punkt else "."
            bericht.add("INFO", f"Dezimaltrennzeichen in Messungen_Material: {komma}× Komma, {punkt}× Punkt "
                                f"-> [datenbank] dezimaltrennzeichen = \"{empfehlung}\"")
        except Exception as e:
            bericht.add("INFO", f"Dezimaltrennzeichen nicht prüfbar: {e}")


def rx_tabellennamen() -> list[str]:
    from . import ablieferung, belegung, betrieb, db, lager, planung, messwerterfassung, rohre, stammdaten  # noqa: F401
    return [t.name for t in db.metadata.sorted_tables if t.name != "RX_PidZaehler" and not t.schema]


def _rx_tabellen(engine: Engine, tabellen: dict[str, str], bericht: Bericht, name: str) -> None:
    from .db import synonyme
    try:
        syn = synonyme(engine)
    except Exception:
        syn = {}
    for s, ziel in syn.items():
        if s.startswith("rx_"):
            bericht.add("INFO", f"[{name}] {s} ist ein Synonym auf {ziel}")
    fehlend = [t for t in rx_tabellennamen() if t.lower() not in tabellen and t.lower() not in syn]
    bericht.add("FEHLT" if name == "ramex" and fehlend else "INFO" if fehlend else "OK",
                f"[{name}] RX_-Tabellen fehlen noch (sql/001_rx_tabellen.sql): " + ", ".join(fehlend) if fehlend
                else f"[{name}] alle {len(rx_tabellennamen())} RX_-Tabellen vorhanden")
    if engine.dialect.name == "mssql":
        try:
            with engine.connect() as c:
                da = c.execute(sa.text("SELECT 1 FROM sys.sequences WHERE name = 'RX_ProbeID_Seq'")).first()
            bericht.add("OK" if da else "FEHLT" if name == "ramex" else "INFO",
                        f"[{name}] PID-Sequenz RX_ProbeID_Seq " + ("vorhanden" if da else "fehlt noch"))
        except Exception as e:
            bericht.add("INFO", f"[{name}] PID-Sequenz nicht prüfbar: {e}")


def _pruefe_ramex(engine: Engine, bericht: Bericht) -> None:
    try:
        tabellen = {t.lower(): t for t in sa.inspect(engine).get_table_names()}
    except Exception as e:
        bericht.add("FEHLT", f"[ramex] keine Verbindung: {e}")
        return
    bericht.add("OK", f"[ramex] Verbindung ({engine.url.render_as_string(hide_password=True)})")
    _rx_tabellen(engine, tabellen, bericht, "ramex")


def db_check(engines: dict[str, Engine | None]) -> Bericht:
    b = Bericht()
    ramex = engines.get("ramex")
    for name in ("materialdatenbank", "leistungskennwerte", "spc", "messwerte"):
        pruefe_db(name, engines.get(name), b, rx_hier=ramex is None)
    if ramex is not None:
        _pruefe_ramex(ramex, b)
    return b


def engines_aus_konfig(cfg: Any) -> dict[str, Engine | None]:
    def e(url: str) -> Engine | None:
        return sa.create_engine(url, pool_pre_ping=True) if url else None
    return {"materialdatenbank": e(cfg.db_url), "leistungskennwerte": e(cfg.lk_db_url), "spc": e(cfg.spc_db_url),
            "messwerte": e(cfg.messwerte_db_url), "ramex": e(getattr(cfg, "rx_db_url", ""))}
