"""Hallenplan mit Messintervall-Status je Extruder – Python-Version von MAIN_RAM.xlsm.

Logik 1:1 aus MAIN_RAM (Module Database.Ansicht_aktualisieren, GetHoursLimit, GetRemainingHours):

  Quelle   EKTB_Leistungskennwerte:
             ZeitArchiv (Maschine, NIO, Teilenummer, Datum) LEFT JOIN Data ON Maschine + Auftrag
             WHERE Data.Abteilung = '<Bereich, z. B. Insel 4 RAM>' ORDER BY Maschine, Datum
           -> je Maschine zählt die letzte Zeile (= jüngstes Datum).
           RAMEX (Maschine, Stillstand)
  Intervall  je Teilenummer (früher Blatt "Settings", jetzt RX_Teil.PRUEF_INTERVALL_H), sonst 24 h.
  Farbe    keine Zeile                      -> blau   "Neuer FA, Messung fällig"
           NIO = "NIO"                      -> rot    "Messwerte n.i.O."
           vergangene Stunden >= Intervall  -> rot    "Messung fällig"  (Legende im Excel sagt orange,
                                                                         der Code färbt rot – übernommen)
           sonst                            -> grün   "Messwerte i.O."
           Stillstand = 1                   -> grau   (überschreibt alles)
  Timer    Intervall − DateDiff("h", Datum, jetzt)   (VBA zählt Stundengrenzen, nicht volle 60 Minuten)

Nicht übernommen, weil im Excel ohne Wirkung: der Timer "Biege- und Sichtprüfung" (_BSP) wird berechnet,
aber immer ausgeblendet.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from enum import Enum
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

STANDARD_INTERVALL_H = 24.0


def normalisiere_teilenummer(wert: Any) -> str:
    """VBA NormalizePartNumber: Leerzeichen, geschützte Leerzeichen, Tabs, Umbrüche entfernen, Großbuchstaben."""
    if wert is None:
        return ""
    if isinstance(wert, float) and wert.is_integer():
        wert = int(wert)
    s = str(wert)
    for z in ("\xa0", "\t", "\r", "\n", " "):
        s = s.replace(z, "")
    return s.strip().upper()


def stunden_grenzen(von: dt.datetime, bis: dt.datetime) -> int:
    """VBA DateDiff("h", von, bis): Anzahl überschrittener Stundengrenzen."""
    a = von.replace(minute=0, second=0, microsecond=0)
    b = bis.replace(minute=0, second=0, microsecond=0)
    return int((b - a).total_seconds() // 3600)


def minuten_diff(von: dt.datetime, bis: dt.datetime) -> int:
    """VBA DateDiff("n", von, bis)."""
    a = von.replace(second=0, microsecond=0)
    b = bis.replace(second=0, microsecond=0)
    return int((b - a).total_seconds() // 60)


class Zustand(str, Enum):
    KEINE_DATEN = "keine_daten"
    IO = "io"
    NIO = "nio"
    FAELLIG = "faellig"
    STILLSTAND = "stillstand"

    @property
    def text(self) -> str:
        return {
            Zustand.KEINE_DATEN: "Neuer FA, Messung fällig",
            Zustand.IO: "Messung durchgeführt, Messwerte i.O.",
            Zustand.NIO: "Messung durchgeführt, Messwerte n.i.O.",
            Zustand.FAELLIG: "Messung fällig",
            Zustand.STILLSTAND: "Maschinenstillstand",
        }[self]


@dataclass
class LetzteMessung:
    maschine: str
    teilenummer: str
    datum: dt.datetime | None
    nio: str
    auftrag: str = ""


@dataclass
class MaschinenStatus:
    maschine: str
    zustand: Zustand
    stillstand: bool
    intervall_h: float
    messung: LetzteMessung | None = None
    rest_h: int | None = None              # Timer-Anzeige im Plan, None = ausgeblendet
    faellig_um: dt.datetime | None = None

    @property
    def timer_text(self) -> str:
        return "" if self.rest_h is None else f"{self.rest_h} h"


def berechne_status(maschine: str, messung: LetzteMessung | None, stillstand: bool,
                    intervalle: dict[str, float], jetzt: dt.datetime) -> MaschinenStatus:
    teil = normalisiere_teilenummer(messung.teilenummer) if messung else ""
    intervall = intervalle.get(teil, STANDARD_INTERVALL_H)
    st = MaschinenStatus(maschine, Zustand.KEINE_DATEN, stillstand, intervall, messung)
    if messung is not None:
        # VBA: fehlt das Datum, steht im Array der Excel-Nullwert 30.12.1899 -> extrem überfällig
        datum = messung.datum or dt.datetime(1899, 12, 30)
        st.rest_h = int(intervall) - stunden_grenzen(datum, jetzt)
        st.faellig_um = datum + dt.timedelta(hours=intervall)
        if messung.nio.strip().upper() == "NIO":
            st.zustand = Zustand.NIO
        elif minuten_diff(datum, jetzt) / 60 >= intervall:
            st.zustand = Zustand.FAELLIG
        else:
            st.zustand = Zustand.IO
    if stillstand:
        st.zustand = Zustand.STILLSTAND
    return st


def _datum(v: Any) -> dt.datetime | None:
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    try:
        return dt.datetime.fromisoformat(str(v))
    except ValueError:
        return None


class LeistungskennwerteRepo:
    """Zugriff auf EKTB_Leistungskennwerte (bestehende Tabellen ZeitArchiv, Data, RAMEX)."""

    def __init__(self, engine: Engine):
        self.engine = engine

    def _zeitarchiv(self, abteilung: str, maschine: str | None = None) -> list[dict[str, Any]]:
        sql = ("SELECT ZeitArchiv.Maschine, ZeitArchiv.NIO, ZeitArchiv.Teilenummer, ZeitArchiv.Datum, "
               "ZeitArchiv.Auftrag FROM ZeitArchiv LEFT JOIN Data "
               "ON ZeitArchiv.Maschine = Data.Maschine AND ZeitArchiv.Auftrag = Data.Auftrag "
               "WHERE Data.Abteilung = :abt")
        params: dict[str, Any] = {"abt": abteilung}
        if maschine is not None:
            sql += " AND ZeitArchiv.Maschine = :m"
            params["m"] = maschine
        sql += " ORDER BY ZeitArchiv.Maschine, ZeitArchiv.Datum"
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(sa.text(sql), params).mappings()]

    def letzte_messungen(self, abteilung: str) -> dict[str, LetzteMessung]:
        """Wie die VBA-Schleife: je Maschine überschreibt jede Zeile die vorige; ein leeres Datum
        überschreibt ein vorhandenes nicht."""
        out: dict[str, LetzteMessung] = {}
        for r in self._zeitarchiv(abteilung):
            m = str(r["Maschine"]).strip()
            vorher = out.get(m)
            datum = _datum(r["Datum"]) or (vorher.datum if vorher else None)
            out[m] = LetzteMessung(m, normalisiere_teilenummer(r["Teilenummer"]), datum,
                                   "" if r["NIO"] is None else str(r["NIO"]).strip(),
                                   "" if r["Auftrag"] is None else str(r["Auftrag"]).strip())
        return out

    def verlauf(self, abteilung: str, maschine: str, anzahl: int = 10) -> list[LetzteMessung]:
        rows = self._zeitarchiv(abteilung, maschine)[-anzahl:]
        return [LetzteMessung(str(r["Maschine"]).strip(), normalisiere_teilenummer(r["Teilenummer"]),
                              _datum(r["Datum"]), "" if r["NIO"] is None else str(r["NIO"]).strip(),
                              "" if r["Auftrag"] is None else str(r["Auftrag"]).strip())
                for r in reversed(rows)]

    def auftrag_messungen(self, auftrag: str) -> list[LetzteMessung]:
        """Alle Messzeitpunkte eines Fertigungsauftrags (jede Maschine), älteste zuerst."""
        with self.engine.connect() as c:
            rows = c.execute(sa.text("SELECT Maschine, NIO, Teilenummer, Datum, Auftrag FROM ZeitArchiv "
                                     "WHERE Auftrag = :a ORDER BY Datum"), {"a": auftrag}).mappings().all()
        return [LetzteMessung(str(r["Maschine"]).strip(), normalisiere_teilenummer(r["Teilenummer"]),
                              _datum(r["Datum"]), "" if r["NIO"] is None else str(r["NIO"]).strip(),
                              str(r["Auftrag"]).strip()) for r in rows if _datum(r["Datum"])]

    def aktueller_auftrag(self, maschine: str, abteilung: str = "") -> dict[str, str] | None:
        """Laufender Auftrag der Maschine aus Data (Auftrag, Teilenummer, Charge) – None, wenn keiner/beendet."""
        sql = "SELECT Auftrag, Teilenummer, Charge FROM Data WHERE Maschine = :m"
        params: dict[str, Any] = {"m": maschine}
        if abteilung:
            sql += " AND Abteilung = :ab"
            params["ab"] = abteilung
        with self.engine.connect() as c:
            r = c.execute(sa.text(sql + " ORDER BY UpdateTime DESC"), params).mappings().first()
        if r is None:
            return None
        werte = {k: "" if r[k] is None else str(r[k]).strip() for k in ("Auftrag", "Teilenummer", "Charge")}
        if not werte["Auftrag"] or werte["Auftrag"].lower() == "completed":
            return None
        return werte

    def stillstaende(self) -> dict[str, bool]:
        with self.engine.connect() as c:
            rows = c.execute(sa.text("SELECT Maschine, Stillstand FROM RAMEX")).all()
        out: dict[str, bool] = {}
        for m, s in rows:
            key = str(m).strip()
            if key not in out:  # VBA: erster Treffer zählt (Exit For)
                out[key] = bool(s) if s is not None else False
        return out

    def setze_stillstand(self, maschine: str, stillstand: bool) -> int:
        with self.engine.begin() as c:
            return c.execute(sa.text("UPDATE RAMEX SET Stillstand = :s WHERE Maschine = :m"),
                             {"s": 1 if stillstand else 0, "m": maschine}).rowcount


@dataclass
class Hallenstatus:
    status: dict[str, MaschinenStatus] = field(default_factory=dict)   # Schlüssel: Maschinennummer
    fehler: str | None = None
    stand: dt.datetime | None = None


def hallenstatus(lk: LeistungskennwerteRepo | None, abteilung: str, maschinen: list[str],
                 intervalle: dict[str, float], jetzt: dt.datetime | None = None,
                 stillstand_auto: dict[str, bool] | None = None) -> Hallenstatus:
    """stillstand_auto: automatisch erkannter Stillstand je Maschine (Prozessdaten) – ersetzt den manuellen
    Schalter aus der Tabelle RAMEX. Ohne Prozessdaten gilt weiter der Schalter."""
    jetzt = jetzt or dt.datetime.now()
    h = Hallenstatus(stand=jetzt)
    if lk is None or not abteilung:
        h.fehler = "Keine Verbindung zu EKTB_Leistungskennwerte konfiguriert" if lk is None else \
            "Für diesen Bereich ist keine Leistungskennwerte-Abteilung eingetragen"
        return h
    try:
        messungen = lk.letzte_messungen(abteilung)
        still = lk.stillstaende() if stillstand_auto is None else {}
    except Exception as e:  # Datenbank nicht erreichbar: Plan trotzdem anzeigen
        h.fehler = f"Leistungskennwerte nicht erreichbar: {e}"
        return h
    for m in maschinen:
        if m:
            stillstand = stillstand_auto.get(m, False) if stillstand_auto is not None else still.get(m, False)
            h.status[m] = berechne_status(m, messungen.get(m), stillstand, intervalle, jetzt)
    return h
