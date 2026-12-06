"""Bestandsführung der RAM-Ex-Rohrsätze – Nachfolger von Bestandsführung.xlsm/.accdb.

Optimierungen gegenüber Excel/Access:
  * Jede Aktion ist ein Ereignis (RX_RohrEreignis) statt Text-Listen mit " & " in einer Zeile. Damit ist die
    Historie auswertbar (Meter je Einsatz, je Auftrag, je Material) und nichts wird überschrieben.
    (Im VBA überschrieb "Ausbauen" das Feld Ausbau mit der Einbau-Liste.)
  * Meter werden je Ereignis gebucht; Standzeit = Meter seit dem letzten Sandstrahlen gegen den Grenzwert des
    Rohrtyps (oder den Erfahrungswert aus der Historie). Excel hatte nur 5 Meter-Felder (Meter1..5 je Strahlung).
  * Meter-Quelle ist ein Feld (manuell / pm_quality_live). Heute meldet der Werker, später schreibt
    PM Quality Live über dieselbe Funktion bzw. die API – die Logik bleibt gleich.
  * Rohrtyp (Maße + Kavität) mit Kardex-Tablar als Stammdatum statt fest im Code (VBA Update.update_access).
"""
from __future__ import annotations

import datetime as dt
import logging
import re
from dataclasses import dataclass
from statistics import median
from typing import Any, Iterable

import sqlalchemy as sa
from sqlalchemy.engine import Connection, Engine

from .db import metadata

log = logging.getLogger(__name__)

RX_ROHRTYP = sa.Table(
    "RX_Rohrtyp", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("MASSE", sa.Unicode(40), nullable=False),            # z. B. 15x28x1160
    sa.Column("GROESSE", sa.Unicode(10), nullable=False),          # Kavität: 1x, 4x, 6x, 10x, 12x
    sa.Column("WERKZEUGART", sa.Unicode(10), nullable=False, default="Rohr"),
    sa.Column("KARDEX_TABLAR", sa.Unicode(20)),                    # Standard-Lagerplatz
    sa.Column("STANDZEIT_METER", sa.Float),                        # Meter je Einsatz bis Sandstrahlen
    sa.Column("MAX_STRAHLUNGEN", sa.Integer),                      # danach entsorgen
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
    sa.UniqueConstraint("MASSE", "GROESSE", "WERKZEUGART", name="UQ_RX_Rohrtyp"),
)

RX_KARDEX_TABLAR = sa.Table(
    "RX_KardexTablar", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("NUMMER", sa.Unicode(20), nullable=False, unique=True),  # Tablarnummer, z. B. 119
    sa.Column("GERAET", sa.Unicode(20)),                               # Kardex-Gerät, z. B. G8
    sa.Column("FAECHER", sa.Integer, nullable=False, default=8),       # Fächer S1..Sn, je Fach ein Satz
    sa.Column("TYP_ID", sa.Integer, sa.ForeignKey("RX_Rohrtyp.ID")),   # Rohrtyp, für den das Tablar gedacht ist
    sa.Column("BEMERKUNG", sa.Unicode(200)),
)

RX_ROHRSATZ = sa.Table(
    "RX_Rohrsatz", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("BEZEICHNUNG", sa.Unicode(60), nullable=False),
    sa.Column("TYP_ID", sa.Integer, sa.ForeignKey("RX_Rohrtyp.ID"), nullable=False),
    sa.Column("SATZ", sa.Integer, nullable=False),
    sa.Column("EINGANG", sa.Date),
    sa.Column("ZUSTAND", sa.Unicode(30), nullable=False),          # siehe ZUSTAENDE
    sa.Column("ORT", sa.Unicode(60), nullable=False),
    sa.Column("ANLAGE", sa.String(30)),                            # eingebaut in
    sa.Column("SANDSTRAHLUNGEN", sa.Integer, nullable=False, default=0),
    sa.Column("METER_GESAMT", sa.Float, nullable=False, default=0),
    sa.Column("METER_ZYKLUS", sa.Float, nullable=False, default=0),  # seit letztem Sandstrahlen
    sa.Column("AUFTRAG", sa.Unicode(30)),
    sa.Column("MATERIAL", sa.Unicode(60)),
    sa.Column("EINGEBAUT_AM", sa.DateTime),
    sa.Column("ENTSORGT_AM", sa.DateTime),
    sa.Column("ENTSORGUNGSGRUND", sa.Unicode(60)),
    sa.Column("BEMERKUNG", sa.Unicode(1000)),
    sa.Column("ALT_ID", sa.Integer),                               # ID in Bestandsführung.accdb
    sa.Column("TABLAR_ID", sa.Integer, sa.ForeignKey("RX_KardexTablar.ID")),   # im Kardex: Tablar …
    sa.Column("FACH", sa.Integer),                                             # … und Fach (S1 = 1); leer = unbekannt
)

RX_ROHREREIGNIS = sa.Table(
    "RX_RohrEreignis", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("SATZ_ID", sa.Integer, sa.ForeignKey("RX_Rohrsatz.ID"), nullable=False, index=True),
    sa.Column("ZEIT", sa.DateTime, nullable=False),
    sa.Column("ART", sa.String(30), nullable=False),
    sa.Column("ANLAGE", sa.String(30)),
    sa.Column("AUFTRAG", sa.Unicode(30)),
    sa.Column("MATERIAL", sa.Unicode(60)),
    sa.Column("METER", sa.Float),                                  # in diesem Abschnitt produziert
    sa.Column("ORT", sa.Unicode(60)),
    sa.Column("GRUND", sa.Unicode(60)),
    sa.Column("BEMERKUNG", sa.Unicode(1000)),
    sa.Column("BENUTZER", sa.Unicode(100)),
    sa.Column("QUELLE", sa.String(20), nullable=False, default="manuell"),   # manuell | pm_quality_live | import
)

RX_LAGERARTIKEL = sa.Table(
    "RX_Lagerartikel", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("NAME", sa.Unicode(60), nullable=False, unique=True),
    sa.Column("BESTAND", sa.Integer, nullable=False, default=0),
    sa.Column("MINDESTBESTAND", sa.Integer, nullable=False, default=0),
    sa.Column("EINHEIT", sa.Unicode(20), nullable=False, default="Stück"),
)

ROHR_TABELLEN = [RX_ROHRTYP, RX_KARDEX_TABLAR, RX_ROHRSATZ, RX_ROHREREIGNIS, RX_LAGERARTIKEL]

NEU, GEBRAUCHT, AKTIV, STRAHLEN, ENTSORGT = "neu", "gebraucht", "aktiv", "bereit_sandstrahlen", "entsorgt"
ZUSTAENDE = {NEU: "Neu", GEBRAUCHT: "Gebraucht", AKTIV: "Im Einsatz", STRAHLEN: "Bereit zum Sandstrahlen",
             ENTSORGT: "Entsorgt"}
ENTSORGUNGSGRUENDE = ("Hubrisse", "Maßlich", "Physikalische Kennwerte", "Sonstiges")
GROESSEN = ("1x", "4x", "6x", "10x", "12x")
LAGER_RAMEX = "Ramex"                     # Ablage an der Anlage (ausgebaut / neu angeliefert)

EREIGNIS_TEXT = {
    "angelegt": "Angelegt", "eingelagert": "Eingelagert", "sandgestrahlt": "Sandgestrahlt", "eingebaut": "Eingebaut",
    "auftrag": "Neuer Fertigungsauftrag", "umgebaut": "In anderen Extruder eingebaut", "ausgebaut": "Ausgebaut",
    "meter": "Meter gemeldet", "entsorgt": "Entsorgt", "korrektur": "Korrektur", "import": "Übernahme aus Access",
    "entnommen": "Aus dem Kardex entnommen", "umgelagert": "Im Kardex umgelagert",
}


def kardex_ort(nummer: str, fach: int | None) -> str:
    return f"Kardex Tablar {nummer}" + (f" · S{fach}" if fach else "")


class RohrFehler(ValueError):
    """Unzulässige Aktion (Meldung für den Bediener, entspricht den MsgBox-Fehlern im Excel)."""


@dataclass
class Standzeit:
    meter: float
    grenze: float | None
    quelle: str               # "Rohrtyp" | "Erfahrungswert" | ""

    @property
    def prozent(self) -> float | None:
        return None if not self.grenze else self.meter / self.grenze * 100

    @property
    def stufe(self) -> str:   # ok | warn | err | ""
        p = self.prozent
        if p is None:
            return ""
        return "err" if p >= 100 else ("warn" if p >= 85 else "ok")


def bezeichnung(masse: str, groesse: str, satz: int, werkzeugart: str = "Rohr") -> str:
    return f"{masse}{'K' if werkzeugart == 'Kern' else 'R'}{groesse}S{satz}"


def _meter(v: Any) -> float:
    if v in (None, ""):
        return 0.0
    try:
        z = float(str(v).replace(",", "."))
    except ValueError:
        raise RohrFehler("Meter: Zahl erwartet") from None
    if z < 0 or z > 1_000_000:
        raise RohrFehler("Meter: 0 bis 1.000.000")
    return z


def anlage_aus_ort(ort: str) -> str | None:
    """'Extruder 06' (Access) -> 'EX6'."""
    m = re.match(r"\s*Extruder\s*0*(\d+)", ort or "")
    return f"EX{m.group(1)}" if m else None


class RohrRepo:
    def __init__(self, engine: Engine):
        self.engine = engine

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=ROHR_TABELLEN)
        # Bestehende RX_Rohrsatz-Tabelle (vor Einführung der Kardex-Fächer angelegt) um die Spalten ergänzen
        vorhanden = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Rohrsatz")}
        with self.engine.begin() as c:
            for name, typ in (("TABLAR_ID", "INTEGER"), ("FACH", "INTEGER")):
                if name not in vorhanden:
                    c.execute(sa.text(f"ALTER TABLE RX_Rohrsatz ADD {name} {typ} NULL"))

    # ------------------------------------------------------------------ Lesen
    def _q(self) -> sa.Select:
        return (sa.select(RX_ROHRSATZ, RX_ROHRTYP.c.MASSE, RX_ROHRTYP.c.GROESSE, RX_ROHRTYP.c.WERKZEUGART,
                          RX_ROHRTYP.c.KARDEX_TABLAR, RX_ROHRTYP.c.STANDZEIT_METER, RX_ROHRTYP.c.MAX_STRAHLUNGEN)
                .join_from(RX_ROHRSATZ, RX_ROHRTYP))

    def saetze(self, *, zustand: str = "", groesse: str = "", masse: str = "", ort: str = "", suche: str = "",
               mit_entsorgten: bool = False, limit: int = 2000) -> list[dict[str, Any]]:
        q = self._q().order_by(RX_ROHRTYP.c.GROESSE, RX_ROHRTYP.c.MASSE, RX_ROHRSATZ.c.SATZ).limit(limit)
        if zustand:
            q = q.where(RX_ROHRSATZ.c.ZUSTAND == zustand)
        elif not mit_entsorgten:
            q = q.where(RX_ROHRSATZ.c.ZUSTAND != ENTSORGT)
        if groesse:
            q = q.where(RX_ROHRTYP.c.GROESSE == groesse)
        if masse:
            q = q.where(RX_ROHRTYP.c.MASSE == masse)
        if ort:
            q = q.where(RX_ROHRSATZ.c.ORT.ilike(f"%{ort}%"))
        if suche:
            m = f"%{suche.strip()}%"
            q = q.where(sa.or_(RX_ROHRSATZ.c.BEZEICHNUNG.ilike(m), RX_ROHRSATZ.c.AUFTRAG.ilike(m),
                               RX_ROHRSATZ.c.MATERIAL.ilike(m), RX_ROHRSATZ.c.BEMERKUNG.ilike(m)))
        with self.engine.connect() as c:
            rows = [dict(r) for r in c.execute(q).mappings()]
        erfahrung = self.erfahrungswerte()
        for r in rows:
            r["standzeit"] = self.standzeit(r, erfahrung)
        return rows

    def satz(self, satz_id: int) -> dict[str, Any] | None:
        with self.engine.connect() as c:
            r = c.execute(self._q().where(RX_ROHRSATZ.c.ID == satz_id)).mappings().first()
        if r is None:
            return None
        d = dict(r)
        d["standzeit"] = self.standzeit(d, self.erfahrungswerte())
        return d

    def eingebaut_in(self, anlage: str) -> dict[str, Any] | None:
        with self.engine.connect() as c:
            r = c.execute(sa.select(RX_ROHRSATZ.c.ID).where(RX_ROHRSATZ.c.ANLAGE == anlage,
                                                            RX_ROHRSATZ.c.ZUSTAND == AKTIV)).first()
        return self.satz(r[0]) if r else None

    def ereignisse(self, satz_id: int) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(sa.select(RX_ROHREREIGNIS).where(
                RX_ROHREREIGNIS.c.SATZ_ID == satz_id).order_by(RX_ROHREREIGNIS.c.ZEIT.desc(),
                                                               RX_ROHREREIGNIS.c.ID.desc())).mappings()]

    def ereignisse_auftrag(self, auftrag: str) -> list[dict[str, Any]]:
        """Rohr-Ereignisse eines Fertigungsauftrags (Einbau, Meter, Ausbau) mit Satzbezeichnung."""
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(
                sa.select(RX_ROHREREIGNIS, RX_ROHRSATZ.c.BEZEICHNUNG).join_from(RX_ROHREREIGNIS, RX_ROHRSATZ)
                .where(RX_ROHREREIGNIS.c.AUFTRAG == auftrag).order_by(RX_ROHREREIGNIS.c.ZEIT)).mappings()]

    def typen(self, nur_aktiv: bool = False) -> list[dict[str, Any]]:
        q = sa.select(RX_ROHRTYP).order_by(RX_ROHRTYP.c.GROESSE, RX_ROHRTYP.c.MASSE)
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q.where(RX_ROHRTYP.c.AKTIV) if nur_aktiv else q).mappings()]

    def erfahrungswerte(self) -> dict[int, dict[str, Any]]:
        """Je Rohrtyp aus der Historie: Median Meter je Einsatzzyklus (Strahlen bis Strahlen) und je Satz-Leben."""
        with self.engine.connect() as c:
            ev = c.execute(sa.select(RX_ROHREREIGNIS.c.SATZ_ID, RX_ROHREREIGNIS.c.ART, RX_ROHREREIGNIS.c.METER,
                                     RX_ROHRSATZ.c.TYP_ID, RX_ROHRSATZ.c.ZUSTAND, RX_ROHRSATZ.c.METER_GESAMT,
                                     RX_ROHRSATZ.c.SANDSTRAHLUNGEN)
                           .join_from(RX_ROHREREIGNIS, RX_ROHRSATZ)
                           .order_by(RX_ROHREREIGNIS.c.SATZ_ID, RX_ROHREREIGNIS.c.ZEIT, RX_ROHREREIGNIS.c.ID)).all()
        zyklen: dict[int, list[float]] = {}
        leben: dict[int, dict[int, tuple[float, int]]] = {}
        aktuell: dict[int, float] = {}
        for satz_id, art, meter, typ, zustand, gesamt, strahl in ev:
            if art in ("sandgestrahlt", "entsorgt"):      # ein Zyklus endet mit dem nächsten Strahlen oder der Entsorgung
                if aktuell.get(satz_id):
                    zyklen.setdefault(typ, []).append(aktuell[satz_id])
                aktuell[satz_id] = 0.0
            elif meter:
                aktuell[satz_id] = aktuell.get(satz_id, 0.0) + float(meter)
            if zustand == ENTSORGT:
                leben.setdefault(typ, {})[satz_id] = (float(gesamt or 0), int(strahl or 0))
        out: dict[int, dict[str, Any]] = {}
        for typ in set(zyklen) | set(leben):
            z = [m for m in zyklen.get(typ, []) if m > 0]
            lv = [m for m, _ in leben.get(typ, {}).values() if m > 0]
            out[typ] = {"zyklus_median": median(z) if z else None, "zyklen": len(z),
                        "leben_median": median(lv) if lv else None, "entsorgt": len(leben.get(typ, {}))}
        return out

    def standzeit(self, satz: dict[str, Any], erfahrung: dict[int, dict[str, Any]] | None = None) -> Standzeit:
        meter = float(satz.get("METER_ZYKLUS") or 0)
        if satz.get("STANDZEIT_METER"):
            return Standzeit(meter, float(satz["STANDZEIT_METER"]), "Rohrtyp")
        e = (erfahrung or {}).get(satz["TYP_ID"], {})
        if e.get("zyklus_median") and e.get("zyklen", 0) >= 3:
            return Standzeit(meter, float(e["zyklus_median"]), "Erfahrungswert")
        return Standzeit(meter, None, "")

    def kennzahlen(self) -> dict[str, int]:
        with self.engine.connect() as c:
            rows = c.execute(sa.select(RX_ROHRSATZ.c.ZUSTAND, sa.func.count()).group_by(RX_ROHRSATZ.c.ZUSTAND)).all()
        k = {z: 0 for z in ZUSTAENDE}
        k.update({z: n for z, n in rows})
        return k

    # ------------------------------------------------------------------ Rohrtypen
    def typ_finden_oder_anlegen(self, c: Connection, masse: str, groesse: str, werkzeugart: str = "Rohr") -> int:
        r = c.execute(sa.select(RX_ROHRTYP.c.ID).where(RX_ROHRTYP.c.MASSE == masse, RX_ROHRTYP.c.GROESSE == groesse,
                                                       RX_ROHRTYP.c.WERKZEUGART == werkzeugart)).first()
        if r:
            return int(r[0])
        return int(c.execute(RX_ROHRTYP.insert().values(MASSE=masse, GROESSE=groesse, WERKZEUGART=werkzeugart,
                                                        KARDEX_TABLAR=standard_tablar(masse, groesse, 1),
                                                        AKTIV=True)).inserted_primary_key[0])

    def typ_speichern(self, typ_id: int, *, kardex_tablar: str, standzeit_meter: Any, max_strahlungen: Any,
                      aktiv: bool = True) -> None:
        sz = None if str(standzeit_meter).strip() == "" else _meter(standzeit_meter)
        ms = None if str(max_strahlungen).strip() == "" else int(float(max_strahlungen))
        with self.engine.begin() as c:
            c.execute(RX_ROHRTYP.update().where(RX_ROHRTYP.c.ID == typ_id).values(
                KARDEX_TABLAR=kardex_tablar.strip() or None, STANDZEIT_METER=sz or None, MAX_STRAHLUNGEN=ms,
                AKTIV=aktiv))

    # ------------------------------------------------------------------ Aktionen
    def _ereignis(self, c: Connection, satz_id: int, art: str, *, zeit: dt.datetime | None = None,
                  benutzer: str = "", quelle: str = "manuell", **werte: Any) -> None:
        c.execute(RX_ROHREREIGNIS.insert().values(SATZ_ID=satz_id, ART=art, ZEIT=zeit or dt.datetime.now(),
                                                  BENUTZER=benutzer, QUELLE=quelle,
                                                  **{k.upper(): v for k, v in werte.items()}))

    def _laden(self, c: Connection, satz_id: int) -> dict[str, Any]:
        r = c.execute(self._q().where(RX_ROHRSATZ.c.ID == satz_id)).mappings().first()
        if r is None:
            raise RohrFehler("Rohrsatz nicht gefunden")
        return dict(r)

    def _setzen(self, c: Connection, satz_id: int, **werte: Any) -> None:
        if "ORT" in werte and not str(werte["ORT"] or "").startswith("Kardex"):
            werte.setdefault("TABLAR_ID", None)      # verlässt den Kardex: Fach wird frei
            werte.setdefault("FACH", None)
        c.execute(RX_ROHRSATZ.update().where(RX_ROHRSATZ.c.ID == satz_id).values(**werte))

    def _meter_buchen(self, c: Connection, s: dict[str, Any], meter: float) -> dict[str, float]:
        return {"METER_GESAMT": float(s["METER_GESAMT"] or 0) + meter,
                "METER_ZYKLUS": float(s["METER_ZYKLUS"] or 0) + meter}

    def anlegen(self, *, masse: str, groesse: str, anzahl: int, werkzeugart: str = "Rohr", bemerkung: str = "",
                benutzer: str = "") -> list[int]:
        """Neue Sätze, nächste freie Satznummer je Typ (wie Anlegen.Database_write)."""
        masse, groesse = masse.strip(), groesse.strip()
        if not masse or groesse not in GROESSEN:
            raise RohrFehler("Maße und Kavität angeben")
        if not 1 <= anzahl <= 30:
            raise RohrFehler("Anzahl: 1 bis 30")
        ids = []
        with self.engine.begin() as c:
            typ = self.typ_finden_oder_anlegen(c, masse, groesse, werkzeugart)
            belegt = {r[0] for r in c.execute(sa.select(RX_ROHRSATZ.c.SATZ).where(
                RX_ROHRSATZ.c.TYP_ID == typ, RX_ROHRSATZ.c.ZUSTAND != ENTSORGT)).all()}
            nr = 1
            for _ in range(anzahl):
                while nr in belegt:
                    nr += 1
                belegt.add(nr)
                sid = int(c.execute(RX_ROHRSATZ.insert().values(
                    BEZEICHNUNG=bezeichnung(masse, groesse, nr, werkzeugart), TYP_ID=typ, SATZ=nr,
                    EINGANG=dt.date.today(), ZUSTAND=NEU, ORT=LAGER_RAMEX, SANDSTRAHLUNGEN=0, METER_GESAMT=0,
                    METER_ZYKLUS=0, BEMERKUNG=bemerkung.strip() or None)).inserted_primary_key[0])
                self._ereignis(c, sid, "angelegt", ort=LAGER_RAMEX, bemerkung=bemerkung, benutzer=benutzer)
                ids.append(sid)
        return ids

    def aktion(self, satz_id: int, aktion: str, *, anlage: str = "", auftrag: str = "", material: str = "",
               meter: Any = None, grund: str = "", tablar: str = "", fach: Any = None,
               bemerkung: str | None = None, benutzer: str = "", quelle: str = "manuell") -> str:
        """Alle Aktionen aus dem Bearbeiten-Dialog. Gibt die Erfolgsmeldung zurück."""
        m = _meter(meter)
        with self.engine.begin() as c:
            s = self._laden(c, satz_id)
            if s["ZUSTAND"] == ENTSORGT and aktion != "korrektur":
                raise RohrFehler("Das Werkzeug wurde bereits entsorgt!")
            bem = {} if bemerkung is None else {"BEMERKUNG": bemerkung.strip() or None}
            name = s["BEZEICHNUNG"]
            auftrag, material = auftrag.strip(), material.strip()

            if aktion in ("einbauen", "strahlen_einbauen"):
                if s["ZUSTAND"] == AKTIV:
                    raise RohrFehler(f"{name} ist bereits in {s['ANLAGE']} eingebaut")
                if not anlage:
                    raise RohrFehler("Extruder wählen")
                belegt = c.execute(sa.select(RX_ROHRSATZ.c.BEZEICHNUNG).where(
                    RX_ROHRSATZ.c.ANLAGE == anlage, RX_ROHRSATZ.c.ZUSTAND == AKTIV)).first()
                if belegt:
                    raise RohrFehler(f"In {anlage} ist noch {belegt[0]} eingebaut – zuerst ausbauen")
                werte: dict[str, Any] = {}
                if aktion == "strahlen_einbauen":
                    werte.update(SANDSTRAHLUNGEN=(s["SANDSTRAHLUNGEN"] or 0) + 1, METER_ZYKLUS=0)
                    self._ereignis(c, satz_id, "sandgestrahlt", benutzer=benutzer, quelle=quelle)
                elif (s["SANDSTRAHLUNGEN"] or 0) == 0:
                    raise RohrFehler("Das Werkzeug muss zunächst gesandstrahlt werden!")
                self._setzen(c, satz_id, ZUSTAND=AKTIV, ORT=f"Extruder {anlage}", ANLAGE=anlage,
                             AUFTRAG=auftrag or None, MATERIAL=material or None,
                             EINGEBAUT_AM=dt.datetime.now(), **werte, **bem)
                self._ereignis(c, satz_id, "eingebaut", anlage=anlage, auftrag=auftrag, material=material,
                               bemerkung=bemerkung, benutzer=benutzer, quelle=quelle)
                return f"{name} befindet sich in {anlage}."

            if aktion in ("auftrag", "umbauen", "ausbauen", "meter"):
                if s["ZUSTAND"] != AKTIV:
                    raise RohrFehler(f"{name} befindet sich in keinem Extruder!")
                werte = self._meter_buchen(c, s, m)
                if aktion == "meter":
                    if m <= 0:
                        raise RohrFehler("Meter angeben")
                    self._setzen(c, satz_id, **werte)
                    self._ereignis(c, satz_id, "meter", anlage=s["ANLAGE"], auftrag=s["AUFTRAG"],
                                   material=s["MATERIAL"], meter=m, benutzer=benutzer, quelle=quelle)
                    return f"{m:g} m für {name} gebucht."
                if aktion == "auftrag":
                    if not auftrag:
                        raise RohrFehler("Neue Auftragsnummer angeben")
                    self._ereignis(c, satz_id, "meter", anlage=s["ANLAGE"], auftrag=s["AUFTRAG"],
                                   material=s["MATERIAL"], meter=m, benutzer=benutzer, quelle=quelle,
                                   bemerkung="Auftragsende")
                    self._setzen(c, satz_id, AUFTRAG=auftrag, MATERIAL=material or s["MATERIAL"], **werte, **bem)
                    self._ereignis(c, satz_id, "auftrag", anlage=s["ANLAGE"], auftrag=auftrag,
                                   material=material or s["MATERIAL"], benutzer=benutzer, bemerkung=bemerkung)
                    return f"Neuer Auftrag {auftrag} für {name} in {s['ANLAGE']}."
                if aktion == "umbauen":
                    if not anlage or anlage == s["ANLAGE"]:
                        raise RohrFehler("Anderen Extruder wählen")
                    belegt = c.execute(sa.select(RX_ROHRSATZ.c.BEZEICHNUNG).where(
                        RX_ROHRSATZ.c.ANLAGE == anlage, RX_ROHRSATZ.c.ZUSTAND == AKTIV)).first()
                    if belegt:
                        raise RohrFehler(f"In {anlage} ist noch {belegt[0]} eingebaut – zuerst ausbauen")
                    self._ereignis(c, satz_id, "ausgebaut", anlage=s["ANLAGE"], auftrag=s["AUFTRAG"],
                                   material=s["MATERIAL"], meter=m, benutzer=benutzer, quelle=quelle)
                    self._setzen(c, satz_id, ANLAGE=anlage, ORT=f"Extruder {anlage}", EINGEBAUT_AM=dt.datetime.now(),
                                 AUFTRAG=auftrag or s["AUFTRAG"], MATERIAL=material or s["MATERIAL"], **werte, **bem)
                    self._ereignis(c, satz_id, "umgebaut", anlage=anlage, auftrag=auftrag or s["AUFTRAG"],
                                   material=material or s["MATERIAL"], benutzer=benutzer, quelle=quelle)
                    return f"{name} befindet sich in {anlage}."
                # ausbauen
                self._setzen(c, satz_id, ZUSTAND=STRAHLEN, ORT=LAGER_RAMEX, ANLAGE=None, EINGEBAUT_AM=None,
                             **werte, **bem)
                self._ereignis(c, satz_id, "ausgebaut", anlage=s["ANLAGE"], auftrag=s["AUFTRAG"],
                               material=s["MATERIAL"], meter=m, ort=LAGER_RAMEX, benutzer=benutzer, quelle=quelle,
                               bemerkung=bemerkung)
                return f"{name} ausgebaut und liegt in der Ramex zum Sandstrahlen bereit."

            if aktion in ("strahlen_einlagern", "einlagern"):
                if s["ZUSTAND"] == AKTIV:
                    raise RohrFehler("Das Werkzeug muss zunächst ausgebaut werden!")
                platz = str(tablar or "").strip() or s["KARDEX_TABLAR"] or ""
                if not platz:
                    raise RohrFehler("Kardex-Tablar angeben (beim Rohrtyp ist keiner hinterlegt)")
                lage = self._kardex_platz(c, platz, fach, satz_id)
                ort = kardex_ort(platz, lage.get("FACH"))
                if aktion == "einlagern":
                    if s["ORT"] == ort or (lage.get("TABLAR_ID") and s["TABLAR_ID"] == lage["TABLAR_ID"]
                                           and s["FACH"] == lage.get("FACH")):
                        raise RohrFehler("Das Werkzeug befindet sich bereits im Kardex!")
                    self._setzen(c, satz_id, ORT=ort, **lage, **bem)
                    self._ereignis(c, satz_id, "eingelagert", ort=ort, benutzer=benutzer, bemerkung=bemerkung)
                    return f"{name} im {ort} eingelagert."
                strahl = (s["SANDSTRAHLUNGEN"] or 0) + 1
                self._setzen(c, satz_id, SANDSTRAHLUNGEN=strahl, METER_ZYKLUS=0, ORT=ort,
                             ZUSTAND=GEBRAUCHT if strahl > 1 else NEU, **lage, **bem)
                self._ereignis(c, satz_id, "sandgestrahlt", benutzer=benutzer, quelle=quelle)
                self._ereignis(c, satz_id, "eingelagert", ort=ort, benutzer=benutzer, bemerkung=bemerkung)
                hinweis = ""
                if s["MAX_STRAHLUNGEN"] and strahl >= s["MAX_STRAHLUNGEN"]:
                    hinweis = f" Achtung: {strahl} Sandstrahlungen – Grenze des Rohrtyps erreicht."
                if lage:
                    return f"{name} gestrahlt und in {ort} eingelagert.{hinweis}"
                return f"{name} gestrahlt. Bitte in {ort} einlagern.{hinweis}"

            if aktion == "entsorgen":
                if grund not in ENTSORGUNGSGRUENDE:
                    raise RohrFehler("Entsorgungsgrund wählen")
                werte = self._meter_buchen(c, s, m) if s["ZUSTAND"] == AKTIV else {}
                if s["ZUSTAND"] == AKTIV:
                    self._ereignis(c, satz_id, "ausgebaut", anlage=s["ANLAGE"], auftrag=s["AUFTRAG"],
                                   material=s["MATERIAL"], meter=m, benutzer=benutzer, quelle=quelle)
                self._setzen(c, satz_id, ZUSTAND=ENTSORGT, ORT="-", ANLAGE=None, EINGEBAUT_AM=None,
                             ENTSORGT_AM=dt.datetime.now(), ENTSORGUNGSGRUND=grund,
                             BEZEICHNUNG=name if name.endswith("-e") else name + "-e", **werte, **bem)
                self._ereignis(c, satz_id, "entsorgt", grund=grund, benutzer=benutzer, bemerkung=bemerkung)
                return f"{name} entsorgt ({grund})."

            if aktion == "bemerkung":
                self._setzen(c, satz_id, **bem)
                return "Bemerkung gespeichert."
            raise RohrFehler(f"Unbekannte Aktion {aktion}")

    def _kardex_platz(self, c: Connection, nummer: str, fach: Any, satz_id: int) -> dict[str, Any]:
        """Tablar + Fach prüfen. Ist das Tablar angelegt, braucht der Satz ein freies Fach (ohne Angabe: das erste
        freie). Nicht angelegte Tablare (Altdaten) werden wie bisher nur als Ort-Text geführt."""
        t = c.execute(sa.select(RX_KARDEX_TABLAR).where(RX_KARDEX_TABLAR.c.NUMMER == nummer)).mappings().first()
        if t is None:
            if fach not in (None, ""):
                raise RohrFehler(f"Tablar {nummer} ist nicht angelegt (Kardex → Tablar anlegen)")
            return {}
        belegt = {r[0]: r[1] for r in c.execute(sa.select(RX_ROHRSATZ.c.FACH, RX_ROHRSATZ.c.BEZEICHNUNG).where(
            RX_ROHRSATZ.c.TABLAR_ID == t["ID"], RX_ROHRSATZ.c.FACH.is_not(None), RX_ROHRSATZ.c.ID != satz_id,
            RX_ROHRSATZ.c.ZUSTAND != ENTSORGT)).all()}
        if fach in (None, ""):
            frei = [n for n in range(1, t["FAECHER"] + 1) if n not in belegt]
            if not frei:
                raise RohrFehler(f"Tablar {nummer} ist voll ({t['FAECHER']} Fächer belegt)")
            nr = frei[0]
        else:
            try:
                nr = int(str(fach).upper().lstrip("S"))
            except ValueError:
                raise RohrFehler("Fach: S1 bis S8") from None
            if not 1 <= nr <= t["FAECHER"]:
                raise RohrFehler(f"Tablar {nummer} hat nur die Fächer S1 bis S{t['FAECHER']}")
            if nr in belegt:
                raise RohrFehler(f"Fach S{nr} in Tablar {nummer} ist schon belegt ({belegt[nr]})")
        return {"TABLAR_ID": t["ID"], "FACH": nr}

    def meter_fuer_anlage(self, anlage: str, meter: Any, *, quelle: str = "manuell", benutzer: str = "") -> str:
        """Einstieg für PM Quality Live: produzierte Meter einer Anlage dem eingebauten Satz gutschreiben."""
        s = self.eingebaut_in(anlage)
        if s is None:
            raise RohrFehler(f"In {anlage} ist kein Rohrsatz eingebaut")
        return self.aktion(s["ID"], "meter", meter=meter, quelle=quelle, benutzer=benutzer)

    def korrektur(self, satz_id: int, werte: dict[str, Any], benutzer: str = "") -> None:
        """Erweiterte Bearbeitung (früher Passwort-Dialog) – wird als Ereignis protokolliert."""
        erlaubt = {"BEZEICHNUNG", "ZUSTAND", "ORT", "SANDSTRAHLUNGEN", "METER_GESAMT", "METER_ZYKLUS", "AUFTRAG",
                   "MATERIAL", "BEMERKUNG", "ANLAGE"}
        neu = {k: v for k, v in werte.items() if k in erlaubt}
        if "ZUSTAND" in neu and neu["ZUSTAND"] not in ZUSTAENDE:
            raise RohrFehler("Ungültiger Zustand")
        for k in ("SANDSTRAHLUNGEN",):
            if k in neu:
                neu[k] = int(_meter(neu[k]))
        for k in ("METER_GESAMT", "METER_ZYKLUS"):
            if k in neu:
                neu[k] = _meter(neu[k])
        with self.engine.begin() as c:
            alt = self._laden(c, satz_id)
            diff = {k: v for k, v in neu.items() if str(alt.get(k) or "") != str(v or "")}
            if not diff:
                return
            self._setzen(c, satz_id, **diff)
            self._ereignis(c, satz_id, "korrektur", benutzer=benutzer,
                           bemerkung="; ".join(f"{k}: {alt.get(k)} → {v}" for k, v in diff.items())[:1000])

    # ------------------------------------------------------------------ Lagerartikel (Sand)
    def artikel(self) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(sa.select(RX_LAGERARTIKEL).order_by(RX_LAGERARTIKEL.c.NAME)).mappings()]

    def artikel_buchen(self, artikel_id: int, delta: int) -> tuple[dict[str, Any], bool]:
        """Bestand ändern. Gibt (Artikel, Mindestbestand gerade unterschritten) zurück."""
        with self.engine.begin() as c:
            a = c.execute(sa.select(RX_LAGERARTIKEL).where(RX_LAGERARTIKEL.c.ID == artikel_id)).mappings().first()
            if a is None:
                raise RohrFehler("Artikel nicht gefunden")
            neu = max(0, int(a["BESTAND"]) + int(delta))
            c.execute(RX_LAGERARTIKEL.update().where(RX_LAGERARTIKEL.c.ID == artikel_id).values(BESTAND=neu))
            unterschritten = neu < a["MINDESTBESTAND"] <= a["BESTAND"]
            return {**dict(a), "BESTAND": neu}, unterschritten

    def auswertung(self) -> list[dict[str, Any]]:
        """Je Rohrtyp: Bestand, Erfahrungswerte, Entsorgungsgründe (früher Formular Auswertung)."""
        erf = self.erfahrungswerte()
        with self.engine.connect() as c:
            rows = c.execute(sa.select(RX_ROHRSATZ.c.TYP_ID, RX_ROHRSATZ.c.ZUSTAND, RX_ROHRSATZ.c.ENTSORGUNGSGRUND,
                                       RX_ROHRSATZ.c.SANDSTRAHLUNGEN)).all()
        out = []
        for t in self.typen():
            eigene = [r for r in rows if r[0] == t["ID"]]
            if not eigene:
                continue
            gruende: dict[str, int] = {}
            for r in eigene:
                if r[1] == ENTSORGT:
                    gruende[r[2] or "ohne Angabe"] = gruende.get(r[2] or "ohne Angabe", 0) + 1
            strahl = [r[3] or 0 for r in eigene if r[1] == ENTSORGT]
            out.append({**t, **erf.get(t["ID"], {}), "bestand": sum(1 for r in eigene if r[1] != ENTSORGT),
                        "im_einsatz": sum(1 for r in eigene if r[1] == AKTIV), "gruende": gruende,
                        "strahlungen_median": median(strahl) if strahl else None})
        return out


def standard_tablar(masse: str, groesse: str, satz: int) -> str | None:
    """VBA Update.update_access: feste Fachzuordnung im Kardex – jetzt nur noch Vorschlag beim Anlegen des Typs."""
    if groesse == "10x":
        for praefix, fach in (("8", "114"), ("9,7", "115"), ("10", "116"), ("12", "117"), ("13", "118"),
                              ("15", "119"), ("16", "120"), ("17", "121")):
            if masse.startswith(praefix + "x"):
                return fach
    if groesse == "12x" and masse.startswith("8x"):
        return "114" if satz < 6 else "113"
    return None


# ---------------------------------------------------------------------------
# Übernahme aus Bestandsführung.accdb
# ---------------------------------------------------------------------------

def _liste(v: Any) -> list[str]:
    return [x.strip() for x in str(v or "").split("&") if x.strip()]


def _datum(s: str) -> dt.datetime | None:
    s = s.strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


ZUSTAND_ALT = {"neu": NEU, "gebraucht": GEBRAUCHT, "aktiv": AKTIV, "bereit zum sandstrahlen": STRAHLEN,
               "entsorgt": ENTSORGT}


def importiere_access(repo: RohrRepo, zeilen: Iterable[dict[str, Any]]) -> dict[str, Any]:
    """Zeilen aus Tabelle1 der Access-DB übernehmen. Text-Listen (" & ") werden zu Ereignissen.
    Unlesbare/kaputte Zeilen werden übersprungen und gemeldet. Mehrfacher Import ist sicher (ALT_ID)."""
    bericht: dict[str, Any] = {"uebernommen": 0, "uebersprungen": [], "vorhanden": 0, "sand": None}
    with repo.engine.begin() as c:
        schon = {r[0] for r in c.execute(sa.select(RX_ROHRSATZ.c.ALT_ID).where(RX_ROHRSATZ.c.ALT_ID.is_not(None)))}
        for z in zeilen:
            alt_id = z.get("ID")
            if (z.get("Bezeichnung") or "").strip().lower() == "sand":
                bericht["sand"] = int(z.get("Anzahl") or 0)
                continue
            zustand = ZUSTAND_ALT.get(str(z.get("Zustand") or "").strip().lower())
            masse = str(z.get("Maße") or "").strip()
            groesse = str(z.get("Werkzeuggröße") or "").strip().lower()
            art = str(z.get("Werkzeugart") or "Rohr").strip() or "Rohr"
            if zustand is None or not masse or groesse not in GROESSEN or art not in ("Rohr", "Kern"):
                bericht["uebersprungen"].append(f"ID {alt_id}: {z.get('Bezeichnung')!r} (unvollständig/beschädigt)")
                continue
            if alt_id in schon:
                bericht["vorhanden"] += 1
                continue
            typ = repo.typ_finden_oder_anlegen(c, masse, groesse, art)
            meter_zyklen = [float(z.get(f"Meter{i}") or 0) for i in range(1, 6)]
            sand = int(z.get("Sand") or 0)
            ort = str(z.get("Ort") or "-").strip() or "-"
            anlage = anlage_aus_ort(ort) if zustand == AKTIV else None
            auftraege, materialien = _liste(z.get("Auftragsnummer")), _liste(z.get("Material"))
            einbau = [d for d in map(_datum, _liste(z.get("Einbau"))) if d]
            eingang = _datum(str(z.get("Eingangsdatum") or "")) or None
            sid = int(c.execute(RX_ROHRSATZ.insert().values(
                BEZEICHNUNG=str(z.get("Bezeichnung") or bezeichnung(masse, groesse, int(z.get("Satz") or 0), art)),
                TYP_ID=typ, SATZ=int(z.get("Satz") or 0), EINGANG=eingang.date() if eingang else None,
                ZUSTAND=zustand, ORT=f"Extruder {anlage}" if anlage else ort, ANLAGE=anlage, SANDSTRAHLUNGEN=sand,
                METER_GESAMT=sum(meter_zyklen),
                # Meter des laufenden Zyklus: Excel schrieb in Meter<Sand>
                METER_ZYKLUS=meter_zyklen[sand - 1] if 1 <= sand <= 5 else 0,
                AUFTRAG=auftraege[-1] if auftraege and zustand == AKTIV else None,
                MATERIAL=materialien[-1] if materialien and zustand == AKTIV else None,
                EINGEBAUT_AM=einbau[-1] if einbau and zustand == AKTIV else None,
                ENTSORGT_AM=_datum(str(z.get("Entsorgungsdatum") or "")),
                ENTSORGUNGSGRUND=(str(z.get("Entsorgungsgrund") or "").strip() or None),
                BEMERKUNG=(str(z.get("Bemerkung") or "").strip() or None), ALT_ID=alt_id)).inserted_primary_key[0])

            ev: list[tuple[dt.datetime, str, dict[str, Any]]] = []
            if eingang:
                ev.append((eingang, "angelegt", {}))
            strahl_daten = sorted(d for d in map(_datum, _liste(z.get("StrahlungsDatum"))) if d)
            for d in strahl_daten:
                ev.append((d, "sandgestrahlt", {}))
            # Meter<k> = produziert im k-ten Zyklus (nach der k-ten Strahlung, VBA: "Meter" & Sand).
            # Zeitpunkt: kurz vor der nächsten Strahlung bzw. der Entsorgung, sonst jetzt.
            ende = _datum(str(z.get("Entsorgungsdatum") or "")) or dt.datetime.now()
            for k, m in enumerate(meter_zyklen, start=1):
                if not m:
                    continue
                zeit = strahl_daten[k] if k < len(strahl_daten) else ende
                ev.append((zeit - dt.timedelta(minutes=1), "meter",
                           {"meter": m, "bemerkung": f"Meter{k} aus Access (Zyklus {k})"}))
            for i, d in enumerate(einbau):
                ev.append((d.replace(hour=6), "eingebaut", {
                    "auftrag": auftraege[i] if i < len(auftraege) else None,
                    "material": materialien[i] if i < len(materialien) else None}))
            # Ausbau-Liste ist im Altsystem unzuverlässig (VBA überschrieb sie mit der Einbau-Liste) -> nicht importiert
            if z.get("Entsorgungsdatum"):
                d = _datum(str(z["Entsorgungsdatum"]))
                if d:
                    ev.append((d.replace(hour=23), "entsorgt", {"grund": z.get("Entsorgungsgrund")}))
            for zeit, art_ev, werte in sorted(ev, key=lambda e: e[0]):
                repo._ereignis(c, sid, art_ev, zeit=zeit, quelle="import", **werte)
            bericht["uebernommen"] += 1
        if bericht["sand"] is not None and not c.execute(
                sa.select(RX_LAGERARTIKEL.c.ID).where(RX_LAGERARTIKEL.c.NAME == "Sand")).first():
            c.execute(RX_LAGERARTIKEL.insert().values(NAME="Sand", BESTAND=bericht["sand"], MINDESTBESTAND=5,
                                                      EINHEIT="Säcke"))
    return bericht


ACCESS_ODBC_TREIBER = "Microsoft Access Driver (*.mdb, *.accdb)"


def access_tabellen(pfad: str, namen: Iterable[str]) -> dict[str, tuple[list[str], list[dict[str, Any]]]]:
    """Liest Tabellen aus einer .accdb: zuerst mit dem Paket access-parser (plattformunabhängig), sonst unter
    Windows über den Microsoft-Access-ODBC-Treiber (bei Office meist vorhanden; 64-bit wie Python)."""
    namen = list(namen)
    try:
        from access_parser import AccessParser
    except ImportError:
        AccessParser = None  # type: ignore[assignment,misc]
    if AccessParser is not None:
        db = AccessParser(pfad)
        out: dict[str, tuple[list[str], list[dict[str, Any]]]] = {}
        for name in namen:
            if name in db.catalog:
                t = db.parse_table(name)
                spalten = list(t)
                anzahl = len(t[spalten[0]]) if spalten else 0
                out[name] = (spalten, [{sp: t[sp][i] for sp in spalten} for i in range(anzahl)])
        return out
    try:
        import pyodbc
    except ImportError as e:  # pragma: no cover
        raise RuntimeError("Für den Access-Import: pip install access-parser oder pyodbc") from e
    if ACCESS_ODBC_TREIBER not in pyodbc.drivers():
        raise RuntimeError(
            "Access-Datei kann nicht gelesen werden: weder das Paket access-parser noch der ODBC-Treiber "
            f"'{ACCESS_ODBC_TREIBER}' ist vorhanden. Lösung: 'pip install access-parser' (Python bis 3.13) oder die "
            "'Microsoft Access Database Engine' (64-bit) über die IT installieren lassen.")
    con = pyodbc.connect(f"DRIVER={{{ACCESS_ODBC_TREIBER}}};DBQ={pfad};", autocommit=True)
    try:
        cur = con.cursor()
        vorhanden = {r.table_name for r in cur.tables(tableType="TABLE")}
        out = {}
        for name in namen:
            if name not in vorhanden:
                continue
            cur.execute(f"SELECT * FROM [{name}]")
            spalten = [d[0] for d in cur.description]
            out[name] = (spalten, [dict(zip(spalten, r)) for r in cur.fetchall()])
        return out
    finally:
        con.close()


def lese_accdb(pfad: str) -> list[dict[str, Any]]:
    tabellen = access_tabellen(pfad, ["Tabelle1"])
    if "Tabelle1" not in tabellen:
        raise RuntimeError("In der Access-Datei fehlt die Tabelle 'Tabelle1'")
    return tabellen["Tabelle1"][1]


def archiviere_access(engine: Engine, pfad: str, tabellen: Iterable[str] = ("Tabelle1", "Protokoll")) -> dict[str, int]:
    """1:1-Kopie der Access-Tabellen nach MSSQL (RX_Alt_<Tabelle>, alle Spalten als Text).

    Damit kann die .accdb nach der Übernahme stillgelegt werden, ohne dass Daten verloren gehen. Ein zweiter Lauf
    ersetzt die Archivtabelle vollständig (sie ist nur Ablage, nicht Arbeitsgrundlage)."""

    def text(v: Any) -> str | None:
        if v is None:
            return None
        if isinstance(v, (bytes, bytearray)):
            return v.hex()
        return str(v)

    ergebnis: dict[str, int] = {}
    for name, (spalten, zeilen_roh) in access_tabellen(pfad, tabellen).items():
        md = sa.MetaData()
        ziel = sa.Table(f"RX_Alt_{name}", md, *[sa.Column(sp, sa.UnicodeText) for sp in spalten])
        ziel.drop(engine, checkfirst=True)
        ziel.create(engine)
        zeilen = [{sp: text(z.get(sp)) for sp in spalten} for z in zeilen_roh]
        if zeilen:
            with engine.begin() as c:
                c.execute(ziel.insert(), zeilen)
        ergebnis[f"RX_Alt_{name}"] = len(zeilen)
    return ergebnis
