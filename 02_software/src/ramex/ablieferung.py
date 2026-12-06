"""Ablieferungen – Python-Version der Blätter "Aufträge abgeliefert" und "Gesamtergebnis der Aufträge".

Je Ablieferung: Datum, wer, Teillieferung ja/nein, Teil, FA, Liefermenge, Ausschuss, Extruder, Rohstoff,
Soll-Menge, Rohstoff Soll/Ist (kg), Ist gewogen, Bemerkung. Das Gesamtergebnis je Auftrag wird nicht mehr
gepflegt, sondern berechnet – ebenso Ausschussquote und Rohstoffabweichung je Monat, Extruder und Teil.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .db import metadata

RX_ABLIEFERUNG = sa.Table(
    "RX_Ablieferung", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("DATUM", sa.Date, index=True),
    sa.Column("NAME", sa.Unicode(100)),
    sa.Column("TEILLIEFERUNG", sa.Boolean, nullable=False, default=False),
    sa.Column("TEILENUMMER", sa.Unicode(50)),
    sa.Column("FA", sa.Unicode(30), index=True),
    sa.Column("MENGE", sa.Float),                 # Liefermenge (Excel: "Lieferung")
    sa.Column("AUSSCHUSS", sa.Float),
    sa.Column("ANLAGE", sa.String(30)),
    sa.Column("ROHSTOFF", sa.Unicode(60)),
    sa.Column("SOLL", sa.Float),                  # Soll-Menge des Auftrags
    sa.Column("ROHSTOFF_SOLL_KG", sa.Float),
    sa.Column("ROHSTOFF_IST_KG", sa.Float),
    sa.Column("GEWOGEN_KG", sa.Float),
    sa.Column("BEMERKUNG", sa.Unicode(500)),
    sa.Column("QUELLE", sa.String(20), nullable=False, default="manuell"),   # manuell | excel
    sa.Column("ERFASST_AM", sa.DateTime, nullable=False),
    sa.Column("ERFASST_VON", sa.Unicode(100)),
)
ABLIEFERUNG_TABELLEN = [RX_ABLIEFERUNG]
ZAHLEN = ("MENGE", "AUSSCHUSS", "SOLL", "ROHSTOFF_SOLL_KG", "ROHSTOFF_IST_KG", "GEWOGEN_KG")


class AblieferungFehler(ValueError):
    pass


def zahl(w: Any) -> float | None:
    """Excel-Werte wie 1100, '31,5', '250 Stück', '20m', '12+130', '-', 'ohne' -> Zahl oder None."""
    if w is None or isinstance(w, bool):
        return None
    if isinstance(w, (int, float)):
        return float(w)
    if isinstance(w, (dt.date, dt.datetime)):
        return None
    s = str(w).strip().lower().replace(",", ".")
    teile = re.findall(r"-?\d+(?:\.\d+)?", s)
    if not teile:
        return None
    if "+" in s:
        return sum(float(t) for t in teile)
    return float(teile[0])


def datum(w: Any) -> dt.date | None:
    if isinstance(w, dt.datetime):
        d = w.date()
    elif isinstance(w, dt.date):
        d = w
    elif isinstance(w, str):
        m = re.fullmatch(r"\s*(\d{1,2})\.(\d{1,2})\.(\d{2}|\d{4})\s*", w)
        if not m:
            return None
        j = int(m.group(3))
        try:
            d = dt.date(j + 2000 if j < 100 else j, int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    else:
        return None
    return d if d.year >= 2000 else None


@dataclass
class Summe:
    menge: float = 0.0
    ausschuss: float = 0.0
    soll: float = 0.0
    roh_soll: float = 0.0
    roh_ist: float = 0.0
    anzahl: int = 0
    roh_unplausibel: int = 0

    def add(self, r: dict[str, Any]) -> None:
        self.menge += r["MENGE"] or 0
        self.ausschuss += r["AUSSCHUSS"] or 0
        self.anzahl += 1
        s, i = r["ROHSTOFF_SOLL_KG"], r["ROHSTOFF_IST_KG"]
        if s and i:                                           # nur vergleichbare Paare
            if not 1 / 3 <= i / s <= 3:                       # Tippfehler wie 449008 statt 449,008
                self.roh_unplausibel += 1
                return
            self.roh_soll += s
            self.roh_ist += i

    @property
    def quote(self) -> float | None:
        gesamt = self.menge + self.ausschuss
        return self.ausschuss / gesamt * 100 if gesamt else None

    @property
    def roh_abweichung(self) -> float | None:
        return (self.roh_ist - self.roh_soll) / self.roh_soll * 100 if self.roh_soll else None


def zeitpunkt(r: dict[str, Any]) -> dt.datetime | dt.date | None:
    """Wann geliefert: Datum mit Uhrzeit der Erfassung, wenn am selben Tag erfasst (Lager, Formular, Chat);
    sonst nur das Datum (z. B. aus der Excel übernommen oder nachträglich erfasst)."""
    d, erf = r.get("DATUM"), r.get("ERFASST_AM")
    if r.get("QUELLE") != "excel" and erf is not None and (d is None or erf.date() == d):
        return erf
    return d


def herkunft(r: dict[str, Any]) -> str:
    if r.get("QUELLE") == "excel":
        return "Excel"
    if str(r.get("ERFASST_VON") or "").endswith("(Chat)"):
        return "Chat"
    if str(r.get("BEMERKUNG") or "").startswith("aus Lager"):
        return "Lager"
    return "Formular"


def position(r: dict[str, Any]) -> dict[str, Any]:
    """Eine Ablieferung für die Anzeige (Einzelposition)."""
    bem = str(r.get("BEMERKUNG") or "")
    faecher = bem.split("·")[0].replace("aus Lager:", "").strip() if bem.startswith("aus Lager") else ""
    return {**r, "zeit": zeitpunkt(r), "mit_uhrzeit": isinstance(zeitpunkt(r), dt.datetime),
            "herkunft": herkunft(r), "faecher": faecher, "ohne_freigabe": "OHNE FREIGABE" in bem}


class AblieferungRepo:
    def __init__(self, engine: Engine):
        self.engine = engine

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=ABLIEFERUNG_TABELLEN)

    @staticmethod
    def _zeile(werte: dict[str, Any], quelle: str) -> dict[str, Any]:
        d = {"DATUM": datum(werte.get("datum")) if not isinstance(werte.get("datum"), str) or "." in werte["datum"]
             else _iso(werte["datum"]),
             "NAME": _t(werte.get("name"), 100), "TEILLIEFERUNG": bool(werte.get("teillieferung")),
             "TEILENUMMER": _t(werte.get("teilenummer"), 50), "FA": _t(werte.get("fa"), 30),
             "ANLAGE": _t(werte.get("anlage"), 30), "ROHSTOFF": _t(werte.get("rohstoff"), 60),
             "BEMERKUNG": _t(werte.get("bemerkung"), 500)}
        for z in ZAHLEN:
            roh = werte.get(z.lower())
            d[z] = zahl(roh)
            if roh not in (None, "") and d[z] is None and quelle == "manuell":
                raise AblieferungFehler(f"{z.replace('_', ' ').title()}: bitte eine Zahl eingeben")
        if quelle == "manuell":
            if not d["FA"] and not d["TEILENUMMER"]:
                raise AblieferungFehler("FA oder Teilenummer angeben")
            if d["MENGE"] is None and d["AUSSCHUSS"] is None:
                raise AblieferungFehler("Liefermenge oder Ausschuss angeben")
            if d["DATUM"] is None:
                d["DATUM"] = dt.date.today()
        return d

    def speichern(self, ab_id: int | None, werte: dict[str, Any], *, benutzer: str = "", quelle: str = "manuell") -> int:
        d = self._zeile(werte, quelle)
        with self.engine.begin() as c:
            if ab_id is None:
                return int(c.execute(RX_ABLIEFERUNG.insert().values(
                    QUELLE=quelle, ERFASST_AM=dt.datetime.now(), ERFASST_VON=benutzer[:100] or None, **d)
                ).inserted_primary_key[0])
            c.execute(RX_ABLIEFERUNG.update().where(RX_ABLIEFERUNG.c.ID == ab_id).values(**d))
            return ab_id

    def loeschen(self, ab_id: int) -> None:
        with self.engine.begin() as c:
            c.execute(RX_ABLIEFERUNG.delete().where(RX_ABLIEFERUNG.c.ID == ab_id))

    def eintrag(self, ab_id: int) -> dict[str, Any] | None:
        with self.engine.connect() as c:
            r = c.execute(sa.select(RX_ABLIEFERUNG).where(RX_ABLIEFERUNG.c.ID == ab_id)).mappings().first()
        return dict(r) if r else None

    def liste(self, *, von: dt.date | None = None, bis: dt.date | None = None, anlage: str = "", suche: str = "",
              limit: int | None = None) -> list[dict[str, Any]]:
        q = sa.select(RX_ABLIEFERUNG).order_by(RX_ABLIEFERUNG.c.DATUM.desc(), RX_ABLIEFERUNG.c.ID.desc())
        if von:
            q = q.where(RX_ABLIEFERUNG.c.DATUM >= von)
        if bis:
            q = q.where(RX_ABLIEFERUNG.c.DATUM <= bis)
        if anlage:
            q = q.where(RX_ABLIEFERUNG.c.ANLAGE == anlage)
        if suche:
            m = f"%{suche.strip()}%"
            q = q.where(sa.or_(RX_ABLIEFERUNG.c.FA.ilike(m), RX_ABLIEFERUNG.c.TEILENUMMER.ilike(m),
                               RX_ABLIEFERUNG.c.ROHSTOFF.ilike(m)))
        if limit:
            q = q.limit(limit)
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]

    def auswertung(self, **filter_: Any) -> dict[str, Any]:
        """Gesamt, je Monat, je Extruder, je Teil und je Auftrag (= früheres Blatt "Gesamtergebnis")."""
        rows = self.liste(**filter_)
        gesamt, monat, extruder, teil, auftrag = Summe(), {}, {}, {}, {}
        for r in rows:
            gesamt.add(r)
            if r["DATUM"]:
                monat.setdefault(r["DATUM"].strftime("%Y-%m"), Summe()).add(r)
            extruder.setdefault(r["ANLAGE"] or "–", Summe()).add(r)
            teil.setdefault(r["TEILENUMMER"] or "–", Summe()).add(r)
            if r["FA"]:
                a = auftrag.setdefault(r["FA"], {"summe": Summe(), "teil": r["TEILENUMMER"], "anlage": r["ANLAGE"],
                                                 "soll": None, "datum": r["DATUM"], "offen": False, "positionen": []})
                a["summe"].add(r)
                a["positionen"].append(position(r))
                a["soll"] = a["soll"] or r["SOLL"]
                if r["DATUM"] and (a["datum"] is None or r["DATUM"] > a["datum"]):
                    a["datum"] = r["DATUM"]
        for fa, a in auftrag.items():          # nur Teillieferungen bisher -> Auftrag noch offen
            a["offen"] = all(r["TEILLIEFERUNG"] for r in rows if r["FA"] == fa)
            a["positionen"].sort(key=lambda p: (p["zeit"] if isinstance(p["zeit"], dt.datetime) else
                                                dt.datetime.combine(p["zeit"], dt.time()) if p["zeit"] else dt.datetime.min))
        nach = lambda d: sorted(d.items(), key=lambda x: -(x[1].menge + x[1].ausschuss))  # noqa: E731
        return {"gesamt": gesamt, "monate": sorted(monat.items()), "extruder": nach(extruder),
                "teile": nach(teil), "auftraege": sorted(auftrag.items(), key=lambda x: x[1]["datum"] or dt.date.min,
                                                          reverse=True), "anzahl": len(rows)}

    def fuer_fa(self, fa: str) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(sa.select(RX_ABLIEFERUNG).where(RX_ABLIEFERUNG.c.FA == fa)
                                               .order_by(RX_ABLIEFERUNG.c.DATUM)).mappings()]


def _t(v: Any, n: int) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = re.sub(r"\s+", " ", str(v)).strip()[:n]
    return s or None


def _iso(s: str) -> dt.date | None:
    try:
        return dt.date.fromisoformat(s.strip()) if s.strip() else None
    except ValueError:
        raise AblieferungFehler("Datum: bitte als TT.MM.JJJJ eingeben")


# ---------------------------------------------------------------------- Import
def importiere_ablieferungen(datei: str | Path, ab: AblieferungRepo,
                             blatt: str = "Aufträge abgeliefert") -> dict[str, int]:
    """Alle Zeilen der Excel übernehmen. Ein erneuter Import ersetzt die zuvor aus der Excel übernommenen
    Zeilen (Quelle "excel"); in RAMEX erfasste Ablieferungen bleiben."""
    import openpyxl
    wb = openpyxl.load_workbook(datei, data_only=True, read_only=True)
    if blatt not in wb.sheetnames:
        raise AblieferungFehler(f"Blatt „{blatt}“ nicht gefunden")
    zeilen = []
    ohne_datum = 0
    for r in wb[blatt].iter_rows(min_row=2, values_only=True):
        r = list(r) + [None] * 14
        if r[3] in (None, ""):
            continue
        d = datum(r[0])
        ohne_datum += d is None
        ex = zahl(r[7])
        anlage = f"EX{int(ex)}" if ex else None
        tl = str(r[2] or "").strip().lower()
        zeilen.append({"datum": d, "name": r[1], "teillieferung": tl in ("x", "ja", "j", "1"),
                       "teilenummer": r[3], "fa": r[4] if not isinstance(r[4], dt.datetime) else None,
                       "menge": r[5], "ausschuss": r[6], "anlage": anlage,
                       "rohstoff": r[8], "soll": r[9], "rohstoff_soll_kg": r[10], "rohstoff_ist_kg": r[11],
                       "gewogen_kg": r[12], "bemerkung": r[13] if isinstance(r[13], str) else None})
    jetzt = dt.datetime.now()
    with ab.engine.begin() as c:            # ganz oder gar nicht
        c.execute(RX_ABLIEFERUNG.delete().where(RX_ABLIEFERUNG.c.QUELLE == "excel"))
        if zeilen:
            c.execute(RX_ABLIEFERUNG.insert(), [ab._zeile(z, "excel") | {"QUELLE": "excel", "ERFASST_AM": jetzt,
                                                                        "ERFASST_VON": "import"} for z in zeilen])
    return {"zeilen": len(zeilen), "ohne_datum": ohne_datum}
