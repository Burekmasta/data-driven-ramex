"""Stangenlager: Waben aus Rohren (Fächern), in die die produzierten Stangen gelegt werden.

Jede Einlagerung ist eine Buchung: so viele Stangen einer Anlage / eines Auftrags / einer Charge in einem Fach
(oder auf dem Wagen). Die Buchung hängt an der Probe (PID) dieser Produktion. Kommt das Prüfergebnis, ist das
Fach sofort grün (i.O.) oder rot (n.i.O.) – vorher blau (Prüfung ausstehend).

Daraus ergeben sich Bestand (Stück, Meter), freigegebene und gesperrte Menge, Ausschussquote und -gründe.

Reihen mit Ring (Einsatz mit zwei Stegen) sind je Fach in drei Schichten geteilt: links Früh-, Mitte Spät-,
rechts Nachtschicht. So sieht man am Regal und hier, welche Schicht wie viel produziert hat. Die Schicht einer
Buchung wird beim Einlagern aus der Uhrzeit bestimmt (Früh ab 6 Uhr, je 8 Stunden) oder von Hand gewählt.

Vorbereitet für später:
  * Kamera/KI zählt die Stangen je Fach -> POST /api/lager/{id}/zaehlung (Quelle "kamera")
  * LED je Fach zeigt den Prüfstatus -> GET /api/lager/{id} liefert Farbe und LED-Adresse je Fach
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Connection, Engine

from .db import RX_PROBE, RX_PRUEFAUFTRAG, anlage_ist, metadata

RX_LAGER = sa.Table(
    "RX_Lager", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("NAME", sa.Unicode(100), nullable=False, unique=True),
    sa.Column("BEREICH_ID", sa.Integer),
    sa.Column("REIHEN", sa.Integer, nullable=False),
    sa.Column("FAECHER", sa.Integer, nullable=False),               # Fächer je Reihe
    sa.Column("VERSATZ", sa.Boolean, nullable=False, default=True),  # jede zweite Reihe halb versetzt (Wabe)
    sa.Column("STANGENLAENGE_M", sa.Float, nullable=False, default=2.0),
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
    sa.Column("SPALTEN_NAMEN", sa.Unicode(200)),     # Beschriftung der Spalten, z. B. "Mo,Di,Mi,Do,Fr,Sa"
)

RX_LAGER_REIHE = sa.Table(        # optional: Reihe gehört zu einer Anlage (wie die Schilder links am Regal)
    "RX_LagerReihe", metadata,
    sa.Column("LAGER_ID", sa.Integer, sa.ForeignKey("RX_Lager.ID"), primary_key=True),
    sa.Column("REIHE", sa.Integer, primary_key=True),
    sa.Column("ANLAGE", sa.String(30)),
    sa.Column("BEZEICHNUNG", sa.Unicode(60)),
    sa.Column("SCHICHTEN", sa.Boolean),              # Fächer mit Ring: links Früh, Mitte Spät, rechts Nacht
)

RX_LAGER_FACH = sa.Table(         # vorbereitet: Zuordnung Fach -> LED / Kamerabereich
    "RX_LagerFach", metadata,
    sa.Column("LAGER_ID", sa.Integer, sa.ForeignKey("RX_Lager.ID"), primary_key=True),
    sa.Column("REIHE", sa.Integer, primary_key=True),
    sa.Column("SPALTE", sa.Integer, primary_key=True),
    sa.Column("LED_ADRESSE", sa.Unicode(30)),
    sa.Column("KAMERA_BEREICH", sa.Unicode(60)),
    sa.Column("GESPERRT", sa.Boolean, nullable=False, default=False),   # Fach defekt / nicht belegen
)

RX_LAGER_BUCHUNG = sa.Table(
    "RX_LagerBuchung", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("LAGER_ID", sa.Integer, sa.ForeignKey("RX_Lager.ID"), nullable=False),
    sa.Column("ORT", sa.String(20), nullable=False),        # fach | wagen | entnommen | ausschuss
    sa.Column("REIHE", sa.Integer),
    sa.Column("SPALTE", sa.Integer),
    sa.Column("ANLAGE", sa.String(30)),
    sa.Column("AUFTRAG", sa.Unicode(30)),
    sa.Column("TEILENUMMER", sa.Unicode(50)),
    sa.Column("CHARGE", sa.Unicode(50)),
    sa.Column("PROBEID", sa.String(20)),
    sa.Column("STUECK", sa.Integer, nullable=False),
    sa.Column("LAENGE_M", sa.Float, nullable=False),         # je Stange
    sa.Column("EINGELAGERT_AM", sa.DateTime, nullable=False),
    sa.Column("EINGELAGERT_VON", sa.Unicode(100)),
    sa.Column("QUELLE", sa.String(20), nullable=False, default="manuell"),   # manuell | kamera
    sa.Column("ABGANG_AM", sa.DateTime),
    sa.Column("ABGANG_VON", sa.Unicode(100)),
    sa.Column("ABGANG_GRUND", sa.Unicode(100)),
    sa.Column("BEMERKUNG", sa.Unicode(500)),
    sa.Column("SCHICHT", sa.String(1)),               # F | S | N (nur in Reihen mit Ring)
    sa.Index("ix_RX_LagerBuchung_ORT", "LAGER_ID", "ORT"),
)

LAGER_TABELLEN = [RX_LAGER, RX_LAGER_REIHE, RX_LAGER_FACH, RX_LAGER_BUCHUNG]
# später ergänzte Spalten: in bestehenden Datenbanken per ALTER TABLE nachgezogen (nur hinzufügen)
NEUE_SPALTEN = [("RX_Lager", "SPALTEN_NAMEN", "NVARCHAR(200)"), ("RX_LagerReihe", "SCHICHTEN", "BIT"),
                ("RX_LagerBuchung", "SCHICHT", "VARCHAR(1)")]

SCHICHTEN = {"F": "Früh", "S": "Spät", "N": "Nacht"}      # Reihenfolge = links, Mitte, rechts im Ring


def schicht_von(zeit: dt.datetime, beginn_h: float = 6.0) -> str:
    """Schicht zu einer Uhrzeit: Früh ab beginn_h, Spät 8 h später, Nacht 16 h später."""
    h = (zeit.hour + zeit.minute / 60 - beginn_h) % 24
    return "F" if h < 8 else "S" if h < 16 else "N"

# Regale am RAM-Stangenlager (Stand Fotos Dezember 2026; Reihe 1 = oben, Fach 1 = links).
# Name, Reihen, Fächer je Reihe, Wabe, Reihen mit Ring (3 Schichten), Spaltenbeschriftung
REGALE_RAM = [
    ("Regal 1", 10, 12, True, range(1, 7), ""),
    ("Regal 2", 10, 12, True, range(1, 5), ""),
    ("Regal 3", 10, 12, True, range(1, 5), ""),
    ("Musterregal", 12, 6, False, range(0), "Mo,Di,Mi,Do,Fr,Sa"),
]

IM_LAGER = ("fach", "wagen")
STATUS_TEXT = {"leer": "Fach leer", "ausstehend": "Prüfung ausstehend", "nio": "Prüfung n.i.O.",
               "io": "Prüfung i.O.", "ohne": "ohne Probe"}
STATUS_FARBE = {"leer": "#000000", "ausstehend": "#0000FF", "nio": "#FF0000", "io": "#00FF00", "ohne": "#FFFFFF"}
AUSSCHUSSGRUENDE = ["Prüfung n.i.O.", "Maßabweichung", "Oberfläche / Optik", "Verunreinigung", "Beschädigt",
                    "Sonstiges"]
ABGAENGE = {"versand": "Versand", "weiter": "Weiterverarbeitung", "umbuchung": "Korrektur"}


class LagerFehler(ValueError):
    pass


@dataclass
class Buchung:
    id: int
    ort: str
    reihe: int | None
    spalte: int | None
    anlage: str
    auftrag: str
    teilenummer: str
    charge: str
    probeid: str
    stueck: int
    laenge_m: float
    eingelagert_am: dt.datetime
    status: str = "ohne"
    pruef_text: str = ""
    quelle: str = "manuell"
    bemerkung: str = ""
    abgang_grund: str = ""
    abgang_am: dt.datetime | None = None
    schicht: str = ""

    @property
    def meter(self) -> float:
        return self.stueck * self.laenge_m

    @property
    def schicht_sicher(self) -> str:
        """Gespeicherte Schicht, sonst aus der Einlagerzeit."""
        return self.schicht or (schicht_von(self.eingelagert_am) if isinstance(self.eingelagert_am, dt.datetime)
                                else "")


@dataclass
class Fach:
    reihe: int
    spalte: int
    buchungen: list[Buchung] = field(default_factory=list)
    led: str = ""
    gesperrt: bool = False
    schichten: bool = False          # Ring: drei Schichtfächer

    @property
    def je_schicht(self) -> dict[str, dict[str, Any]]:
        """F/S/N -> Stück, Meter, Status (schlechtester) – nur sinnvoll bei Fächern mit Ring."""
        out = {}
        for k in SCHICHTEN:
            teil = Fach(self.reihe, self.spalte, [b for b in self.buchungen if b.schicht_sicher == k])
            out[k] = {"stueck": teil.stueck, "meter": teil.meter, "status": teil.status}
        return out

    @property
    def stueck(self) -> int:
        return sum(b.stueck for b in self.buchungen)

    @property
    def meter(self) -> float:
        return sum(b.meter for b in self.buchungen)

    @property
    def status(self) -> str:
        """Schlechtester Zustand im Fach gewinnt: n.i.O. vor ausstehend vor ohne Probe vor i.O."""
        if not self.buchungen:
            return "leer"
        for s in ("nio", "ausstehend", "ohne", "io"):
            if any(b.status == s for b in self.buchungen):
                return s
        return "ohne"


def _int(w: Any, name: str, mini: int = 0) -> int:
    try:
        n = int(str(w).strip())
    except (TypeError, ValueError):
        raise LagerFehler(f"{name}: bitte eine ganze Zahl eingeben")
    if n < mini:
        raise LagerFehler(f"{name} muss mindestens {mini} sein")
    return n


def _zahl(w: Any, name: str) -> float:
    try:
        x = float(str(w).strip().replace(",", "."))
    except (TypeError, ValueError):
        raise LagerFehler(f"{name}: bitte eine Zahl eingeben")
    if x <= 0:
        raise LagerFehler(f"{name} muss größer als 0 sein")
    return x


class LagerRepo:
    def __init__(self, engine: Engine):
        self.engine = engine
        self._fehlend: set[tuple[str, str]] | None = None
        self._ohne_probe: dict[tuple[str, str, str, str], float] = {}   # zuletzt vergeblich gesucht
        self._probe_stand: tuple[Any, ...] = ()

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=LAGER_TABELLEN)
        for tabelle, name, typ in NEUE_SPALTEN:
            da = {c["name"].upper() for c in sa.inspect(self.engine).get_columns(tabelle)}
            if name not in da:
                with self.engine.begin() as c:
                    c.execute(sa.text(f"ALTER TABLE {tabelle} ADD {name} {typ} NULL"))
        self._fehlend = None

    def fehlend(self) -> set[tuple[str, str]]:
        """Neue Spalten, die in dieser Datenbank (noch) fehlen – RAMEX läuft dann ohne Schichtfächer weiter."""
        if self._fehlend is None:
            out = set()
            try:
                insp = sa.inspect(self.engine)
                for tabelle, name, _ in NEUE_SPALTEN:
                    if name not in {c["name"].upper() for c in insp.get_columns(tabelle)}:
                        out.add((tabelle, name))
            except Exception:
                out = {(t, n) for t, n, _ in NEUE_SPALTEN}
            self._fehlend = out
        return self._fehlend

    def _sel(self, t: sa.Table) -> sa.Select:
        return sa.select(*[c for c in t.c if (t.name, c.name) not in self.fehlend()])

    def _nur_da(self, t: sa.Table, werte: dict[str, Any]) -> dict[str, Any]:
        return {k: v for k, v in werte.items() if (t.name, k) not in self.fehlend()}

    @property
    def mit_schichten(self) -> bool:
        return ("RX_LagerBuchung", "SCHICHT") not in self.fehlend()

    # ------------------------------------------------------------------ Lager einrichten
    def lager_liste(self, nur_aktiv: bool = True) -> list[dict[str, Any]]:
        q = self._sel(RX_LAGER).order_by(RX_LAGER.c.ID)
        if nur_aktiv:
            q = q.where(RX_LAGER.c.AKTIV == sa.true())
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]

    def lager(self, lager_id: int) -> dict[str, Any] | None:
        with self.engine.connect() as c:
            r = c.execute(self._sel(RX_LAGER).where(RX_LAGER.c.ID == lager_id)).mappings().first()
            if r is None:
                return None
            reihen = {x["REIHE"]: dict(x) for x in c.execute(
                self._sel(RX_LAGER_REIHE).where(RX_LAGER_REIHE.c.LAGER_ID == lager_id)).mappings()}
        return {**dict(r), "reihen": reihen}

    def speichere_lager(self, lager_id: int | None, *, name: str, reihen: Any, faecher: Any, versatz: bool = True,
                        stangenlaenge: Any = 2.0, bereich_id: int | None = None, aktiv: bool = True,
                        reihen_anlagen: dict[int, str] | None = None, reihen_schichten: Any = None,
                        spalten_namen: str | None = None) -> int:
        name = (name or "").strip()
        if not name:
            raise LagerFehler("Name fehlt")
        werte = dict(NAME=name[:100], REIHEN=_int(reihen, "Reihen", 1), FAECHER=_int(faecher, "Fächer je Reihe", 1),
                     VERSATZ=bool(versatz), STANGENLAENGE_M=_zahl(stangenlaenge, "Stangenlänge"),
                     BEREICH_ID=bereich_id, AKTIV=bool(aktiv))
        if spalten_namen is not None:
            werte["SPALTEN_NAMEN"] = ",".join(x.strip() for x in spalten_namen.split(",") if x.strip())[:200] or None
        werte = self._nur_da(RX_LAGER, werte)
        if werte["REIHEN"] > 50 or werte["FAECHER"] > 60:
            raise LagerFehler("Höchstens 50 Reihen und 60 Fächer je Reihe")
        with self.engine.begin() as c:
            doppelt = c.execute(sa.select(RX_LAGER.c.ID).where(RX_LAGER.c.NAME == werte["NAME"])).scalar()
            if doppelt is not None and doppelt != lager_id:
                raise LagerFehler(f"Ein Lager „{name}“ gibt es schon")
            if lager_id is None:
                lager_id = int(c.execute(RX_LAGER.insert().values(**werte)).inserted_primary_key[0])
            else:
                belegt = c.execute(sa.select(sa.func.count()).select_from(RX_LAGER_BUCHUNG).where(
                    RX_LAGER_BUCHUNG.c.LAGER_ID == lager_id, RX_LAGER_BUCHUNG.c.ORT == "fach",
                    sa.or_(RX_LAGER_BUCHUNG.c.REIHE > werte["REIHEN"],
                           RX_LAGER_BUCHUNG.c.SPALTE > werte["FAECHER"]))).scalar()
                if belegt:
                    raise LagerFehler("Fächer außerhalb der neuen Größe sind noch belegt – erst umlagern")
                c.execute(RX_LAGER.update().where(RX_LAGER.c.ID == lager_id).values(**werte))
            if reihen_anlagen is not None or reihen_schichten is not None:
                alt = {x["REIHE"]: x for x in c.execute(self._sel(RX_LAGER_REIHE).where(
                    RX_LAGER_REIHE.c.LAGER_ID == lager_id)).mappings()}
                anl = reihen_anlagen if reihen_anlagen is not None else \
                    {r: x["ANLAGE"] for r, x in alt.items()}
                sch = set(reihen_schichten) if reihen_schichten is not None else \
                    {r for r, x in alt.items() if x.get("SCHICHTEN")}
                c.execute(RX_LAGER_REIHE.delete().where(RX_LAGER_REIHE.c.LAGER_ID == lager_id))
                for reihe in range(1, werte["REIHEN"] + 1):
                    if anl.get(reihe) or reihe in sch:
                        c.execute(RX_LAGER_REIHE.insert().values(**self._nur_da(RX_LAGER_REIHE, dict(
                            LAGER_ID=lager_id, REIHE=reihe, ANLAGE=anl.get(reihe) or None,
                            SCHICHTEN=reihe in sch))))
        return lager_id

    def setze_led(self, lager_id: int, reihe: int, spalte: int, led: str) -> None:
        with self.engine.begin() as c:
            c.execute(RX_LAGER_FACH.delete().where(RX_LAGER_FACH.c.LAGER_ID == lager_id,
                                                   RX_LAGER_FACH.c.REIHE == reihe, RX_LAGER_FACH.c.SPALTE == spalte))
            if led:
                c.execute(RX_LAGER_FACH.insert().values(LAGER_ID=lager_id, REIHE=reihe, SPALTE=spalte,
                                                        LED_ADRESSE=led[:30]))

    # ------------------------------------------------------------------ Prüfstatus
    def _pruefstatus(self, c: Connection, pids: set[str]) -> dict[str, tuple[str, str]]:
        """PID -> (status, Text). n.i.O., sobald eine Prüfung n.i.O. ist; i.O., wenn die Probe frei ist
        oder alle Prüfungen i.O. sind; sonst ausstehend."""
        if not pids:
            return {}
        probe = {r.PROBEID: r.STATUS for r in c.execute(
            sa.select(RX_PROBE.c.PROBEID, RX_PROBE.c.STATUS.label("STATUS")).where(RX_PROBE.c.PROBEID.in_(pids)))}
        auftr: dict[str, list[Any]] = {}
        for r in c.execute(sa.select(RX_PRUEFAUFTRAG.c.PROBEID, RX_PRUEFAUFTRAG.c.PRUEFMETHODE,
                                     RX_PRUEFAUFTRAG.c.STATUS, RX_PRUEFAUFTRAG.c.MELDUNG)
                           .where(RX_PRUEFAUFTRAG.c.PROBEID.in_(pids))):
            auftr.setdefault(r.PROBEID, []).append(r)
        out = {}
        for pid in pids:
            a = auftr.get(pid, [])
            nio = [x for x in a if x.STATUS == "nio"]
            pst = str(probe.get(pid) or "").lower()                     # Bearbeitungsstatus (alt: klein)
            if nio or pst == "gesperrt":
                text = "; ".join(f"{x.PRUEFMETHODE}: {(x.MELDUNG or 'n.i.O.').splitlines()[0]}" for x in nio)
                out[pid] = ("nio", text or "Probe gesperrt")
            elif pst == "frei" or (a and all(x.STATUS == "io" for x in a)):
                out[pid] = ("io", ", ".join(x.PRUEFMETHODE for x in a) + " i.O." if a else "frei")
            elif pid in probe:
                offen = [x.PRUEFMETHODE for x in a if x.STATUS not in ("io", "nio")]
                out[pid] = ("ausstehend", "offen: " + ", ".join(offen) if offen else "Prüfung läuft")
            else:
                out[pid] = ("ohne", f"Probe {pid} nicht gefunden")
        return out

    def _nachtragen(self, c: Connection, rows: list[Any]) -> list[Any]:
        """Buchungen ohne Probe: inzwischen angelegte Probe (gleiche Charge/Auftrag) nachträglich zuordnen."""
        import time
        neu, gefunden = [], {}
        if any(not r["PROBEID"] and r["ORT"] in IM_LAGER and (r["CHARGE"] or r["AUFTRAG"]) for r in rows):
            # neue oder geänderte Proben seit dem letzten vergeblichen Suchen? Dann alles neu suchen
            stand = tuple(c.execute(sa.select(sa.func.count(), sa.func.max(RX_PROBE.c.ERSTELLT_AM))).first() or ())
            if stand != self._probe_stand:
                self._ohne_probe.clear()
                self._probe_stand = stand
        for r in rows:
            if not r["PROBEID"] and r["ORT"] in IM_LAGER and (r["CHARGE"] or r["AUFTRAG"]):
                k = (r["ANLAGE"] or "", r["CHARGE"] or "", r["AUFTRAG"] or "", r["TEILENUMMER"] or "")
                if k not in gefunden:      # gleiche Charge mehrfach im Lager: nur einmal suchen, Fehlschlag 1 min merken
                    gefunden[k] = None if time.monotonic() - self._ohne_probe.get(k, -1e9) < 60 \
                        else self._probe_finden(c, *k)
                    if gefunden[k] is None:
                        self._ohne_probe.setdefault(k, time.monotonic())
                    else:
                        self._ohne_probe.pop(k, None)
                pid = gefunden[k]
                if pid:
                    c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == r["ID"]).values(PROBEID=pid))
                    r = {**dict(r), "PROBEID": pid}
            neu.append(r)
        return neu

    def _buchungen(self, c: Connection, q: sa.Select) -> list[Buchung]:
        rows = list(c.execute(q).mappings())
        if any(not r["PROBEID"] for r in rows):
            with self.engine.begin() as w:
                rows = self._nachtragen(w, rows)
        st = self._pruefstatus(c, {r["PROBEID"] for r in rows if r["PROBEID"]})
        out = []
        for r in rows:
            status, text = st.get(r["PROBEID"], ("ohne", "keine Probe zugeordnet")) if r["PROBEID"] else \
                ("ohne", "keine Probe zugeordnet")
            out.append(Buchung(r["ID"], r["ORT"], r["REIHE"], r["SPALTE"], r["ANLAGE"] or "", r["AUFTRAG"] or "",
                               r["TEILENUMMER"] or "", r["CHARGE"] or "", r["PROBEID"] or "", r["STUECK"],
                               r["LAENGE_M"], r["EINGELAGERT_AM"], status, text, r["QUELLE"] or "manuell",
                               r["BEMERKUNG"] or "", r["ABGANG_GRUND"] or "", r["ABGANG_AM"],
                               r.get("SCHICHT") or ""))
        return out

    def bestand(self, lager_id: int) -> list[Buchung]:
        q = (self._sel(RX_LAGER_BUCHUNG).where(RX_LAGER_BUCHUNG.c.LAGER_ID == lager_id,
                                               RX_LAGER_BUCHUNG.c.ORT.in_(IM_LAGER))
             .order_by(RX_LAGER_BUCHUNG.c.EINGELAGERT_AM, RX_LAGER_BUCHUNG.c.ID))
        with self.engine.connect() as c:
            return self._buchungen(c, q)

    def buchung(self, buchung_id: int) -> Buchung | None:
        with self.engine.connect() as c:
            b = self._buchungen(c, self._sel(RX_LAGER_BUCHUNG).where(RX_LAGER_BUCHUNG.c.ID == buchung_id))
        return b[0] if b else None

    def faecher(self, lager_id: int) -> dict[tuple[int, int], Fach]:
        lg = self.lager(lager_id)
        if lg is None:
            return {}
        out = {(r, s): Fach(r, s, schichten=bool((lg["reihen"].get(r) or {}).get("SCHICHTEN")))
               for r in range(1, lg["REIHEN"] + 1) for s in range(1, lg["FAECHER"] + 1)}
        with self.engine.connect() as c:
            for f in c.execute(sa.select(RX_LAGER_FACH).where(RX_LAGER_FACH.c.LAGER_ID == lager_id)).mappings():
                if (f["REIHE"], f["SPALTE"]) in out:
                    out[(f["REIHE"], f["SPALTE"])].led = f["LED_ADRESSE"] or ""
                    out[(f["REIHE"], f["SPALTE"])].gesperrt = bool(f["GESPERRT"])
        for b in self.bestand(lager_id):
            if b.ort == "fach" and (b.reihe, b.spalte) in out:
                out[(b.reihe, b.spalte)].buchungen.append(b)  # type: ignore[index]
        return out

    # ------------------------------------------------------------------ Buchen
    def _probe_finden(self, c: Connection, anlage: str, charge: str, auftrag: str, teil: str) -> str | None:
        """Die Probe dieser Produktion: gleiche Anlage und Charge, sonst gleicher Auftrag – jeweils die jüngste."""
        for bed in ((RX_PROBE.c.CHARGE == charge) if charge else None,
                    (RX_PROBE.c.AUFTRAG == auftrag) if auftrag else None):
            if bed is None:
                continue
            q = sa.select(RX_PROBE.c.PROBEID).where(bed)
            if anlage:   # Proben aus dem Zwick-Transfer (auch alte VBA-PIDs) haben keinen Extruder
                q = q.where(sa.or_(anlage_ist(RX_PROBE.c.ANLAGE, anlage), RX_PROBE.c.ANLAGE.is_(None)))
            if teil:
                q = q.where(sa.or_(RX_PROBE.c.TEILENUMMER == teil, RX_PROBE.c.TEILENUMMER.is_(None)))
            pid = c.execute(q.order_by(RX_PROBE.c.ERSTELLT_AM.desc(), RX_PROBE.c.PROBEID.desc()).limit(1)).scalar()
            if pid:
                return pid
        return None

    def stangenlaenge(self, teilenummer: str) -> tuple[float | None, str]:
        """Länge einer Stange dieses Teils aus den Stammdaten (eingetragen oder aus den Werkzeugmaßen)."""
        from .stammdaten import RX_TEIL, stangenlaenge
        if not teilenummer:
            return None, ""
        try:
            spalten = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Teil")}
            cols = [RX_TEIL.c[n] for n in ("STANGENLAENGE_M", "WERKZEUG") if n in spalten]
            if not cols:
                return None, ""
            with self.engine.connect() as c:
                r = c.execute(sa.select(*cols).where(RX_TEIL.c.TEILENUMMER == teilenummer)).mappings().first()
        except Exception:
            return None, ""
        return stangenlaenge(dict(r) if r else None)

    def einlagern(self, lager_id: int, *, reihe: int | None, spalte: int | None, anlage: str = "", auftrag: str = "",
                  teilenummer: str = "", charge: str = "", meter: Any = None, stueck: Any = None,
                  laenge_m: Any = None, probeid: str = "", benutzer: str = "", quelle: str = "manuell",
                  bemerkung: str = "", zeit: dt.datetime | None = None, schicht: str = "") -> int:
        """Produzierte Stangen ablegen. Menge als Stück oder als Meter (dann Stück = Meter / Stangenlänge)."""
        lg = self.lager(lager_id)
        if lg is None:
            raise LagerFehler("Lager nicht gefunden")
        if laenge_m not in (None, ""):
            laenge = _zahl(laenge_m, "Stangenlänge")
        else:                                    # je Teilenummer, sonst Standard des Lagers
            laenge = self.stangenlaenge(teilenummer.strip())[0] or float(lg["STANGENLAENGE_M"])
        if stueck not in (None, ""):
            n = _int(stueck, "Stück", 1)
        elif meter not in (None, ""):
            n = round(_zahl(meter, "Meter") / laenge)
            if n < 1:
                raise LagerFehler("Weniger als eine Stange")
        else:
            raise LagerFehler("Bitte Stück oder Meter angeben")
        ort = "wagen" if reihe is None else "fach"
        if ort == "fach" and not (1 <= int(reihe) <= lg["REIHEN"] and 1 <= int(spalte or 0) <= lg["FAECHER"]):  # type: ignore[arg-type]
            raise LagerFehler("Dieses Fach gibt es nicht")
        teilenummer, charge, auftrag, anlage = (x.strip() for x in (teilenummer, charge, auftrag, anlage))
        if not teilenummer:
            raise LagerFehler("Teilenummer fehlt")
        zeit = zeit or dt.datetime.now()
        schicht = (schicht or "").strip().upper()[:1]
        if schicht and schicht not in SCHICHTEN:
            raise LagerFehler("Schicht: F, S oder N")
        if ort == "fach" and not schicht and (lg["reihen"].get(int(reihe)) or {}).get("SCHICHTEN"):  # type: ignore[arg-type]
            schicht = schicht_von(zeit)
        with self.engine.begin() as c:
            pid = probeid.strip() or self._probe_finden(c, anlage, charge, auftrag, teilenummer)
            return int(c.execute(RX_LAGER_BUCHUNG.insert().values(**self._nur_da(RX_LAGER_BUCHUNG, dict(
                SCHICHT=schicht or None, LAGER_ID=lager_id, ORT=ort, REIHE=reihe if ort == "fach" else None,
                SPALTE=spalte if ort == "fach" else None, ANLAGE=anlage or None, AUFTRAG=auftrag or None,
                TEILENUMMER=teilenummer, CHARGE=charge or None, PROBEID=pid, STUECK=n, LAENGE_M=laenge,
                EINGELAGERT_AM=zeit, EINGELAGERT_VON=benutzer[:100] or None,
                QUELLE=quelle[:20], BEMERKUNG=bemerkung[:500] or None)))).inserted_primary_key[0])

    def _offen(self, c: Connection, buchung_id: int) -> Any:
        r = c.execute(self._sel(RX_LAGER_BUCHUNG).where(RX_LAGER_BUCHUNG.c.ID == buchung_id)).mappings().first()
        if r is None or r["ORT"] not in IM_LAGER:
            raise LagerFehler("Buchung nicht im Lager")
        return r

    def _teilen(self, c: Connection, r: Any, stueck: Any) -> int:
        """Nur einen Teil bewegen: Rest bleibt als eigene Buchung am alten Ort."""
        n = r["STUECK"] if stueck in (None, "") else _int(stueck, "Stück", 1)
        if n > r["STUECK"]:
            raise LagerFehler(f"Im Fach liegen nur {r['STUECK']} Stück")
        if n < r["STUECK"]:
            rest = {k: v for k, v in dict(r).items() if k != "ID"}
            rest["STUECK"] = r["STUECK"] - n
            c.execute(RX_LAGER_BUCHUNG.insert().values(**rest))
            c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == r["ID"]).values(STUECK=n))
        return n

    def umlagern(self, buchung_id: int, *, reihe: int | None, spalte: int | None, stueck: Any = None,
                 schicht: str = "") -> None:
        """Stangen in ein anderes Fach (oder auf den Wagen). In einem Fach mit Ring bleibt die Schicht erhalten –
        fehlt sie, gilt die Einlagerzeit; mit schicht lässt sie sich korrigieren."""
        schicht = (schicht or "").strip().upper()[:1]
        if schicht and schicht not in SCHICHTEN:
            raise LagerFehler("Schicht: F, S oder N")
        with self.engine.begin() as c:
            r = self._offen(c, buchung_id)
            lg = c.execute(self._sel(RX_LAGER).where(RX_LAGER.c.ID == r["LAGER_ID"])).mappings().one()
            if reihe is not None and not (1 <= reihe <= lg["REIHEN"] and 1 <= (spalte or 0) <= lg["FAECHER"]):
                raise LagerFehler("Dieses Fach gibt es nicht")
            self._teilen(c, r, stueck)
            werte: dict[str, Any] = dict(ORT="wagen" if reihe is None else "fach", REIHE=reihe,
                                         SPALTE=spalte if reihe is not None else None)
            if schicht:
                werte["SCHICHT"] = schicht
            elif reihe is not None and not r.get("SCHICHT") and isinstance(r["EINGELAGERT_AM"], dt.datetime):
                ring = c.execute(self._sel(RX_LAGER_REIHE).where(RX_LAGER_REIHE.c.LAGER_ID == r["LAGER_ID"],
                                                                 RX_LAGER_REIHE.c.REIHE == reihe)).mappings().first()
                if ring and ring.get("SCHICHTEN"):
                    werte["SCHICHT"] = schicht_von(r["EINGELAGERT_AM"])
            c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == buchung_id).values(
                **self._nur_da(RX_LAGER_BUCHUNG, werte)))

    def abgang(self, buchung_id: int, *, art: str, grund: str = "", stueck: Any = None, benutzer: str = "") -> int:
        """art = 'entnommen' (Versand, Weiterverarbeitung) oder 'ausschuss' (mit Grund)."""
        if art not in ("entnommen", "ausschuss"):
            raise LagerFehler("Unbekannte Buchung")
        if art == "ausschuss" and not grund.strip():
            raise LagerFehler("Bitte den Ausschussgrund wählen")
        with self.engine.begin() as c:
            r = self._offen(c, buchung_id)
            n = self._teilen(c, r, stueck)
            c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == buchung_id).values(
                ORT=art, ABGANG_AM=dt.datetime.now(), ABGANG_VON=benutzer[:100] or None,
                ABGANG_GRUND=grund.strip()[:100] or None))
        return n

    def inhalt(self, lager_id: int, ziele: list[str]) -> list[Buchung]:
        """Alle Buchungen in den gewählten Fächern ('2-5') bzw. auf dem Wagen ('wagen')."""
        faecher = set()
        wagen = False
        for z in ziele:
            z = z.strip().lower()
            if z == "wagen":
                wagen = True
            elif "-" in z:
                r, s = z.split("-", 1)
                if r.isdigit() and s.isdigit():
                    faecher.add((int(r), int(s)))
        return [b for b in self.bestand(lager_id)
                if (b.ort == "fach" and (b.reihe, b.spalte) in faecher) or (b.ort == "wagen" and wagen)]

    def abliefern(self, lager_id: int, ziele: list[str], *, benutzer: str = "") -> list[Buchung]:
        """Inhalt der gewählten Fächer als abgeliefert buchen – die Fächer sind danach leer."""
        inhalt = self.inhalt(lager_id, ziele)
        if not inhalt:
            raise LagerFehler("In den gewählten Fächern liegt nichts")
        jetzt = dt.datetime.now()
        with self.engine.begin() as c:
            for b in inhalt:
                c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == b.id,
                                                          RX_LAGER_BUCHUNG.c.ORT.in_(IM_LAGER)).values(
                    ORT="entnommen", ABGANG_AM=jetzt, ABGANG_VON=benutzer[:100] or None, ABGANG_GRUND="Ablieferung"))
        return inhalt

    def zaehlung(self, lager_id: int, reihe: int, spalte: int, stueck: int, quelle: str = "kamera") -> str:
        """Gezählte Stückzahl eines Fachs übernehmen (vorbereitet für Kamera/KI). Abweichung wird bei der
        jüngsten Buchung des Fachs korrigiert; ein leeres Fach mit Zählung > 0 kann nicht zugeordnet werden."""
        if stueck < 0:
            raise LagerFehler("Stückzahl negativ")
        fach = self.faecher(lager_id).get((reihe, spalte))
        if fach is None:
            raise LagerFehler("Dieses Fach gibt es nicht")
        diff = stueck - fach.stueck
        if diff == 0:
            return "Zählung stimmt"
        if not fach.buchungen:
            raise LagerFehler("Fach ist laut System leer – Stangen erst einlagern (Teil/Charge unbekannt)")
        with self.engine.begin() as c:
            for b in reversed(fach.buchungen):               # jüngste zuerst
                if diff == 0:
                    break
                neu = max(b.stueck + diff, 0)
                diff -= neu - b.stueck
                if neu == 0:
                    c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == b.id).values(
                        ORT="entnommen", ABGANG_AM=dt.datetime.now(), ABGANG_GRUND=f"Zählung ({quelle})"))
                else:
                    c.execute(RX_LAGER_BUCHUNG.update().where(RX_LAGER_BUCHUNG.c.ID == b.id).values(
                        STUECK=neu, QUELLE=quelle[:20]))
        return f"Fach {reihe}-{spalte}: {fach.stueck} -> {stueck} Stück"

    # ------------------------------------------------------------------ Kennzahlen
    def kennzahlen(self, lager_id: int, tage: int = 30) -> dict[str, Any]:
        bestand = self.bestand(lager_id)
        summe = {s: sum(b.meter for b in bestand if b.status == s) for s in ("io", "nio", "ausstehend", "ohne")}
        je_teil: dict[str, dict[str, float]] = {}
        for b in bestand:
            t = je_teil.setdefault(b.teilenummer, {"stueck": 0, "meter": 0.0, "io": 0.0, "nio": 0.0})
            t["stueck"] += b.stueck
            t["meter"] += b.meter
            if b.status in ("io", "nio"):
                t[b.status] += b.meter
        seit = dt.datetime.now() - dt.timedelta(days=tage)
        with self.engine.connect() as c:
            alle = self._buchungen(c, self._sel(RX_LAGER_BUCHUNG).where(
                RX_LAGER_BUCHUNG.c.LAGER_ID == lager_id, RX_LAGER_BUCHUNG.c.EINGELAGERT_AM >= seit))
        produziert = sum(b.meter for b in alle)
        schlecht = [b for b in alle if b.ort == "ausschuss" or (b.ort in IM_LAGER and b.status == "nio")]
        gruende: dict[str, float] = {}
        for b in schlecht:
            g = b.abgang_grund if b.ort == "ausschuss" else "gesperrt, noch im Lager"
            if b.ort == "ausschuss" and g == "Prüfung n.i.O." and b.pruef_text:
                g = f"Prüfung n.i.O. – {b.pruef_text.split(':')[0]}"
            gruende[g] = gruende.get(g, 0.0) + b.meter
        bewertet = sum(b.meter for b in alle if b.status in ("io", "nio") or b.ort == "ausschuss")
        ausschuss_m = sum(b.meter for b in schlecht)
        je_schicht = {k: {"stueck": 0, "meter": 0.0} for k in SCHICHTEN}
        for b in bestand:
            if b.schicht in je_schicht:
                je_schicht[b.schicht]["stueck"] += b.stueck
                je_schicht[b.schicht]["meter"] += b.meter
        return {"stueck": sum(b.stueck for b in bestand), "meter": sum(b.meter for b in bestand), **summe,
                "je_schicht": je_schicht if any(v["stueck"] for v in je_schicht.values()) else None,
                "je_teil": dict(sorted(je_teil.items())), "tage": tage, "produziert_m": produziert,
                "ausschuss_m": ausschuss_m, "quote": (ausschuss_m / bewertet * 100) if bewertet else None,
                "gruende": sorted(gruende.items(), key=lambda g: -g[1]),
                "wagen": [b for b in bestand if b.ort == "wagen"]}

    def abgaenge(self, lager_id: int, limit: int = 50) -> list[Buchung]:
        q = (self._sel(RX_LAGER_BUCHUNG).where(RX_LAGER_BUCHUNG.c.LAGER_ID == lager_id,
                                               RX_LAGER_BUCHUNG.c.ORT.in_(("entnommen", "ausschuss")))
             .order_by(RX_LAGER_BUCHUNG.c.ABGANG_AM.desc()).limit(limit))
        with self.engine.connect() as c:
            return self._buchungen(c, q)


def regale_anlegen(repo: LagerRepo, regale: list[tuple[Any, ...]] = REGALE_RAM) -> list[str]:
    """Regale aus der Vorlage anlegen; vorhandene Namen bleiben unverändert. Gibt die neu angelegten zurück."""
    da = {x["NAME"] for x in repo.lager_liste(nur_aktiv=False)}
    neu = []
    for name, reihen, faecher, wabe, ring, spalten in regale:
        if name in da:
            continue
        repo.speichere_lager(None, name=name, reihen=reihen, faecher=faecher, versatz=wabe, stangenlaenge=2,
                             reihen_schichten=set(ring), spalten_namen=spalten)
        neu.append(name)
    return neu
