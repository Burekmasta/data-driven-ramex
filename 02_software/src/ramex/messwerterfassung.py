"""Messwerterfassung an der Maschine (Zwischenprüfung) – Python-Version der Maschinen-Excel <MaschNr>.xlsm (V9.02).

Logik aus den Modulen Starter.start / Datentransfer, DB_Schnittstelle, Tools.LogikCheck, CPK_Auswertung und
Auftrag.Auftrag_laden. Datenbanken unverändert:

  EKTB_SPC_Teilenummer  Data        Merkmale je Teilenummer (Spalten 7–36: "Übertr|Angabe|Anzahl|Nenn|OTG|UTG|
                                    Grafik|Intervall|IntTol|TolText|Formel|TolPrüf|MerkmalNr|OEG|UEG")
                        Kommentare  KommentESP (Grund der Erststückprüfung)
  EKTB_Messwerte        Messwerte   eine Zeile je Messwert, Messfolge = ID der ersten Zeile der Übertragung
  EKTB_Leistungskennwerte
                        Data        aktueller Auftrag/Teil/Charge + CPK_1..30 je Maschine/Abteilung
                        ZeitArchiv  Zeitstempel je Übertragung (liest der Hallenplan)
                        NioArchiv   Prozesssperre bei n.i.O. und Freigabe mit Maßnahme
                        Settings / EmailTable  Mail-Verteiler

Nicht übernommen (für RAM-Ex nicht aktiv bzw. nur im Excel sinnvoll): SAP-RFC (wird im Code nie aufgerufen),
Textimport/Keyence/Quadra/RWDR-Geräteimporte, Raster-Anzeige, AMD-Filter, ESP-Synchronisierung AMD/CNC,
Stabnummer/Farbmarkierung, Excel-Formelfelder (werden erkannt und gemeldet).
"""
from __future__ import annotations

import datetime as dt
import json
import math
from dataclasses import asdict, dataclass, field
from statistics import mean, stdev
from typing import Any, Iterable

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .db import metadata

# ---------------------------------------------------------------------------
# Eigene Tabelle: aktueller Auftrag je Maschine (im Excel stand das im Blatt "Data")
# ---------------------------------------------------------------------------
RX_MESSAUFTRAG = sa.Table(
    "RX_Messauftrag", metadata,
    sa.Column("ANLAGE", sa.String(30), primary_key=True),
    sa.Column("AUFTRAG", sa.Unicode(30), nullable=False),          # "Completed" = beendet (wie Excel)
    sa.Column("TEILENUMMER", sa.Unicode(50)),                       # mit Zusatz (Excel Data!B3)
    sa.Column("CHARGE", sa.Unicode(50)),
    sa.Column("TEILEDATEN", sa.UnicodeText),                        # Merkmale beim Auftragsstart (JSON)
    sa.Column("UEBERTRAGUNGEN", sa.Integer, nullable=False, default=0),
    sa.Column("CPK", sa.UnicodeText),                               # letzte CPK-Auswertung (JSON)
    sa.Column("GEAENDERT_AM", sa.DateTime),
)

ABGESCHLOSSEN = "Completed"
LOGIK_MAX_ABWEICHUNG = 0.7       # Tools.LogikCheck
FREIGABE_MASSNAHMEN = ("Parameterkorrektur", "Werkzeugwechsel", "Maschineninstandhaltung", "Wiederholmessung")
ZEIT_KOMMENTARE = ("Pause/Mittag", "Werkzeugwechsel", "Rüstzeit", "sonstiger geplanter Stillstand",
                   "ungeplanter Stillstand")    # Excel Data!G2:G6 (fest in der Datei)


class MessFehler(Exception):
    """Fachlicher Abbruch mit Meldung für den Bediener (entspricht den MsgBox-Abbrüchen im Excel)."""


# ---------------------------------------------------------------------------
# Modell
# ---------------------------------------------------------------------------

def _zahl(s: Any) -> float | None:
    if s is None or isinstance(s, bool):
        return None
    if isinstance(s, (int, float)):
        return float(s)
    t = str(s).strip().replace(",", ".")
    if not t:
        return None
    try:
        return float(t)
    except ValueError:
        return None


def vba_text(z: float, stellen: int = 4) -> str:
    """CStr(Math.Round(z, 4)) bei Dezimalpunkt – so landet der Messwert in EKTB_Messwerte."""
    s = f"{round(z, stellen):.{stellen}f}".rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


@dataclass
class Merkmal:
    nr: int                      # 1..30 = Spalte B.. im Excel
    flag: int                    # 0 aus, 1 aktiv (prüfen, nicht übertragen), 2 aktiv + übertragen
    angabe: str = ""
    anzahl: int = 0
    nennmass: str = ""
    osg: float | None = None     # OTG
    usg: float | None = None     # UTG
    grafik: int = 0              # 1 = SPC/CPK-Anzeige
    intervall_min: int = 0
    intervall_tol: int = 0
    toleranz_text: str = ""
    formel: str = "0"
    tol_pruefung: bool = False
    merkmalsnummer: str = ""     # SAP_Merkmal
    oeg: float | None = None
    ueg: float | None = None

    @property
    def aktiv(self) -> bool:
        return self.flag != 0

    @property
    def uebertragen(self) -> bool:
        return self.flag == 2

    @property
    def eg_aktiv(self) -> bool:
        return bool(self.ueg) and bool(self.oeg)     # VBA: UEG <> 0 And OEG <> 0

    @property
    def hat_formel(self) -> bool:
        return self.formel not in ("", "0")


def merkmal_aus_text(nr: int, text: Any) -> Merkmal:
    t = "" if text is None else str(text)
    p = t.split("|")
    if not t or _zahl(p[0]) in (None, 0.0):
        return Merkmal(nr, 0)
    p += [""] * (15 - len(p))

    def ganz(s: str) -> int:
        z = _zahl(s)
        return int(z) if z is not None else 0

    return Merkmal(nr=nr, flag=ganz(p[0]), angabe=p[1], anzahl=ganz(p[2]), nennmass=p[3], osg=_zahl(p[4]),
                   usg=_zahl(p[5]), grafik=ganz(p[6]), intervall_min=ganz(p[7]), intervall_tol=ganz(p[8]),
                   toleranz_text=p[9], formel=p[10] or "0", tol_pruefung=p[11].strip() == "1",
                   merkmalsnummer=p[12].strip(), oeg=_zahl(p[13]), ueg=_zahl(p[14]))


@dataclass
class Teiledaten:
    teilenummer: str
    bezeichnung: str
    vorgang: str
    komplett: bool
    merkmale: list[Merkmal]
    pruefung_100: bool = False
    uebertragung_aus: bool = False       # Transmission_Type = 2 -> Button "Datenübertragung" ausgeblendet
    arbeitsgang_ram: bool = False

    @property
    def aktive(self) -> list[Merkmal]:
        return [m for m in self.merkmale if m.aktiv]

    @property
    def zeilen(self) -> int:
        return max((m.anzahl for m in self.aktive), default=0)

    def json(self) -> str:
        return json.dumps(asdict(self), ensure_ascii=False)

    @classmethod
    def aus_json(cls, s: str) -> "Teiledaten":
        d = json.loads(s)
        d["merkmale"] = [Merkmal(**m) for m in d["merkmale"]]
        return cls(**d)


# ---------------------------------------------------------------------------
# Prüfung vor der Übertragung (Starter.start)
# ---------------------------------------------------------------------------

Eingabe = dict[int, list[str]]          # Merkmal-Nr -> Werte Teil 1..n (Rohtext aus dem Formular)


def wert(eingabe: Eingabe, nr: int, teil: int) -> str:
    werte = eingabe.get(nr, [])
    return werte[teil - 1].strip() if 0 < teil <= len(werte) and werte[teil - 1] is not None else ""


@dataclass
class Vorpruefung:
    nio: bool = False
    nio_text: list[str] = field(default_factory=list)
    eg: bool = False
    eg_text: list[str] = field(default_factory=list)
    zellen_nio: set[tuple[int, int]] = field(default_factory=set)


def _fmt_ist(z: float) -> str:
    return vba_text(z, 6)


def pruefe(teil: Teiledaten, eingabe: Eingabe) -> Vorpruefung:
    """Wirft MessFehler wie das Excel (keine Werte / unvollständig / nicht numerisch)."""
    # "Prüfen ob mindestens ein Wert vorhanden" – das Excel schaut nur in die erste Zeile (Teil 1)
    if not any(wert(eingabe, m.nr, 1) for m in teil.merkmale):
        raise MessFehler("Keine Werte vorhanden")

    erg = Vorpruefung()
    leer = numfehler = False
    for x in range(1, 101):                       # Sortierung wie V5.32: erst Teil, dann Merkmal
        for m in teil.merkmale:
            if not (m.aktiv and m.tol_pruefung and x <= m.anzahl):
                continue
            roh = wert(eingabe, m.nr, x)
            if roh == "":
                leer = leer or teil.komplett
                continue
            z = _zahl(roh)
            if z is None:
                if roh.upper() != "X":            # Ausnahme RAM-Ex: "X"
                    numfehler = True
                continue
            if (m.usg is not None and z < m.usg) or (m.osg is not None and z > m.osg):
                erg.nio = True
                erg.zellen_nio.add((m.nr, x))
                erg.nio_text.append(f"{m.angabe} | Teil {x}| Ist: {_fmt_ist(z)} | Soll: {m.nennmass} {m.toleranz_text}")
    if leer:
        raise MessFehler("Übertragung nicht möglich, die Messung ist nicht vollständig")
    if numfehler:
        raise MessFehler("Übertragung nicht möglich, die Messung enthält nicht numerische Werte")

    if not erg.nio:                               # Eingriffsgrenzen nur, wenn alles in Toleranz ist
        for x in range(1, 101):
            for m in teil.merkmale:
                if not (m.aktiv and m.eg_aktiv and x <= m.anzahl):
                    continue
                z = _zahl(wert(eingabe, m.nr, x))
                if z is None:
                    # VBA prüft hier versehentlich das "X" der nächsten Zeile – korrigiert: "X" ist erlaubt
                    if wert(eingabe, m.nr, x) == "" and teil.komplett:
                        raise MessFehler("Übertragung nicht möglich, die Messung ist nicht vollständig")
                    continue
                if z < m.ueg or z > m.oeg:        # type: ignore[operator]
                    erg.eg = True
                    erg.eg_text.append(f"{m.angabe} | Teil {x}| Ist: {_fmt_ist(z)} | EG: "
                                       f"{_de(m.ueg)} bis {_de(m.oeg)}")
    return erg


def _de(z: float | None) -> str:
    return "" if z is None else vba_text(z, 6).replace(".", ",")


def logik_check(m: Merkmal, roh: str) -> str | None:
    """Tools.LogikCheck (Warnung bei der Eingabe): None = ok, sonst Warntext."""
    if not (m.aktiv and m.tol_pruefung) or roh.strip() == "":
        return None
    z = _zahl(roh)
    if z is None:
        return "Die Eingabe ist kein numerischer Wert."
    if m.usg is None or m.osg is None:
        return None
    if (z < m.usg or z > m.osg) and (z < m.usg - LOGIK_MAX_ABWEICHUNG or z > m.osg + LOGIK_MAX_ABWEICHUNG):
        return "Der eingegebene Wert hat eine zu große Differenz zum Nennmaß."
    return None


def uebertragungswerte(teil: Teiledaten, eingabe: Eingabe) -> list[tuple[Merkmal, int, str]]:
    """Datentransfer: nur Merkmale mit Übertragung = 2; "X" bleibt "X", Zahlen auf 4 Stellen."""
    out = []
    for m in teil.merkmale:
        if not m.uebertragen:
            continue
        for x in range(1, m.anzahl + 1):
            roh = wert(eingabe, m.nr, x)
            if roh == "":
                continue
            if roh.upper() == "X":
                out.append((m, x, "X"))
            else:
                z = _zahl(roh)
                if z is not None:
                    out.append((m, x, vba_text(z)))
    return out


def zeitstempel_erlaubt(teil: Teiledaten, eingabe: Eingabe) -> bool:
    """'Only Ram Biegeprüfung': steht in Spalte C–F eine Biegeprüfung, gibt es nur dann einen Zeitstempel,
    wenn in einer 'Außen'-Spalte (B–F) in Zeile 7–20 (Teil 1–14) ein Wert steht."""
    nach_nr = {m.nr: m for m in teil.merkmale}
    if not any(nach_nr.get(n, Merkmal(n, 0)).angabe == "Biegeprüfung" for n in (2, 3, 4, 5)):
        return True
    for n in (1, 2, 3, 4, 5):
        m = nach_nr.get(n)
        if m and "außen" in m.angabe.lower():
            if any(wert(eingabe, n, x) for x in range(1, 15)):
                return True
    return False


# ---------------------------------------------------------------------------
# CPK (CPK_Auswertung.CPK_Werte_Berechnen)
# ---------------------------------------------------------------------------

@dataclass
class CpkErgebnis:
    merkmal_nr: int
    angabe: str
    mittelwert: float | None = None
    sigma: float | None = None
    cp: float | None = None
    cpk: float | None = None
    teilgruppen: int = 0
    messfolgen: int = 0
    n: int = 0
    toleranzbreite: float | None = None
    gruppenmittel: list[float] = field(default_factory=list)       # letzte 25 Messfolgen
    punkte: list[list[float]] = field(default_factory=list)        # [messfolge, wert]
    usg: float | None = None
    osg: float | None = None
    ueg: float | None = None
    oeg: float | None = None
    hinweis: str = ""


def cpk_berechnen(m: Merkmal, werte: list[tuple[Any, Any]]) -> CpkErgebnis:
    e = CpkErgebnis(m.nr, m.angabe, usg=m.usg, osg=m.osg, ueg=m.ueg, oeg=m.oeg)
    daten = [(z, f) for w, f in werte if (z := _zahl(w)) is not None]
    if not daten:
        e.hinweis = "Es wurden noch keine Messdaten übertragen."
        return e
    ids: dict[Any, int] = {}
    for _, f in daten:
        ids.setdefault(f, len(ids) + 1)
    gruppen: dict[int, list[float]] = {}
    for z, f in daten:
        gruppen.setdefault(ids[f], []).append(z)
    e.n, e.messfolgen = len(daten), len(gruppen)
    if e.messfolgen == 1:
        e.hinweis = "Erst eine Messfolge – CPK ab der zweiten Übertragung."
        return e
    if e.n == e.messfolgen:
        e.hinweis = "Die Anzahl der Messwerte entspricht der Anzahl der Messfolgen. Berechnung wird abgebrochen."
        return e
    e.teilgruppen = round(e.n / e.messfolgen)
    varianzen = [stdev(g) ** 2 for g in gruppen.values() if len(g) > 1]
    if not varianzen:
        e.hinweis = "Keine Streuung berechenbar."
        return e
    sigma = math.sqrt(mean(varianzen))
    e.mittelwert, e.sigma = mean(z for z, _ in daten), sigma
    e.toleranzbreite = (m.osg - m.usg) if m.osg is not None and m.usg is not None else None
    if sigma == 0 or m.usg is None or m.osg is None:
        e.hinweis = "Streuung 0 oder Toleranz fehlt – kein CPK."
        return e
    e.cp = 0.2 / (6 * sigma)          # wie im Excel: Toleranzbreite fest 0,2 (siehe README)
    e.cpk = min((e.mittelwert - m.usg) / (3 * sigma), (m.osg - e.mittelwert) / (3 * sigma))
    letzte = sorted(gruppen)[-25:]
    e.gruppenmittel = [round(mean(gruppen[g]), 3) for g in letzte]
    e.punkte = [[g, z] for g in letzte for z in gruppen[g]]
    return e


# ---------------------------------------------------------------------------
# Datenbanken
# ---------------------------------------------------------------------------

def _t(name: str, *spalten: str, pk: str | None = None) -> sa.Table:
    md = sa.MetaData()
    cols = [sa.Column(pk, sa.Integer, primary_key=True, autoincrement=True)] if pk else []
    cols += [sa.Column(s) for s in spalten]
    return sa.Table(name, md, *cols)


MESSWERTE = _t("Messwerte", "Auftrag", "SAP_Merkmal", "SAP_Vorgang", "Datum", "Teilenummer", "Maschine", "Charge",
               "Messwert", "KommentarESP", "KommentarZeit", "Messfolge", "Messreihe", pk="ID")


class SpcRepo:
    """EKTB_SPC_Teilenummer (nur lesend)."""

    def __init__(self, engine: Engine):
        self.engine = engine

    def teileliste(self) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(sa.text(
                "SELECT Teilenummer, Arbeitsgang, Prüfart FROM Data ORDER BY Teilenummer ASC")).mappings()]

    def teiledaten(self, teilenummer: str) -> Teiledaten | None:
        with self.engine.connect() as c:
            r = c.execute(sa.text("SELECT * FROM Data WHERE Teilenummer = :t"), {"t": teilenummer}).first()
            if r is None:
                return None
            ram = c.execute(sa.text("SELECT 1 FROM Data WHERE Teilenummer = :t AND Arbeitsgang LIKE '%Ram%'"),
                            {"t": teilenummer[:8]}).first() is not None
        werte = list(r)    # wie VBA: Zugriff über die Spaltenposition

        def pos(i: int) -> Any:
            return werte[i] if i < len(werte) else None

        return Teiledaten(
            teilenummer=teilenummer, bezeichnung=str(pos(4) or ""), vorgang=str(pos(5) or ""),
            komplett=str(pos(6) or "0").strip() == "1",
            merkmale=[merkmal_aus_text(i - 6, pos(i)) for i in range(7, 37)],
            pruefung_100=str(pos(47) or "0").strip() == "1", uebertragung_aus=str(pos(46) or "0").strip() == "2",
            arbeitsgang_ram=ram)

    def kommentare_esp(self) -> list[str]:
        with self.engine.connect() as c:
            rows = c.execute(sa.text("SELECT KommentESP FROM Kommentare")).all()
        return [str(k).strip() for (k,) in rows if k and str(k).strip()][:5]

    def insel(self, teilenummer: str) -> str:
        with self.engine.connect() as c:
            r = c.execute(sa.text("SELECT Insel FROM Data WHERE Teilenummer = :t"), {"t": teilenummer}).all()
        return str(r[-1][0]).strip() if r and r[-1][0] is not None else ""


class MesswerteRepo:
    """EKTB_Messwerte."""

    def __init__(self, engine: Engine):
        self.engine = engine

    def speichern(self, *, auftrag: str, vorgang: str, teilenummer: str, maschine: str, charge: str,
                  werte: list[tuple[Merkmal, int, str]], kommentar_esp: str, kommentar_zeit: str) -> int:
        """Mess_Daten_SQL: alles in einer Transaktion; Messfolge = ID der ersten Zeile."""
        if not werte:
            raise MessFehler("Keine übertragbaren Messwerte")
        basis = dict(Auftrag=auftrag, SAP_Vorgang=vorgang, Teilenummer=teilenummer, Maschine=maschine,
                     Charge=charge, KommentarESP=kommentar_esp, KommentarZeit=kommentar_zeit,
                     Datum=sa.func.current_timestamp())
        with self.engine.begin() as c:
            m0, x0, w0 = werte[0]
            res = c.execute(MESSWERTE.insert().values(SAP_Merkmal=m0.merkmalsnummer, Messwert=w0, Messfolge=None,
                                                      Messreihe="1", **basis))
            erste = int(res.inserted_primary_key[0])
            c.execute(MESSWERTE.update().where(MESSWERTE.c.ID == erste).values(Messfolge=erste))
            for m, x, w in werte[1:]:
                c.execute(MESSWERTE.insert().values(SAP_Merkmal=m.merkmalsnummer, Messwert=w, Messfolge=str(erste),
                                                    Messreihe=str(x), **basis))
        return erste

    def cpk_werte(self, *, maschine: str, auftrag: str, vorgang: str, merkmal: str) -> list[tuple[Any, Any]]:
        with self.engine.connect() as c:
            return [tuple(r) for r in c.execute(
                sa.select(MESSWERTE.c.Messwert, MESSWERTE.c.Messfolge).where(
                    MESSWERTE.c.Maschine == maschine, MESSWERTE.c.Auftrag == auftrag,
                    MESSWERTE.c.SAP_Vorgang == vorgang, MESSWERTE.c.SAP_Merkmal == merkmal)
                .order_by(MESSWERTE.c.ID))]

    def verlauf(self, *, auftrag: str, teilenummer: str, maschine: str, merkmal: str = "",
                limit: int = 500) -> list[dict[str, Any]]:
        q = (sa.select(MESSWERTE).where(MESSWERTE.c.KommentarZeit != "ZeissImporter",
                                        MESSWERTE.c.Auftrag == auftrag, MESSWERTE.c.Teilenummer == teilenummer,
                                        MESSWERTE.c.Maschine == maschine)
             .order_by(MESSWERTE.c.ID.desc()).limit(limit))
        if merkmal:
            q = q.where(MESSWERTE.c.SAP_Merkmal == merkmal)
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]


    def nach_auftrag(self, auftrag: str, limit: int = 5000) -> list[dict[str, Any]]:
        """Alle Messwerte eines Fertigungsauftrags (Zwischenprüfung), älteste zuerst."""
        q = (sa.select(MESSWERTE).where(MESSWERTE.c.Auftrag == auftrag, MESSWERTE.c.KommentarZeit != "ZeissImporter")
             .order_by(MESSWERTE.c.ID).limit(limit))
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]


class LkMessRepo:
    """Schreibzugriffe der Messwerterfassung auf EKTB_Leistungskennwerte."""

    def __init__(self, engine: Engine):
        self.engine = engine

    def neuer_auftrag(self, *, maschine: str, abteilung: str, auftrag: str, teilenummer: str, charge: str) -> None:
        werte = {f"CPK_{i}": "" for i in range(1, 31)}
        sets = ", ".join(f"{k} = :{k}" for k in werte)
        with self.engine.begin() as c:
            c.execute(sa.text(f"UPDATE Data SET Auftrag = :a, Teilenummer = :t, {sets}, UpdateTime = :u, "
                              f"Charge = :c WHERE Maschine = :m AND Abteilung = :ab"),
                      {**werte, "a": auftrag, "t": teilenummer, "u": dt.datetime.now(), "c": charge,
                       "m": maschine, "ab": abteilung})

    def cpk_senden(self, *, maschine: str, abteilung: str, cpk: dict[int, str]) -> None:
        werte = {f"CPK_{i}": cpk.get(i, "") for i in range(1, 31)}
        sets = ", ".join(f"{k} = :{k}" for k in werte)
        with self.engine.begin() as c:
            c.execute(sa.text(f"UPDATE Data SET {sets}, UpdateTime = :u WHERE Maschine = :m AND Abteilung = :ab"),
                      {**werte, "u": dt.datetime.now(), "m": maschine, "ab": abteilung})

    def prozessstatus(self, *, auftrag: str, teilenummer: str, maschine: str) -> tuple[int | None, str]:
        """DB_Prozessfreigabe_TimeESP: letzter Eintrag im NioArchiv (ID, Status)."""
        with self.engine.connect() as c:
            rows = c.execute(sa.text("SELECT ID, Status FROM NioArchiv WHERE Auftrag = :a AND Teilenummer = :t "
                                     "AND Maschine = :m ORDER BY ID"),
                             {"a": auftrag, "t": teilenummer, "m": maschine}).all()
        return (int(rows[-1][0]), str(rows[-1][1] or "")) if rows else (None, "")

    def letzte_zeit(self, *, auftrag: str, maschine: str, nur_zp: bool) -> dt.datetime | None:
        sql = "SELECT Datum FROM ZeitArchiv WHERE Auftrag = :a AND Maschine = :m"
        if nur_zp:
            sql += " AND PPlan = 'ZP'"
        with self.engine.connect() as c:
            rows = c.execute(sa.text(sql + " ORDER BY ID"), {"a": auftrag, "m": maschine}).all()
        if not rows or rows[-1][0] is None:
            return None
        v = rows[-1][0]
        return v if isinstance(v, dt.datetime) else dt.datetime.fromisoformat(str(v))

    def nio_sperren(self, *, auftrag: str, teilenummer: str, maschine: str) -> None:
        with self.engine.begin() as c:
            c.execute(sa.text("INSERT INTO NioArchiv (Auftrag, Teilenummer, Maschine, Kommentar, Datum, Massnahme, "
                              "Status) VALUES (:a, :t, :m, '', :d, '', 'Prozess gesperrt')"),
                      {"a": auftrag, "t": teilenummer, "m": maschine, "d": dt.datetime.now()})

    def nio_freigeben(self, nio_id: int, massnahme: str) -> None:
        with self.engine.begin() as c:
            c.execute(sa.text("UPDATE NioArchiv SET Massnahme = :k, Status = 'Prozess Freigabe', "
                              "Datum_Massnahme = :d WHERE ID = :i"),
                      {"k": massnahme, "d": dt.datetime.now(), "i": nio_id})

    def zeitstempel(self, *, auftrag: str, teilenummer: str, maschine: str, pplan: str) -> None:
        with self.engine.begin() as c:
            c.execute(sa.text("INSERT INTO ZeitArchiv (Auftrag, Teilenummer, Maschine, PPlan, Datum) "
                              "VALUES (:a, :t, :m, :p, :d)"),
                      {"a": auftrag, "t": teilenummer, "m": maschine, "p": pplan, "d": dt.datetime.now()})

    def email_nio(self, insel: str) -> list[str]:
        spalte = {"1": "EMAIL_NIO_INSEL1", "2": "EMAIL_NIO_INSEL2", "3": "EMAIL_NIO_INSEL3"}.get(
            insel.strip(), "EMAIL_NIO_INSEL4")
        with self.engine.connect() as c:
            r = c.execute(sa.text(f"SELECT {spalte} FROM Settings WHERE id = 1")).first()
        return _adressen(r[0] if r else "")

    def email_freigabe(self, insel_der_teilenummer: str) -> list[str]:
        i = {"1": 1, "2": 2}.get(insel_der_teilenummer.strip(), 3)
        with self.engine.connect() as c:
            r = c.execute(sa.text("SELECT EmailTo FROM EmailTable WHERE ID = :i"), {"i": i}).first()
        return _adressen(r[0] if r else "")


def _adressen(s: Any) -> list[str]:
    return [a.strip() for a in str(s or "").replace(",", ";").split(";") if a.strip()]
