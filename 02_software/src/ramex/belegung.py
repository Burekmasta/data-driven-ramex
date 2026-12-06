"""Extruderbelegung – Python-Version des Blatts "Extruderbelegung" aus RAM Planung.xlsx.

Je Extruder: Status der Maschine, aktueller FA, Teilenummer, Rohstoff, Rohre, Werkzeugmaße, Info zu den Rohren,
Infozeile, Folge-FA (laut System und manuell abgesprochen), Prio der Dispo. Wird heute von Hand gepflegt;
FA/Teil/Folge-FA sollen später aus SAP bzw. PM Quality Live kommen – die Felder bleiben dieselben.

Jede Änderung wird als Stand in RX_BelegungVerlauf festgehalten (wer, wann, was) – daraus lässt sich später
z. B. die Dauer von Werkzeugwechseln oder Störungen auswerten.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, fields
from pathlib import Path
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .db import metadata

# Auswahlliste "Status der Maschine" wie in der Excel (Legende im Blatt Extruderbelegung)
STATUS_STANDARD = ["Läuft", "Anlauf neuer FA", "Anlauf neue Chg", "Anlauf nach Wkz-Reinigung", "Neue Einstellungen",
                   "Prüfung", "Materialprüfung", "Abschlussprüfung", "Prüfung n.i.O.", "Werkzeugwechsel",
                   "Werkzeugreinigung", "Fehlender Rohstoff", "Störung", "Steht"]

_FELDER = [  # Spalte, Länge
    ("STATUS", 40), ("FA", 30), ("TEILENUMMER", 50), ("ROHSTOFF", 60), ("ROHRE", 40), ("WERKZEUGMASSE", 60),
    ("ROHR_INFO", 200), ("INFO", 500), ("FOLGE_FA", 30), ("FOLGE_FA_MANUELL", 100),
]


def _spalten() -> list[sa.Column]:
    return [sa.Column(n, sa.Unicode(l)) for n, l in _FELDER] + [sa.Column("PRIO", sa.Integer),
                                                               sa.Column("STUNDENLEISTUNG", sa.Float)]   # je Kavität, von der Produktion


RX_BELEGUNG = sa.Table(
    "RX_Belegung", metadata,
    sa.Column("ANLAGE", sa.String(30), primary_key=True),
    *_spalten(),
    sa.Column("GEAENDERT_AM", sa.DateTime),
    sa.Column("GEAENDERT_VON", sa.Unicode(100)),
)

RX_BELEGUNG_VERLAUF = sa.Table(
    "RX_BelegungVerlauf", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("ANLAGE", sa.String(30), nullable=False, index=True),
    sa.Column("ZEIT", sa.DateTime, nullable=False),
    *_spalten(),
    sa.Column("BENUTZER", sa.Unicode(100)),
    sa.Column("QUELLE", sa.String(20), nullable=False, default="manuell"),   # manuell | import | sap | pmql
)

BELEGUNG_TABELLEN = [RX_BELEGUNG, RX_BELEGUNG_VERLAUF]


def status_art(status: str) -> str:
    """Grobe Einordnung für Farbe und Auswertung, auch für selbst ergänzte Status:
    laeuft | anlauf | pruefung | nio | steht | '' (kein Status)."""
    s = (status or "").lower()
    if not s:
        return ""
    if "n.i.o" in s or "nio" in s:
        return "nio"
    if s.startswith("läuft") or s.startswith("laeuft"):
        return "laeuft"
    if "anlauf" in s or "einstellung" in s:
        return "anlauf"
    if "prüfung" in s or "pruefung" in s:
        return "pruefung"
    return "steht"


# Farbe im Zeitstrahl der Kachel (dieselben Klassen wie bei Prozessdaten, dazu n.i.O.)
STRAHL_KLASSE = {"laeuft": "laeuft", "anlauf": "aufheizen", "pruefung": "bereit", "nio": "nio", "steht": "steht",
                 "": "unbekannt"}


@dataclass
class _Klasse:
    value: str


@dataclass
class StatusAbschnitt:
    """Zeitraum mit demselben Belegungs-Status – für Zeitstrahl und Laufzeitanteil ohne Prozessdaten."""
    von: dt.datetime
    bis: dt.datetime
    status: str
    beginn: dt.datetime            # tatsächlicher Beginn (kann vor dem Fenster liegen)

    @property
    def art(self) -> str:
        return status_art(self.status)

    @property
    def betrieb(self) -> _Klasse:
        return _Klasse(STRAHL_KLASSE[self.art])


@dataclass
class Belegung:
    anlage: str
    status: str = ""
    fa: str = ""
    teilenummer: str = ""
    rohstoff: str = ""
    rohre: str = ""
    werkzeugmasse: str = ""
    rohr_info: str = ""
    info: str = ""
    folge_fa: str = ""
    folge_fa_manuell: str = ""
    prio: int | None = None
    stundenleistung: float | None = None      # je Kavität (Menge/h), heute von Hand, später Sensor
    geaendert_am: dt.datetime | None = None
    geaendert_von: str = ""

    @property
    def art(self) -> str:
        return status_art(self.status)

    @property
    def leer(self) -> bool:
        return not any((self.status, self.fa, self.teilenummer, self.rohstoff, self.info))


class BelegungFehler(ValueError):
    pass


def _text(v: Any, laenge: int) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()[:laenge]


class BelegungRepo:
    def __init__(self, engine: Engine):
        self.engine = engine

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=BELEGUNG_TABELLEN)
        for t in ("RX_Belegung", "RX_BelegungVerlauf"):          # später ergänzte Spalte nachziehen
            if "STUNDENLEISTUNG" not in {c["name"].upper() for c in sa.inspect(self.engine).get_columns(t)}:
                with self.engine.begin() as c:
                    c.execute(sa.text(f"ALTER TABLE {t} ADD STUNDENLEISTUNG FLOAT NULL"))

    @staticmethod
    def _aus_zeile(r: Any) -> Belegung:
        return Belegung(r["ANLAGE"], *[r[n] or "" for n, _ in _FELDER], r["PRIO"], r.get("STUNDENLEISTUNG"),
                        r["GEAENDERT_AM"], r["GEAENDERT_VON"] or "")

    def alle(self) -> dict[str, Belegung]:
        with self.engine.connect() as c:
            return {r["ANLAGE"]: self._aus_zeile(r) for r in c.execute(sa.select(RX_BELEGUNG)).mappings()}

    def fuer(self, anlage: str) -> Belegung:
        with self.engine.connect() as c:
            r = c.execute(sa.select(RX_BELEGUNG).where(RX_BELEGUNG.c.ANLAGE == anlage)).mappings().first()
        return self._aus_zeile(r) if r else Belegung(anlage)

    def speichern(self, anlage: str, werte: dict[str, Any], *, benutzer: str = "", quelle: str = "manuell",
                  zeit: dt.datetime | None = None) -> bool:
        """Felder setzen (nur die übergebenen). Gibt zurück, ob sich etwas geändert hat."""
        neu: dict[str, Any] = {}
        for n, l in _FELDER:
            if n.lower() in werte:
                neu[n] = _text(werte[n.lower()], l) or None
        if "prio" in werte:
            p = _text(werte["prio"], 10)
            try:
                neu["PRIO"] = int(float(p.replace(",", "."))) if p else None
            except ValueError:
                raise BelegungFehler("Prio: bitte eine Zahl eingeben")
        if "stundenleistung" in werte:
            s = _text(werte["stundenleistung"], 20).replace(",", ".")
            try:
                neu["STUNDENLEISTUNG"] = float(s) if s else None
            except ValueError:
                raise BelegungFehler("Stundenleistung: bitte eine Zahl eingeben")
        zeit = zeit or dt.datetime.now()
        with self.engine.begin() as c:
            alt = c.execute(sa.select(RX_BELEGUNG).where(RX_BELEGUNG.c.ANLAGE == anlage)).mappings().first()
            if alt is not None and all((alt[k] or None) == v for k, v in neu.items()):
                return False
            if alt is None:
                c.execute(RX_BELEGUNG.insert().values(ANLAGE=anlage, GEAENDERT_AM=zeit,
                                                      GEAENDERT_VON=benutzer[:100] or None, **neu))
            else:
                c.execute(RX_BELEGUNG.update().where(RX_BELEGUNG.c.ANLAGE == anlage).values(
                    GEAENDERT_AM=zeit, GEAENDERT_VON=benutzer[:100] or None, **neu))
            stand = c.execute(sa.select(RX_BELEGUNG).where(RX_BELEGUNG.c.ANLAGE == anlage)).mappings().one()
            c.execute(RX_BELEGUNG_VERLAUF.insert().values(
                ANLAGE=anlage, ZEIT=zeit, BENUTZER=benutzer[:100] or None, QUELLE=quelle[:20],
                **{n: stand[n] for n, _ in _FELDER}, PRIO=stand["PRIO"], STUNDENLEISTUNG=stand["STUNDENLEISTUNG"]))
        return True

    def status_abschnitte(self, anlagen: list[str], von: dt.datetime, bis: dt.datetime) -> dict[str, list[StatusAbschnitt]]:
        """Je Anlage die Status-Abschnitte im Fenster [von, bis] aus dem Verlauf. Vor dem ersten bekannten
        Stand gibt es keinen Abschnitt (im Strahl grau = unbekannt)."""
        if not anlagen:
            return {}
        q = (sa.select(RX_BELEGUNG_VERLAUF.c.ANLAGE, RX_BELEGUNG_VERLAUF.c.ZEIT, RX_BELEGUNG_VERLAUF.c.STATUS)
             .where(RX_BELEGUNG_VERLAUF.c.ANLAGE.in_(anlagen), RX_BELEGUNG_VERLAUF.c.ZEIT <= bis)
             .order_by(RX_BELEGUNG_VERLAUF.c.ANLAGE, RX_BELEGUNG_VERLAUF.c.ZEIT, RX_BELEGUNG_VERLAUF.c.ID))
        staende: dict[str, list[tuple[dt.datetime, str]]] = {}
        with self.engine.connect() as c:
            for anlage, zeit, status in c.execute(q):
                liste = staende.setdefault(anlage, [])
                status = status or ""
                if liste and liste[-1][1] == status:      # nur FA o. Ä. geändert -> derselbe Abschnitt
                    continue
                liste.append((zeit, status))
        out: dict[str, list[StatusAbschnitt]] = {}
        for anlage, liste in staende.items():
            abschn = []
            for i, (zeit, status) in enumerate(liste):
                ende = liste[i + 1][0] if i + 1 < len(liste) else bis
                if ende <= von or not status:
                    continue
                abschn.append(StatusAbschnitt(max(zeit, von), min(ende, bis), status, zeit))
            out[anlage] = abschn
        return out

    def verlauf(self, anlage: str, limit: int = 30) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(
                sa.select(RX_BELEGUNG_VERLAUF).where(RX_BELEGUNG_VERLAUF.c.ANLAGE == anlage)
                .order_by(RX_BELEGUNG_VERLAUF.c.ZEIT.desc(), RX_BELEGUNG_VERLAUF.c.ID.desc()).limit(limit)).mappings()]


# ---------------------------------------------------------------------- Import aus RAM Planung.xlsx
# Zeilen unter der Extruderbezeichnung, in der Reihenfolge des Blatts (Spalte B = Beschriftung im 1. Block)
_ZEILEN = {
    "hierachie": "arbeitsplatz", "hierarchie": "arbeitsplatz", "mögliches werkzeug": "werkzeuge",
    "status der maschine": "status", "aktueller fa": "fa", "teilenummer": "teilenummer", "rohstoff": "rohstoff",
    "rohre": "rohre", "werkzeugmaße": "werkzeugmasse", "werkzeugmasse": "werkzeugmasse", "neue rohre": "rohr_info",
    "infozeile status auftrag": "info", "infozeile": "info", "folge fa laut system": "folge_fa",
    "fa manuelle absprache": "folge_fa_manuell", "prio dispo": "prio",
}
_PLATZHALTER = re.compile(r"^in infozeile", re.I)
_EXTRUDER = re.compile(r"^\s*Extruder\s*0*(\d+)\s*/\s*(\d+)\s*$", re.I)


@dataclass
class ImportZeile:
    nummer: int                 # Extruder 13 -> 13
    maschinennr: str
    werte: dict[str, Any]


def lese_planung(datei: str | Path, blatt: str = "Extruderbelegung") -> list[ImportZeile]:
    """Liest die Extruder-Blöcke: Zelle "Extruder 13/18762", darunter die Werte in der Reihenfolge der
    Beschriftungen aus Spalte B des ersten Blocks."""
    import openpyxl
    wb = openpyxl.load_workbook(datei, data_only=True, read_only=True)
    if blatt not in wb.sheetnames:
        raise BelegungFehler(f"Blatt „{blatt}“ nicht gefunden")
    zellen = [list(r) for r in wb[blatt].iter_rows(values_only=True)]
    beschriftung: list[str | None] = []
    kopf = None
    for i, z in enumerate(zellen):              # Zeile mit "Extruderbezeichnung" in Spalte B
        if any(isinstance(v, str) and v.strip().lower().startswith("extruderbezeichnung") for v in z[:3]):
            kopf = i
            break
    if kopf is None:
        raise BelegungFehler("Beschriftung „Extruderbezeichnung“ nicht gefunden")
    spalte_b = next(j for j, v in enumerate(zellen[kopf]) if isinstance(v, str)
                    and v.strip().lower().startswith("extruderbezeichnung"))
    for z in zellen[kopf + 1:]:
        v = z[spalte_b] if spalte_b < len(z) else None
        if v is None or not str(v).strip():
            break
        beschriftung.append(_ZEILEN.get(str(v).strip().lower().rstrip(":")))
    out: list[ImportZeile] = []
    for i, z in enumerate(zellen):
        for j, v in enumerate(z):
            m = _EXTRUDER.match(v) if isinstance(v, str) else None
            if not m:
                continue
            werte: dict[str, Any] = {}
            for k, feld in enumerate(beschriftung, start=1):
                if feld is None or i + k >= len(zellen) or j >= len(zellen[i + k]):
                    continue
                w = zellen[i + k][j]
                if isinstance(w, float) and w.is_integer():
                    w = int(w)
                w = "" if w is None else str(w).strip()
                werte[feld] = "" if _PLATZHALTER.match(w) else w
            out.append(ImportZeile(int(m.group(1)), m.group(2), werte))
    return out


def importiere_planung(datei: str | Path, stamm: Any, belegung: BelegungRepo, benutzer: str = "import") -> dict[str, Any]:
    """Belegung je Extruder übernehmen; Arbeitsplatz und mögliche Werkzeuge in die Stammdaten.
    Zuordnung über die Maschinennummer, sonst über das Kürzel EX<Nummer>."""
    nach_nr = {a.maschinennr: a for a in stamm.anlagen() if a.maschinennr}
    nach_key = {a.key: a for a in stamm.anlagen()}
    ergebnis: dict[str, Any] = {"uebernommen": [], "unbekannt": []}
    for z in lese_planung(datei):
        a = nach_nr.get(z.maschinennr) or nach_key.get(f"EX{z.nummer}")
        if a is None:
            ergebnis["unbekannt"].append(f"Extruder {z.nummer}/{z.maschinennr}")
            continue
        stamm.setze_anlage_felder(a.key, arbeitsplatz=z.werte.get("arbeitsplatz"), werkzeuge=z.werte.get("werkzeuge"),
                                  maschinennr=None if a.maschinennr else z.maschinennr)
        felder = {k: v for k, v in z.werte.items() if k not in ("arbeitsplatz", "werkzeuge")}
        belegung.speichern(a.key, felder, benutzer=benutzer, quelle="import")
        ergebnis["uebernommen"].append(a.key)
    return ergebnis


# ---------------------------------------------------------------------- Teile aus Blatt "Extruderzuordnung"
@dataclass
class TeilZeile:
    teilenummer: str
    rohstoff: str
    extruder: list[int]
    werkzeug: str
    rohre: str
    gruppe: str            # Kunde/Produktgruppe (Zwischenüberschrift, z. B. "Faltenbalg")
    insel: str             # letzte Überschrift "Insel …"


def _extruder_nummern(wert: Any) -> list[int]:
    """'5, 6' -> [5, 6]; Excel macht aus '1, 13' gern die Zahl 1.13 -> [1, 13]."""
    if wert is None:
        return []
    out = []
    for t in re.split(r"[^0-9]+", str(wert)):
        if t and int(t) not in out:
            out.append(int(t))
    return out


def _rohre(wert: Any) -> str:
    return re.sub(r"\s*-\s*", "-", re.sub(r"\s+", " ", str(wert or ""))).strip()


def lese_zuordnung(datei: str | Path, blatt: str = "Extruderzuordnung") -> list[TeilZeile]:
    import openpyxl
    wb = openpyxl.load_workbook(datei, data_only=True, read_only=True)
    if blatt not in wb.sheetnames:
        raise BelegungFehler(f"Blatt „{blatt}“ nicht gefunden")
    out: list[TeilZeile] = []
    gruppe = insel = ""
    for r in wb[blatt].iter_rows(values_only=True):
        r = list(r) + [None] * 6
        a = r[0]
        if a is None or str(a).strip() == "":
            continue
        nr = str(int(a)) if isinstance(a, float) and a.is_integer() else str(a).strip()
        if not re.fullmatch(r"\d{5,}", nr):           # Zwischenüberschrift
            if r[1] is None and r[2] is None:
                if nr.lower().startswith("insel"):
                    insel, gruppe = nr, ""
                else:
                    gruppe = nr
            continue
        out.append(TeilZeile(nr, re.sub(r"\s+", " ", str(r[1] or "")).strip(), _extruder_nummern(r[2]),
                             re.sub(r"\s+", " ", str(r[3] or "")).strip(), _rohre(r[4]), gruppe, insel))
    return out


def importiere_teile(datei: str | Path, stamm: Any, verfahren: str = "RAM-Ex",
                     material_ueberschreiben: bool = False) -> dict[str, Any]:
    """Teile anlegen bzw. ergänzen: Rohstoff -> Material (nur wenn leer, außer material_ueberschreiben),
    mögliche Extruder, Werkzeug, Rohre, Kunde/Gruppe. Bereich über "Insel …" bzw. den ersten Extruder.
    Bezeichnung, Messintervall und Aktiv bleiben, wie sie sind."""
    from .stammdaten import RX_TEIL
    anlagen = {a.key: a for a in stamm.anlagen()}
    bereiche = stamm.bereiche()
    erg: dict[str, Any] = {"neu": 0, "aktualisiert": 0, "material_abweichend": []}
    for z in lese_zuordnung(datei):
        alt = stamm.zeile(RX_TEIL, z.teilenummer)
        keys = [f"EX{n}" for n in z.extruder]
        bereich_id = alt["BEREICH_ID"] if alt and alt["BEREICH_ID"] else None
        if bereich_id is None and z.insel:
            bereich_id = next((b["ID"] for b in bereiche if b["NAME"].lower().startswith(z.insel.lower())), None)
        if bereich_id is None:
            bereich_id = next((anlagen[k].bereich_id for k in keys if k in anlagen), None)
        material = (alt or {}).get("MATERIAL") or ""
        if z.rohstoff and material and material != z.rohstoff and not material_ueberschreiben:
            erg["material_abweichend"].append(f"{z.teilenummer}: {material} ≠ {z.rohstoff}")
        elif z.rohstoff:
            material = z.rohstoff
        stamm.speichere_teil(
            z.teilenummer, bezeichnung=(alt or {}).get("BEZEICHNUNG") or "", material=material,
            verfahren=(alt or {}).get("VERFAHREN") or verfahren, bereich_id=bereich_id,
            pruef_intervall_h=(alt or {}).get("PRUEF_INTERVALL_H"), aktiv=bool(alt["AKTIV"]) if alt else True,
            kunde=z.gruppe, extruder=", ".join(keys), werkzeug=z.werkzeug, rohre=z.rohre)
        erg["aktualisiert" if alt else "neu"] += 1
    return erg


BELEGUNG_FELDER = [f.name for f in fields(Belegung) if f.name not in ("anlage", "geaendert_am", "geaendert_von")]
