"""Stammdaten der Produktion: Abteilungen, Bereiche, Anlagen, Labeldrucker, Teilenummern.

Hierarchie:   Abteilung ─┬─ Bereich ─┬─ Anlage
                         │           └─ Standarddrucker des Bereichs
              Drucker  ──┘  (eine Anlage kann einen eigenen Drucker haben, sonst gilt der des Bereichs)
              Teil: Teilenummer mit Standard-Material/-Verfahren (Vorbelegung beim Anlegen einer Probe)

Die Spezifikationen (Grenzwerte) bleiben in Stamm_Material / Stamm_Teilenummer und werden weiter im
DataViewer gepflegt. RX_Teil enthält nur Produktionsdaten.

Gelöscht wird nichts: Einträge werden deaktiviert, damit alte Proben ihre Anlage behalten.
"""
from __future__ import annotations

import copy
import re
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from . import pruefplan as pp
from .config import Drucker as DruckerKonfig
from .db import metadata

try:
    import tomllib
except ModuleNotFoundError:  # pragma: no cover
    import tomli as tomllib  # type: ignore[no-redef]

RX_ABTEILUNG = sa.Table(
    "RX_Abteilung", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("NAME", sa.Unicode(100), nullable=False, unique=True),
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
)

RX_DRUCKER = sa.Table(
    "RX_Drucker", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("NAME", sa.Unicode(100), nullable=False, unique=True),
    sa.Column("ART", sa.String(20), nullable=False),               # netzwerk | datei
    sa.Column("HOST", sa.Unicode(100)),
    sa.Column("PORT", sa.Integer, nullable=False, default=9100),
    sa.Column("ORDNER", sa.Unicode(260)),
    sa.Column("BREITE_MM", sa.Float, nullable=False, default=50.0),
    sa.Column("HOEHE_MM", sa.Float, nullable=False, default=30.0),
    sa.Column("DPI", sa.Integer, nullable=False, default=203),
    sa.Column("STANDORT", sa.Unicode(200)),
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
)

RX_BEREICH = sa.Table(
    "RX_Bereich", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("ABTEILUNG_ID", sa.Integer, sa.ForeignKey("RX_Abteilung.ID"), nullable=False),
    sa.Column("NAME", sa.Unicode(100), nullable=False),
    sa.Column("DRUCKER_ID", sa.Integer, sa.ForeignKey("RX_Drucker.ID")),
    # Name der Abteilung in EKTB_Leistungskennwerte.dbo.Data (z. B. "Insel 4 RAM") – für den Hallenplan
    sa.Column("LK_ABTEILUNG", sa.Unicode(100)),
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
    sa.UniqueConstraint("ABTEILUNG_ID", "NAME", name="UQ_RX_Bereich"),
)

RX_ANLAGE = sa.Table(
    "RX_Anlage", metadata,
    sa.Column("KEY", sa.String(30), primary_key=True),
    sa.Column("NAME", sa.Unicode(100), nullable=False),
    sa.Column("BEREICH_ID", sa.Integer, sa.ForeignKey("RX_Bereich.ID"), nullable=False),
    sa.Column("MASCHINENNR", sa.Unicode(30)),
    sa.Column("SAP_NR", sa.Unicode(30)),                            # Equipment-/Anlagennummer in SAP
    sa.Column("BEMERKUNG", sa.Unicode(200)),                        # z. B. Typ, Baujahr, Besonderheiten
    sa.Column("ARBEITSPLATZ", sa.Unicode(20)),                      # SAP-Arbeitsplatz ("Hierarchie"), z. B. 18001
    sa.Column("WERKZEUGE", sa.Unicode(60)),                         # mögliche Werkzeuge, z. B. 1/4/6/10/12-Fach
    sa.Column("PRUEFUNGEN", sa.Unicode(200), nullable=False),      # kommagetrennt
    sa.Column("LABELS_PRO_PRUEFUNG", sa.Integer, nullable=False, default=1),
    sa.Column("DRUCKER_ID", sa.Integer, sa.ForeignKey("RX_Drucker.ID")),
    # Position im Hallenplan (linke obere Ecke in Pixeln wie im Excel MAIN_RAM); leer = nicht im Plan.
    # Pflege per Drag and Drop unter /stammdaten/hallenplan.
    sa.Column("POS_X", sa.Integer),
    sa.Column("POS_Y", sa.Integer),
    # Messwerterfassung an der Maschine (früher Excel Blatt "Data", Menü "Einstellungen")
    sa.Column("MW_KOMMENTAR_ESP", sa.Boolean, nullable=False, default=True),   # Grund der ESP abfragen
    sa.Column("MW_ZEITSTEMPEL", sa.Integer, nullable=False, default=1),         # 0 aus, 1 ESP, 2 ZP
    sa.Column("MW_GEMEINSAME_ZEIT", sa.Boolean, nullable=False, default=False), # gemeinsames Intervall ESP/ZP
    sa.Column("MW_LK_SENDEN", sa.Boolean, nullable=False, default=True),        # Leistungskennwerte senden
    sa.Column("MW_INSEL", sa.Unicode(10)),                                      # Mail-Verteiler n.i.O.
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
)

RX_TEIL = sa.Table(
    "RX_Teil", metadata,
    sa.Column("TEILENUMMER", sa.Unicode(50), primary_key=True),
    sa.Column("BEZEICHNUNG", sa.Unicode(200)),
    sa.Column("MATERIAL", sa.Unicode(100)),
    sa.Column("VERFAHREN", sa.Unicode(50)),
    sa.Column("BEREICH_ID", sa.Integer, sa.ForeignKey("RX_Bereich.ID")),
    # Messintervall in Stunden (MAIN_RAM Blatt "Settings"); leer = Standard (24 h)
    sa.Column("PRUEF_INTERVALL_H", sa.Float),
    # aus RAM Planung.xlsx, Blatt "Extruderzuordnung"
    sa.Column("KUNDE", sa.Unicode(60)),                             # Gruppe/Kunde, z. B. "Faltenbalg"
    sa.Column("EXTRUDER", sa.Unicode(60)),                          # mögliche Extruder, z. B. "EX5, EX6"
    sa.Column("WERKZEUG", sa.Unicode(60)),                          # Werkzeugmaße, z. B. 35,5x2000
    sa.Column("ROHRE", sa.Unicode(40)),                             # z. B. 4-Fach lang
    sa.Column("STUNDENLEISTUNG", sa.Float),                         # Soll je Kavität und Stunde (für die Terminprognose)
    sa.Column("STANGENLAENGE_M", sa.Float),                         # Länge einer Stange; leer = aus Werkzeugmaßen
    sa.Column("AKTIV", sa.Boolean, nullable=False, default=True),
)

STAMM_TABELLEN = [RX_ABTEILUNG, RX_DRUCKER, RX_BEREICH, RX_ANLAGE, RX_TEIL]
# Tabellen mit Spalte ANLAGE = Kürzel; beim Umbenennen werden sie mitgezogen
VERWEISE_AUF_ANLAGE = ("RX_Probe", "RX_StillstandGrund", "RX_Messauftrag", "RX_Rohrsatz", "RX_RohrEreignis",
                       "RX_Belegung", "RX_BelegungVerlauf", "RX_LagerReihe", "RX_LagerBuchung")
NEUE_SPALTEN_TEIL = (("KUNDE", "NVARCHAR(60)"), ("EXTRUDER", "NVARCHAR(60)"), ("WERKZEUG", "NVARCHAR(60)"),
                     ("STUNDENLEISTUNG", "FLOAT"), ("STANGENLAENGE_M", "FLOAT"),
                     ("ROHRE", "NVARCHAR(40)"))
NEUE_SPALTEN = (("SAP_NR", "NVARCHAR(30)"), ("BEMERKUNG", "NVARCHAR(200)"), ("ARBEITSPLATZ", "NVARCHAR(20)"),
                ("WERKZEUGE", "NVARCHAR(60)"))
DRUCKER_ARTEN = ("netzwerk", "datei")
_KEY = re.compile(r"^[A-Za-z0-9_-]{1,30}$")


def stangenlaenge(teil: dict[str, Any] | None) -> tuple[float | None, str]:
    """Länge einer Stange in m und woher sie stammt: eingetragen, sonst letzte Zahl der Werkzeugmaße in mm
    (z. B. 8,3x18,5x3000 -> 3,0 m; 19,4x1580 -> 1,58 m)."""
    if not teil:
        return None, ""
    if teil.get("STANGENLAENGE_M"):
        return float(teil["STANGENLAENGE_M"]), "Stammdaten"
    teile = re.split(r"\s*[xX×]\s*", str(teil.get("WERKZEUG") or "").strip())
    if len(teile) >= 2:
        m = re.match(r"(\d+(?:[.,]\d+)?)", teile[-1])
        if m:
            mm = float(m.group(1).replace(",", "."))
            if 300 <= mm <= 20000:                  # plausibel als Länge in mm
                return round(mm / 1000, 3), "Werkzeugmaß"
    return None, ""


class StammdatenFehler(ValueError):
    """Ungültige Eingabe in den Stammdaten (Meldung ist für den Anwender gedacht)."""


@dataclass
class DruckerInfo:
    id: int
    name: str
    konfig: DruckerKonfig
    standort: str = ""


@dataclass
class AnlageInfo:
    key: str
    name: str
    bereich_id: int
    bereich: str
    abteilung: str
    maschinennr: str
    pruefungen: list[str]
    labels_pro_pruefung: int
    drucker: DruckerInfo | None
    drucker_quelle: str            # "Anlage" | "Bereich" | ""
    aktiv: bool
    pos_x: int | None = None
    pos_y: int | None = None
    lk_abteilung: str = ""
    mw_kommentar_esp: bool = True
    mw_zeitstempel: int = 1
    mw_gemeinsame_zeit: bool = False
    mw_lk_senden: bool = True
    mw_insel: str = ""
    sap_nr: str = ""
    bemerkung: str = ""
    arbeitsplatz: str = ""
    werkzeuge: str = ""


@dataclass
class ImportErgebnis:
    angelegt: dict[str, int] = field(default_factory=dict)
    geaendert: dict[str, int] = field(default_factory=dict)

    def zaehle(self, art: str, neu: bool) -> None:
        d = self.angelegt if neu else self.geaendert
        d[art] = d.get(art, 0) + 1

    def __str__(self) -> str:
        teile = [f"{art}: {self.angelegt.get(art, 0)} neu, {self.geaendert.get(art, 0)} aktualisiert"
                 for art in ("Drucker", "Abteilungen", "Bereiche", "Anlagen", "Teile")
                 if art in self.angelegt or art in self.geaendert]
        return "; ".join(teile) or "Keine Einträge gefunden"


def _text(v: Any) -> str:
    return "" if v is None else str(v).strip()


def _pruefungen(v: Any) -> list[str]:
    if isinstance(v, str):
        liste = [x.strip() for x in v.split(",") if x.strip()]
    else:
        liste = [_text(x) for x in (v or []) if _text(x)]
    falsch = [x for x in liste if x not in pp.PRUEFUNGEN]
    if falsch:
        raise StammdatenFehler(f"Unbekannte Prüfung: {', '.join(falsch)} (erlaubt: {', '.join(pp.PRUEFUNGEN)})")
    return list(dict.fromkeys(liste))


def _zeitstempel(v: Any) -> int:
    t = _text(v).upper()
    wert = {"AUS": 0, "ESP": 1, "ZP": 2, "0": 0, "1": 1, "2": 2}.get(t)
    if wert is None:
        raise StammdatenFehler("Zeitstempel: Aus, ESP oder ZP")
    return wert


def _zahl(v: Any, name: str, typ: type, mn: float, mx: float) -> Any:
    try:
        z = typ(str(v).replace(",", "."))
    except (TypeError, ValueError):
        raise StammdatenFehler(f"{name}: Zahl erwartet") from None
    if not mn <= z <= mx:
        raise StammdatenFehler(f"{name}: erlaubt sind {mn:g} bis {mx:g}")
    return z


class StammdatenRepo:
    CACHE_S = 10.0     # Stammdaten ändern sich selten: so lange aus dem Speicher (spart Abfragen je Seite)

    def __init__(self, engine: Engine, label_ordner: Path = Path("labels")):
        self.engine = engine
        self.label_ordner = label_ordner
        self._cache: dict[Any, tuple[float, Any]] = {}
        self._cache_lock = threading.Lock()
        # jede Änderung über diese Verbindung (INSERT/UPDATE/DELETE/ALTER …) leert den Speicher sofort
        sa.event.listen(engine, "before_cursor_execute", self._bei_anweisung)
        self._fehlende: set[str] | None = None    # später ergänzte Spalten, die in dieser DB (noch) fehlen
        self._fehlende_teil: set[str] | None = None

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=STAMM_TABELLEN)
        # später ergänzte Spalten in bestehenden Datenbanken nachziehen (nur hinzufügen, nie ändern)
        vorhanden = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Anlage")}
        with self.engine.begin() as c:
            for name, typ in NEUE_SPALTEN:
                if name not in vorhanden:
                    c.execute(sa.text(f"ALTER TABLE RX_Anlage ADD {name} {typ} NULL"))
        vorhanden = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Teil")}
        with self.engine.begin() as c:
            for name, typ in NEUE_SPALTEN_TEIL:
                if name not in vorhanden:
                    c.execute(sa.text(f"ALTER TABLE RX_Teil ADD {name} {typ} NULL"))
        self._fehlende = self._fehlende_teil = None

    def fehlende_spalten(self) -> set[str]:
        """Neue Spalten, die in einer alten Datenbank noch fehlen (ohne db-init). RAMEX läuft dann ohne sie weiter."""
        if self._fehlende is None:
            try:
                da = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Anlage")}
            except Exception:
                da = set()
            self._fehlende = {n for n, _ in NEUE_SPALTEN if da and n not in da}
        return self._fehlende

    def fehlende_spalten_teil(self) -> set[str]:
        if self._fehlende_teil is None:
            try:
                da = {c["name"].upper() for c in sa.inspect(self.engine).get_columns("RX_Teil")}
            except Exception:
                da = set()
            self._fehlende_teil = {n for n, _ in NEUE_SPALTEN_TEIL if da and n not in da}
        return self._fehlende_teil

    def _teil_spalten(self) -> list[sa.Column]:
        return [c for c in RX_TEIL.c if c.name not in self.fehlende_spalten_teil()]

    def _ohne_fehlende(self, werte: dict[str, Any]) -> dict[str, Any]:
        f = self.fehlende_spalten()
        return {k: v for k, v in werte.items() if k not in f}

    # ------------------------------------------------------------------ Zwischenspeicher
    def _bei_anweisung(self, conn: Any, cursor: Any, statement: str, *args: Any) -> None:
        if self._cache and not str(statement or "").lstrip()[:6].upper() in ("SELECT", "PRAGMA"):
            self.cache_leeren()

    def cache_leeren(self) -> None:
        with self._cache_lock:
            self._cache.clear()

    def _gemerkt(self, schluessel: Any, laden: Any) -> Any:
        jetzt = time.monotonic()
        with self._cache_lock:
            e = self._cache.get(schluessel)
            if e is not None and jetzt - e[0] < self.CACHE_S:
                return copy.deepcopy(e[1])
        wert = laden()
        with self._cache_lock:
            self._cache[schluessel] = (jetzt, wert)
        return copy.deepcopy(wert)

    # ------------------------------------------------------------------ Lesen
    def _alle(self, q: sa.Select) -> list[dict[str, Any]]:
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q).mappings()]

    def abteilungen(self, nur_aktiv: bool = False) -> list[dict[str, Any]]:
        q = sa.select(RX_ABTEILUNG).order_by(RX_ABTEILUNG.c.NAME)
        return self._alle(q.where(RX_ABTEILUNG.c.AKTIV) if nur_aktiv else q)

    def bereiche(self, nur_aktiv: bool = False) -> list[dict[str, Any]]:
        return self._gemerkt(("bereiche", nur_aktiv), lambda: self._bereiche(nur_aktiv))

    def _bereiche(self, nur_aktiv: bool) -> list[dict[str, Any]]:
        q = (sa.select(RX_BEREICH, RX_ABTEILUNG.c.NAME.label("ABTEILUNG"), RX_DRUCKER.c.NAME.label("DRUCKER"))
             .join_from(RX_BEREICH, RX_ABTEILUNG)
             .outerjoin(RX_DRUCKER, RX_BEREICH.c.DRUCKER_ID == RX_DRUCKER.c.ID)
             .order_by(RX_ABTEILUNG.c.NAME, RX_BEREICH.c.NAME))
        return self._alle(q.where(RX_BEREICH.c.AKTIV, RX_ABTEILUNG.c.AKTIV) if nur_aktiv else q)

    def drucker_liste(self, nur_aktiv: bool = False) -> list[dict[str, Any]]:
        q = sa.select(RX_DRUCKER).order_by(RX_DRUCKER.c.NAME)
        return self._alle(q.where(RX_DRUCKER.c.AKTIV) if nur_aktiv else q)

    def intervalle(self) -> dict[str, float]:
        """Messintervall je Teilenummer, Schlüssel normalisiert wie im MAIN_RAM (ohne Leerzeichen, groß)."""
        return self._gemerkt("intervalle", self._intervalle)

    def _intervalle(self) -> dict[str, float]:
        from .hallenplan import normalisiere_teilenummer
        with self.engine.connect() as c:
            rows = c.execute(sa.select(RX_TEIL.c.TEILENUMMER, RX_TEIL.c.PRUEF_INTERVALL_H)
                             .where(RX_TEIL.c.PRUEF_INTERVALL_H > 0)).all()
        return {normalisiere_teilenummer(t): float(h) for t, h in rows}

    def teile(self, suche: str = "", nur_aktiv: bool = False, limit: int = 500) -> list[dict[str, Any]]:
        q = (sa.select(*self._teil_spalten(), RX_BEREICH.c.NAME.label("BEREICH"))
             .outerjoin(RX_BEREICH, RX_TEIL.c.BEREICH_ID == RX_BEREICH.c.ID)
             .order_by(RX_TEIL.c.TEILENUMMER).limit(limit))
        if suche:
            m = f"%{suche.strip()}%"
            q = q.where(sa.or_(RX_TEIL.c.TEILENUMMER.ilike(m), RX_TEIL.c.BEZEICHNUNG.ilike(m),
                               RX_TEIL.c.MATERIAL.ilike(m)))
        return self._alle(q.where(RX_TEIL.c.AKTIV) if nur_aktiv else q)

    def zeile(self, tabelle: sa.Table, schluessel: Any) -> dict[str, Any] | None:
        pk = list(tabelle.primary_key.columns)[0]
        spalten = self._teil_spalten() if tabelle is RX_TEIL else list(tabelle.c)
        with self.engine.connect() as c:
            r = c.execute(sa.select(*spalten).where(pk == schluessel)).mappings().first()
            return dict(r) if r else None

    def drucker(self, drucker_id: int | None, alle: dict[Any, dict[str, Any]] | None = None) -> DruckerInfo | None:
        if drucker_id is None:
            return None
        d = alle.get(drucker_id) if alle is not None else self.zeile(RX_DRUCKER, drucker_id)
        if d is None or not d["AKTIV"]:
            return None
        ordner = Path(d["ORDNER"]) if d["ORDNER"] else self.label_ordner
        return DruckerInfo(d["ID"], d["NAME"], DruckerKonfig(
            art=d["ART"], host=d["HOST"] or "", port=d["PORT"] or 9100, ordner=ordner,
            breite_mm=d["BREITE_MM"], hoehe_mm=d["HOEHE_MM"], dpi=d["DPI"]), d["STANDORT"] or "")

    def _anlage_info(self, a: dict[str, Any], drucker_alle: dict[Any, dict[str, Any]] | None = None) -> AnlageInfo:
        drucker, quelle = self.drucker(a["DRUCKER_ID"], drucker_alle), "Anlage"
        if drucker is None:
            drucker, quelle = self.drucker(a["BEREICH_DRUCKER_ID"], drucker_alle), "Bereich"
        return AnlageInfo(
            key=a["KEY"], name=a["NAME"], bereich_id=a["BEREICH_ID"], bereich=a["BEREICH"],
            abteilung=a["ABTEILUNG"], maschinennr=a["MASCHINENNR"] or "",
            pruefungen=[x for x in (a["PRUEFUNGEN"] or "").split(",") if x],
            labels_pro_pruefung=a["LABELS_PRO_PRUEFUNG"] or 1, drucker=drucker,
            drucker_quelle=quelle if drucker else "", aktiv=bool(a["AKTIV"]),
            pos_x=a["POS_X"], pos_y=a["POS_Y"], lk_abteilung=a["LK_ABTEILUNG"] or "",
            mw_kommentar_esp=bool(a["MW_KOMMENTAR_ESP"]), mw_zeitstempel=int(a["MW_ZEITSTEMPEL"] or 0),
            mw_gemeinsame_zeit=bool(a["MW_GEMEINSAME_ZEIT"]), mw_lk_senden=bool(a["MW_LK_SENDEN"]),
            mw_insel=a["MW_INSEL"] or "", sap_nr=a.get("SAP_NR") or "", bemerkung=a.get("BEMERKUNG") or "",
            arbeitsplatz=a.get("ARBEITSPLATZ") or "", werkzeuge=a.get("WERKZEUGE") or "")

    def _anlagen_query(self) -> sa.Select:
        spalten = [c for c in RX_ANLAGE.c if c.name not in self.fehlende_spalten()]
        return (sa.select(*spalten, RX_BEREICH.c.NAME.label("BEREICH"),
                          RX_BEREICH.c.DRUCKER_ID.label("BEREICH_DRUCKER_ID"), RX_ABTEILUNG.c.NAME.label("ABTEILUNG"),
                          RX_BEREICH.c.LK_ABTEILUNG,
                          sa.case((RX_BEREICH.c.AKTIV & RX_ABTEILUNG.c.AKTIV, 1), else_=0)
                          .label("ELTERN_AKTIV"))     # CASE: SQL Server erlaubt keine Bedingung als Spalte
                .join_from(RX_ANLAGE, RX_BEREICH).join(RX_ABTEILUNG)
                .order_by(RX_ABTEILUNG.c.NAME, RX_BEREICH.c.NAME, RX_ANLAGE.c.NAME))

    def _alle_anlagen(self) -> list[tuple[AnlageInfo, bool]]:
        """Alle Anlagen mit Drucker (eine Abfrage für die Drucker statt zwei je Anlage), mit „aktiv inkl. Eltern“."""
        drucker = {d["ID"]: d for d in self._alle(sa.select(RX_DRUCKER))}
        return [(self._anlage_info(a, drucker), bool(a["AKTIV"] and a["ELTERN_AKTIV"]))
                for a in self._alle(self._anlagen_query())]

    def anlagen(self, nur_aktiv: bool = False) -> list[AnlageInfo]:
        return [a for a, aktiv in self._gemerkt("anlagen", self._alle_anlagen) if aktiv or not nur_aktiv]

    def anlage(self, key: str) -> AnlageInfo | None:
        return next((a for a, _ in self._gemerkt("anlagen", self._alle_anlagen) if a.key == key), None)

    # ------------------------------------------------------------------ Schreiben
    def _speichern(self, tabelle: sa.Table, schluessel: Any, werte: dict[str, Any]) -> tuple[Any, bool]:
        """Insert oder Update. Gibt (Schlüssel, neu?) zurück."""
        pk = list(tabelle.primary_key.columns)[0]
        try:
            with self.engine.begin() as c:
                if schluessel is not None and c.execute(sa.select(pk).where(pk == schluessel)).first():
                    c.execute(tabelle.update().where(pk == schluessel).values(**werte))
                    return schluessel, False
                if pk.autoincrement is True or isinstance(pk.type, sa.Integer):
                    res = c.execute(tabelle.insert().values(**werte))
                    return res.inserted_primary_key[0], True
                c.execute(tabelle.insert().values(**{pk.name: schluessel}, **werte))
                return schluessel, True
        except sa.exc.IntegrityError as e:
            raise StammdatenFehler("Name bzw. Schlüssel ist bereits vergeben") from e

    def speichere_abteilung(self, id: int | None, *, name: str, aktiv: bool = True) -> int:
        name = _text(name)
        if not name:
            raise StammdatenFehler("Name fehlt")
        return self._speichern(RX_ABTEILUNG, id, {"NAME": name, "AKTIV": aktiv})[0]

    def speichere_drucker(self, id: int | None, *, name: str, art: str, host: str = "", port: Any = 9100,
                          ordner: str = "", breite_mm: Any = 50, hoehe_mm: Any = 30, dpi: Any = 203,
                          standort: str = "", aktiv: bool = True) -> int:
        name, art, host = _text(name), _text(art), _text(host)
        if not name:
            raise StammdatenFehler("Name fehlt")
        if art not in DRUCKER_ARTEN:
            raise StammdatenFehler(f"Art muss {' oder '.join(DRUCKER_ARTEN)} sein")
        if art == "netzwerk" and not host:
            raise StammdatenFehler("Netzwerkdrucker brauchen eine IP-Adresse oder einen Hostnamen")
        werte = {"NAME": name, "ART": art, "HOST": host, "PORT": _zahl(port, "Port", int, 1, 65535),
                 "ORDNER": _text(ordner), "BREITE_MM": _zahl(breite_mm, "Breite", float, 10, 200),
                 "HOEHE_MM": _zahl(hoehe_mm, "Höhe", float, 10, 200),
                 "DPI": _zahl(dpi, "DPI", int, 150, 600), "STANDORT": _text(standort), "AKTIV": aktiv}
        return self._speichern(RX_DRUCKER, id, werte)[0]

    def speichere_bereich(self, id: int | None, *, name: str, abteilung_id: Any, drucker_id: Any = None,
                          lk_abteilung: str = "", aktiv: bool = True) -> int:
        name = _text(name)
        if not name:
            raise StammdatenFehler("Name fehlt")
        if not abteilung_id or self.zeile(RX_ABTEILUNG, int(abteilung_id)) is None:
            raise StammdatenFehler("Abteilung auswählen")
        d = int(drucker_id) if drucker_id not in (None, "", 0, "0") else None
        if d is not None and self.zeile(RX_DRUCKER, d) is None:
            raise StammdatenFehler("Drucker nicht gefunden")
        return self._speichern(RX_BEREICH, id, {"NAME": name, "ABTEILUNG_ID": int(abteilung_id),
                                                "DRUCKER_ID": d, "LK_ABTEILUNG": _text(lk_abteilung),
                                                "AKTIV": aktiv})[0]

    def speichere_anlage(self, key: str, *, name: str, bereich_id: Any, pruefungen: Any,
                         labels_pro_pruefung: Any = 1, maschinennr: str = "", drucker_id: Any = None,
                         pos_x: Any = None, pos_y: Any = None, aktiv: bool = True, neu: bool = False,
                         mw_kommentar_esp: bool = True, mw_zeitstempel: Any = 1, mw_gemeinsame_zeit: bool = False,
                         mw_lk_senden: bool = True, mw_insel: str = "", sap_nr: str | None = None,
                         bemerkung: str | None = None, arbeitsplatz: str | None = None,
                         werkzeuge: str | None = None) -> str:
        key = _text(key).upper()
        if not _KEY.match(key):
            raise StammdatenFehler("Kürzel: 1–30 Zeichen, nur Buchstaben, Ziffern, - und _")
        if neu and self.zeile(RX_ANLAGE, key) is not None:
            raise StammdatenFehler(f"Kürzel {key} ist bereits vergeben")
        if not _text(name):
            raise StammdatenFehler("Name fehlt")
        if not bereich_id or self.zeile(RX_BEREICH, int(bereich_id)) is None:
            raise StammdatenFehler("Bereich auswählen")
        d = int(drucker_id) if drucker_id not in (None, "", 0, "0") else None
        werte = {"NAME": _text(name), "BEREICH_ID": int(bereich_id), "MASCHINENNR": _text(maschinennr),
                 "PRUEFUNGEN": ",".join(_pruefungen(pruefungen)),
                 "LABELS_PRO_PRUEFUNG": _zahl(labels_pro_pruefung, "Labels je Prüfung", int, 1, 20),
                 "DRUCKER_ID": d, "AKTIV": aktiv,
                 "POS_X": None if _text(pos_x) == "" else _zahl(pos_x, "Position X", int, 0, 5000),
                 "POS_Y": None if _text(pos_y) == "" else _zahl(pos_y, "Position Y", int, 0, 5000),
                 "MW_KOMMENTAR_ESP": bool(mw_kommentar_esp), "MW_GEMEINSAME_ZEIT": bool(mw_gemeinsame_zeit),
                 "MW_LK_SENDEN": bool(mw_lk_senden), "MW_INSEL": _text(mw_insel),
                 "MW_ZEITSTEMPEL": _zeitstempel(mw_zeitstempel)}
        if (werte["POS_X"] is None) != (werte["POS_Y"] is None):
            raise StammdatenFehler("Position im Hallenplan: X und Y angeben oder beide leer lassen")
        if sap_nr is not None:              # None = unverändert lassen (z. B. TOML-Import ohne Angabe)
            werte["SAP_NR"] = _text(sap_nr)
        if bemerkung is not None:
            werte["BEMERKUNG"] = _text(bemerkung)[:200]
        if arbeitsplatz is not None:
            werte["ARBEITSPLATZ"] = _text(arbeitsplatz)[:20]
        if werkzeuge is not None:
            werte["WERKZEUGE"] = _text(werkzeuge)[:60]
        return self._speichern(RX_ANLAGE, key, self._ohne_fehlende(werte))[0]

    def setze_anlage_felder(self, key: str, **felder: str) -> None:
        """Einzelne Felder einer Anlage setzen (Import), z. B. arbeitsplatz="18001", werkzeuge="1/4/6-Fach"."""
        spalten = {"arbeitsplatz": ("ARBEITSPLATZ", 20), "werkzeuge": ("WERKZEUGE", 60), "maschinennr": ("MASCHINENNR", 30)}
        werte = {spalten[k][0]: _text(v)[:spalten[k][1]] for k, v in felder.items() if k in spalten and v is not None}
        werte = self._ohne_fehlende(werte)
        if werte:
            with self.engine.begin() as c:
                c.execute(RX_ANLAGE.update().where(RX_ANLAGE.c.KEY == key).values(**werte))

    # ------------------------------------------------------------------ Hallenplan bearbeiten
    def umbenennen(self, alt: str, neu: str, c: sa.Connection | None = None) -> str:
        """Kürzel ändern. Die Vorgeschichte (Proben, Stillstände, Rohrsätze, Messaufträge) zieht mit, damit
        die Maschine ihre Historie behält. Schon gedruckte Labels tragen weiter das alte Kürzel."""
        neu = _text(neu).upper()
        if neu == alt:
            return alt
        if not _KEY.match(neu):
            raise StammdatenFehler(f"Kürzel „{neu}“: 1–30 Zeichen, nur Buchstaben, Ziffern, - und _")
        if c is None:
            with self.engine.begin() as c2:
                return self.umbenennen(alt, neu, c2)
        if c.execute(sa.select(RX_ANLAGE.c.KEY).where(RX_ANLAGE.c.KEY == neu)).first():
            raise StammdatenFehler(f"Kürzel {neu} ist bereits vergeben")
        if not c.execute(sa.select(RX_ANLAGE.c.KEY).where(RX_ANLAGE.c.KEY == alt)).first():
            raise StammdatenFehler(f"Anlage {alt} nicht gefunden")
        c.execute(RX_ANLAGE.update().where(RX_ANLAGE.c.KEY == alt).values(KEY=neu))
        vorhanden = set(sa.inspect(c).get_table_names())
        for tabelle in VERWEISE_AUF_ANLAGE:
            if tabelle in vorhanden:
                c.execute(sa.text(f"UPDATE {tabelle} SET ANLAGE = :neu WHERE ANLAGE = :alt"), {"neu": neu, "alt": alt})
        return neu

    def hallenplan_speichern(self, bereich_id: int, eintraege: list[dict[str, Any]]) -> dict[str, int]:
        """Alle Änderungen aus dem Hallenplan-Editor in einem Rutsch (ganz oder gar nicht).
        Eintrag: alt (bisheriges Kürzel), key, name, maschinennr, sap_nr, bemerkung, aktiv, x, y (None = nicht im Plan)."""
        zaehler = {"verschoben": 0, "umbenannt": 0, "geaendert": 0}
        with self.engine.begin() as c:
            spalten = [s for s in RX_ANLAGE.c if s.name not in self.fehlende_spalten()]
            alte = {r["KEY"]: dict(r) for r in c.execute(
                sa.select(*spalten).where(RX_ANLAGE.c.BEREICH_ID == int(bereich_id))).mappings()}
            # erst alle auf Zwischennamen, damit Tauschen (EX1 <-> EX2) funktioniert
            umbenennen = [(e["alt"], _text(e.get("key")).upper()) for e in eintraege
                          if e.get("alt") in alte and _text(e.get("key")).upper() != e["alt"]]
            neue_keys = [n for _, n in umbenennen]
            if len(set(neue_keys)) != len(neue_keys):
                raise StammdatenFehler("Zwei Anlagen sollen dasselbe Kürzel bekommen")
            tmp = {}
            for i, (alt, neu) in enumerate(umbenennen):
                if not _KEY.match(neu):
                    raise StammdatenFehler(f"Kürzel „{neu}“: 1–30 Zeichen, nur Buchstaben, Ziffern, - und _")
                tmp[alt] = f"TMP-{i}-{alt}"[:30]
                self.umbenennen(alt, tmp[alt], c)
            for alt, neu in umbenennen:
                self.umbenennen(tmp[alt], neu, c)
                zaehler["umbenannt"] += 1
            for e in eintraege:
                alt = e.get("alt")
                if alt not in alte:
                    raise StammdatenFehler(f"Anlage {alt} gehört nicht zu diesem Bereich")
                key = _text(e.get("key")).upper() or alt
                if not _text(e.get("name")):
                    raise StammdatenFehler(f"{key}: Name fehlt")
                x, y = e.get("x"), e.get("y")
                pos = (None, None) if x is None or y is None else (
                    _zahl(round(float(x)), f"{key} Position X", int, 0, 5000),
                    _zahl(round(float(y)), f"{key} Position Y", int, 0, 5000))
                werte = {"NAME": _text(e.get("name")), "MASCHINENNR": _text(e.get("maschinennr")),
                         "SAP_NR": _text(e.get("sap_nr")), "BEMERKUNG": _text(e.get("bemerkung"))[:200],
                         "AKTIV": bool(e.get("aktiv", True)), "POS_X": pos[0], "POS_Y": pos[1]}
                vorher = alte[alt]
                if (vorher["POS_X"], vorher["POS_Y"]) != pos:
                    zaehler["verschoben"] += 1
                if any((vorher.get(k) or "") != (v or "") for k, v in werte.items() if k not in ("POS_X", "POS_Y", "AKTIV")) \
                        or bool(vorher["AKTIV"]) != werte["AKTIV"]:
                    zaehler["geaendert"] += 1
                c.execute(RX_ANLAGE.update().where(RX_ANLAGE.c.KEY == key).values(**self._ohne_fehlende(werte)))
        return zaehler

    def speichere_teil(self, teilenummer: str, *, bezeichnung: str = "", material: str = "", verfahren: str = "",
                       bereich_id: Any = None, pruef_intervall_h: Any = None, aktiv: bool = True,
                       neu: bool = False, kunde: str | None = None, extruder: str | None = None,
                       werkzeug: str | None = None, rohre: str | None = None,
                       stundenleistung: Any = None, stangenlaenge: Any = None) -> str:
        nr = _text(teilenummer)
        if not nr:
            raise StammdatenFehler("Teilenummer fehlt")
        if neu and self.zeile(RX_TEIL, nr) is not None:
            raise StammdatenFehler(f"Teilenummer {nr} ist bereits angelegt")
        b = int(bereich_id) if bereich_id not in (None, "", 0, "0") else None
        werte = {"BEZEICHNUNG": _text(bezeichnung), "MATERIAL": _text(material), "VERFAHREN": _text(verfahren),
                 "BEREICH_ID": b, "AKTIV": aktiv,
                 "PRUEF_INTERVALL_H": None if _text(pruef_intervall_h) == "" else
                 _zahl(pruef_intervall_h, "Messintervall", float, 0.5, 8760)}
        for spalte, wert, laenge in (("KUNDE", kunde, 60), ("EXTRUDER", extruder, 60), ("WERKZEUG", werkzeug, 60),
                                     ("ROHRE", rohre, 40)):
            if wert is not None:                # None = unverändert lassen
                werte[spalte] = _text(wert)[:laenge]
        if stangenlaenge is not None:
            werte["STANGENLAENGE_M"] = None if _text(stangenlaenge) == "" else \
                _zahl(str(stangenlaenge).replace(",", "."), "Stangenlänge", float, 0.05, 50)
        if stundenleistung is not None:
            werte["STUNDENLEISTUNG"] = None if _text(stundenleistung) == "" else \
                _zahl(str(stundenleistung).replace(",", "."), "Stundenleistung", float, 0.0001, 1e6)
        f = self.fehlende_spalten_teil()
        return self._speichern(RX_TEIL, nr, {k: v for k, v in werte.items() if k not in f})[0]

    # ------------------------------------------------------------------ Import
    def _id_nach_name(self, tabelle: sa.Table, name: str, **filter_: Any) -> int | None:
        q = sa.select(tabelle.c.ID).where(tabelle.c.NAME == name)
        for k, v in filter_.items():
            q = q.where(tabelle.c[k] == v)
        with self.engine.connect() as c:
            r = c.execute(q).first()
            return r[0] if r else None

    def importiere_toml(self, pfad: str | Path) -> ImportErgebnis:
        """Legt an bzw. aktualisiert anhand von Name/Kürzel/Teilenummer. Was in der Datei fehlt, bleibt unverändert."""
        roh = tomllib.loads(Path(pfad).read_text(encoding="utf-8"))
        erg = ImportErgebnis()

        def drucker_id(name: Any) -> int | None:
            if not _text(name):
                return None
            i = self._id_nach_name(RX_DRUCKER, _text(name))
            if i is None:
                raise StammdatenFehler(f"Drucker '{name}' ist nicht definiert")
            return i

        for d in roh.get("drucker", []):
            alt = self._id_nach_name(RX_DRUCKER, _text(d.get("name")))
            self.speichere_drucker(alt, name=d.get("name", ""), art=d.get("art", "netzwerk"), host=d.get("host", ""),
                                   port=d.get("port", 9100), ordner=d.get("ordner", ""),
                                   breite_mm=d.get("breite_mm", 50), hoehe_mm=d.get("hoehe_mm", 30),
                                   dpi=d.get("dpi", 203), standort=d.get("standort", ""),
                                   aktiv=d.get("aktiv", True))
            erg.zaehle("Drucker", alt is None)

        for abt in roh.get("abteilung", []):
            alt = self._id_nach_name(RX_ABTEILUNG, _text(abt.get("name")))
            abt_id = self.speichere_abteilung(alt, name=abt.get("name", ""), aktiv=abt.get("aktiv", True))
            erg.zaehle("Abteilungen", alt is None)
            for ber in abt.get("bereich", []):
                alt = self._id_nach_name(RX_BEREICH, _text(ber.get("name")), ABTEILUNG_ID=abt_id)
                ber_id = self.speichere_bereich(alt, name=ber.get("name", ""), abteilung_id=abt_id,
                                                drucker_id=drucker_id(ber.get("drucker")),
                                                lk_abteilung=ber.get("lk_abteilung", ""),
                                                aktiv=ber.get("aktiv", True))
                erg.zaehle("Bereiche", alt is None)
                mw_bereich = ber.get("messwerterfassung", {})
                for an in ber.get("anlage", []):
                    key = _text(an.get("kuerzel") or an.get("key")).upper()
                    neu = self.zeile(RX_ANLAGE, key) is None
                    mw = {**mw_bereich, **an.get("messwerterfassung", {})}
                    self.speichere_anlage(key, name=an.get("name", key), bereich_id=ber_id,
                                          pruefungen=an.get("pruefungen", [pp.FLACHZUG]),
                                          labels_pro_pruefung=an.get("labels_pro_pruefung", 1),
                                          maschinennr=_text(an.get("maschinennr")),
                                          drucker_id=drucker_id(an.get("drucker")),
                                          pos_x=(an.get("position") or [None, None])[0],
                                          pos_y=(an.get("position") or [None, None])[1],
                                          aktiv=an.get("aktiv", True),
                                          mw_kommentar_esp=mw.get("kommentar_esp", True),
                                          mw_zeitstempel=mw.get("zeitstempel", "ESP"),
                                          mw_gemeinsame_zeit=mw.get("gemeinsame_zeit", False),
                                          mw_lk_senden=mw.get("lk_senden", True),
                                          mw_insel=str(mw.get("insel", "")),
                                          sap_nr=None if an.get("sap_nr") is None else _text(an.get("sap_nr")),
                                          bemerkung=an.get("bemerkung"))
                    erg.zaehle("Anlagen", neu)
                for t in ber.get("teil", []):
                    self._teil_import(t, ber_id, erg)

        for t in roh.get("teil", []):
            ber_id = None
            if t.get("bereich"):
                ber_id = self._id_nach_name(RX_BEREICH, _text(t["bereich"]))
                if ber_id is None:
                    raise StammdatenFehler(f"Teil {t.get('teilenummer')}: Bereich '{t['bereich']}' unbekannt")
            self._teil_import(t, ber_id, erg)
        return erg

    def _teil_import(self, t: dict[str, Any], bereich_id: int | None, erg: ImportErgebnis) -> None:
        nr = _text(t.get("teilenummer"))
        neu = self.zeile(RX_TEIL, nr) is None
        self.speichere_teil(nr, bezeichnung=t.get("bezeichnung", ""), material=t.get("material", ""),
                            verfahren=t.get("verfahren", ""), bereich_id=bereich_id,
                            pruef_intervall_h=t.get("intervall_h"), aktiv=t.get("aktiv", True))
        erg.zaehle("Teile", neu)
