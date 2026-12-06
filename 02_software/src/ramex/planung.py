"""Auftragsplanung – Python-Version der Blätter "Pipeline" und "Prio-Liste" aus RAM Planung.xlsx.

Pipeline: offene Fertigungsaufträge je Arbeitsplatz (FA, Teil, Termin, Zuständigkeit, Anmerkung, Werkzeug).
Prio-Liste: dieselben Aufträge in Reihenfolge, ergänzt um mögliche Extruder, Rohre, Rohstoff (aus der
Extruderzuordnung = RX_Teil) und farbige Hinweise. Die Farben der Excel werden hier zu Hinweisen, die das
System selbst ableitet (Termin, mehrere Aufträge je Teil, läuft gerade, als Folge eingeplant) bzw. zu
Häkchen, die die Dispo setzt (gerüstet, muss noch gedruckt werden, Arbeitsplatz anpassen, manuell eingeplant).
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .db import metadata

RX_AUFTRAG = sa.Table(
    "RX_Auftrag", metadata,
    sa.Column("FA", sa.Unicode(30), primary_key=True),
    sa.Column("TEILENUMMER", sa.Unicode(50)),
    sa.Column("ARBEITSPLATZ", sa.Unicode(20)),          # SAP-Arbeitsplatz, z. B. 18003
    sa.Column("ANLAGE", sa.String(30)),                  # fest eingeplanter Extruder (sonst über den Arbeitsplatz)
    sa.Column("TERMIN", sa.Date),                        # Termin laut Planung (Excel: Startdatum / Endatum)
    sa.Column("PRIO", sa.Integer, nullable=False),       # Reihenfolge, 1 = zuerst
    sa.Column("MENGE", sa.Float),
    sa.Column("WERKZEUG", sa.Unicode(60)),
    sa.Column("ZUSTAENDIG", sa.Unicode(100)),
    sa.Column("ANMERKUNG", sa.Unicode(500)),
    sa.Column("GERUESTET", sa.Boolean, nullable=False, default=False),
    sa.Column("DRUCK_OFFEN", sa.Boolean, nullable=False, default=False),    # Auftrag muss noch gedruckt werden
    sa.Column("AP_ANPASSEN", sa.Boolean, nullable=False, default=False),    # Arbeitsplatz muss noch angepasst werden
    sa.Column("MANUELL", sa.Boolean, nullable=False, default=False),        # manuell eingeplanter Folgeauftrag
    sa.Column("ERLEDIGT_AM", sa.DateTime),
    sa.Column("ANGELEGT_AM", sa.DateTime, nullable=False),
    sa.Column("GEAENDERT_AM", sa.DateTime),
    sa.Column("GEAENDERT_VON", sa.Unicode(100)),
)
PLANUNG_TABELLEN = [RX_AUFTRAG]
FLAGS = {"GERUESTET": "gerüstet", "DRUCK_OFFEN": "muss noch gedruckt werden", "AP_ANPASSEN": "Arbeitsplatz anpassen",
         "MANUELL": "manuell eingeplant"}


class PlanungFehler(ValueError):
    pass


@dataclass
class Hinweis:
    text: str
    art: str            # err | warn | ok | info


@dataclass
class Auftrag:
    fa: str
    teilenummer: str
    arbeitsplatz: str
    anlage: str                     # fest eingeplant
    termin: dt.date | None
    prio: int
    menge: float | None
    werkzeug: str
    zustaendig: str
    anmerkung: str
    flags: dict[str, bool]
    erledigt_am: dt.datetime | None
    geaendert_am: dt.datetime | None = None
    geaendert_von: str = ""
    # abgeleitet
    extruder: str = ""              # eingeplant (fest) oder über den Arbeitsplatz
    laeuft_auf: str = ""            # Belegung: aktueller FA einer Maschine
    folge_von: str = ""             # Belegung: als Folge-FA eingeplant
    teil: dict[str, Any] = field(default_factory=dict)
    hinweise: list[Hinweis] = field(default_factory=list)
    prognose: Any = None            # prognose.Prognose (wird von der Seite ergänzt)
    balken: dict[str, Any] | None = None
    prognose_verfehlt: bool = False

    @property
    def weitere_hinweise(self) -> list[Hinweis]:
        return [h for h in self.hinweise if not h.text.startswith("Termin ") and not h.text.startswith("Termin:")]

    @property
    def termin_art(self) -> str:
        return next((h.art for h in self.hinweise if h.text.startswith("Termin")), "")


def _text(v: Any, laenge: int) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()[:laenge]


def _datum(v: Any) -> dt.date | None:
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for f in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    raise PlanungFehler(f"Termin „{s}“: bitte als TT.MM.JJJJ eingeben")


class PlanungRepo:
    def __init__(self, engine: Engine):
        self.engine = engine

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=PLANUNG_TABELLEN)

    # ------------------------------------------------------------------ Lesen
    def auftraege(self, *, stamm: Any = None, belegung: Any = None, mit_erledigten: bool = False,
                  heute: dt.date | None = None) -> list[Auftrag]:
        q = sa.select(RX_AUFTRAG).order_by(RX_AUFTRAG.c.PRIO, RX_AUFTRAG.c.FA)
        if not mit_erledigten:
            q = q.where(RX_AUFTRAG.c.ERLEDIGT_AM.is_(None))
        with self.engine.connect() as c:
            rows = list(c.execute(q).mappings())
        out = [Auftrag(r["FA"], r["TEILENUMMER"] or "", r["ARBEITSPLATZ"] or "", r["ANLAGE"] or "", r["TERMIN"],
                       r["PRIO"], r["MENGE"], r["WERKZEUG"] or "", r["ZUSTAENDIG"] or "", r["ANMERKUNG"] or "",
                       {k: bool(r[k]) for k in FLAGS}, r["ERLEDIGT_AM"], r["GEAENDERT_AM"], r["GEAENDERT_VON"] or "")
               for r in rows]
        self._ableiten(out, stamm, belegung, heute or dt.date.today())
        return out

    def auftrag(self, fa: str, **kw: Any) -> Auftrag | None:
        return next((a for a in self.auftraege(mit_erledigten=True, **kw) if a.fa == fa), None)

    @staticmethod
    def _ableiten(auftraege: list[Auftrag], stamm: Any, belegung: Any, heute: dt.date) -> None:
        """Die Farben der Prio-Liste als Hinweise – vom System berechnet statt von Hand eingefärbt."""
        anlagen = stamm.anlagen(nur_aktiv=True) if stamm is not None else []
        nach_ap = {a.arbeitsplatz: a.key for a in anlagen if getattr(a, "arbeitsplatz", "")}
        teile: dict[str, dict[str, Any]] = {}
        if stamm is not None:
            teile = {t["TEILENUMMER"]: t for t in stamm.teile(limit=100000)}
        bel = belegung.alle() if belegung is not None else {}
        laeuft = {b.fa: k for k, b in bel.items() if b.fa}
        folge = {}
        for k, b in bel.items():
            for fa in re.findall(r"\d{5,}", f"{b.folge_fa} {b.folge_fa_manuell}"):
                folge.setdefault(fa, k)
        offen_je_teil: dict[str, int] = {}
        for a in auftraege:
            if not a.erledigt_am and a.teilenummer:
                offen_je_teil[a.teilenummer] = offen_je_teil.get(a.teilenummer, 0) + 1
        for a in auftraege:
            a.extruder = a.anlage or nach_ap.get(a.arbeitsplatz, "")
            a.teil = teile.get(a.teilenummer, {})
            a.laeuft_auf = laeuft.get(a.fa, "")
            a.folge_von = folge.get(a.fa, "")
            h = a.hinweise
            if a.erledigt_am:
                h.append(Hinweis("erledigt", "info"))
                continue
            if a.laeuft_auf:
                h.append(Hinweis(f"läuft auf {a.laeuft_auf}", "ok"))
            elif a.folge_von:
                h.append(Hinweis(f"als Folge eingeplant ({a.folge_von})", "info"))
            if a.termin:
                tage = (a.termin - heute).days
                if tage < 0:
                    h.append(Hinweis(f"Termin überschritten ({-tage} T)", "err"))
                elif tage <= 7:
                    h.append(Hinweis(f"Termin in {tage} T" if tage else "Termin heute", "warn"))
                elif tage > 14:
                    h.append(Hinweis("Termin: Puffer > 2 Wochen", "ok"))
            if offen_je_teil.get(a.teilenummer, 0) > 1:
                h.append(Hinweis(f"{offen_je_teil[a.teilenummer]} Aufträge für dieses Teil", "info"))
            for k, text in FLAGS.items():
                if a.flags[k]:
                    h.append(Hinweis(text, "warn" if k in ("DRUCK_OFFEN", "AP_ANPASSEN") else "info"))
            ex = [x.strip() for x in (a.teil.get("EXTRUDER") or "").split(",") if x.strip()]
            if a.extruder and ex and a.extruder not in ex:
                h.append(Hinweis(f"{a.extruder} ist für das Teil nicht vorgesehen", "warn"))

    # ------------------------------------------------------------------ Schreiben
    def speichern(self, fa: str, werte: dict[str, Any], *, neu: bool = False, benutzer: str = "",
                  alt_fa: str | None = None) -> str:
        fa = _text(fa, 30)
        if not re.fullmatch(r"[A-Za-z0-9_./-]{3,30}", fa):
            raise PlanungFehler("FA-Nummer fehlt oder enthält ungültige Zeichen")
        jetzt = dt.datetime.now()
        daten: dict[str, Any] = {}
        for k, n in (("teilenummer", 50), ("arbeitsplatz", 20), ("anlage", 30), ("werkzeug", 60),
                     ("zustaendig", 100), ("anmerkung", 500)):
            if k in werte:
                daten[k.upper()] = _text(werte[k], n) or None
        if "termin" in werte:
            daten["TERMIN"] = _datum(werte["termin"])
        if "menge" in werte:
            m = _text(werte["menge"], 20).replace(",", ".")
            try:
                daten["MENGE"] = float(m) if m else None
            except ValueError:
                raise PlanungFehler("Menge: bitte eine Zahl eingeben")
        for k in FLAGS:
            if k.lower() in werte:
                daten[k] = bool(werte[k.lower()])
        with self.engine.begin() as c:
            vorhanden = c.execute(sa.select(RX_AUFTRAG.c.FA).where(RX_AUFTRAG.c.FA == (alt_fa or fa))).first()
            if neu and c.execute(sa.select(RX_AUFTRAG.c.FA).where(RX_AUFTRAG.c.FA == fa)).first():
                raise PlanungFehler(f"FA {fa} ist schon in der Planung")
            if vorhanden and not neu:
                if alt_fa and alt_fa != fa and c.execute(sa.select(RX_AUFTRAG.c.FA).where(RX_AUFTRAG.c.FA == fa)).first():
                    raise PlanungFehler(f"FA {fa} ist schon in der Planung")
                c.execute(RX_AUFTRAG.update().where(RX_AUFTRAG.c.FA == (alt_fa or fa)).values(
                    FA=fa, GEAENDERT_AM=jetzt, GEAENDERT_VON=benutzer[:100] or None, **daten))
            else:
                prio = werte.get("prio") or (c.execute(sa.select(sa.func.max(RX_AUFTRAG.c.PRIO))).scalar() or 0) + 1
                c.execute(RX_AUFTRAG.insert().values(FA=fa, PRIO=int(prio), ANGELEGT_AM=jetzt, GEAENDERT_AM=jetzt,
                                                     GEAENDERT_VON=benutzer[:100] or None,
                                                     **({k: False for k in FLAGS} | daten)))
        return fa

    def verschieben(self, fa: str, richtung: int) -> None:
        """Eine Position nach oben (-1) oder unten (+1) unter den offenen Aufträgen."""
        offen = [a.fa for a in self.auftraege()]
        if fa not in offen:
            raise PlanungFehler("Auftrag nicht gefunden oder erledigt")
        i = offen.index(fa)
        j = i + (1 if richtung > 0 else -1)
        if not 0 <= j < len(offen):
            return
        offen[i], offen[j] = offen[j], offen[i]
        self._nummerieren(offen)

    def _nummerieren(self, reihenfolge: list[str]) -> None:
        with self.engine.begin() as c:
            for n, fa in enumerate(reihenfolge, start=1):
                c.execute(RX_AUFTRAG.update().where(RX_AUFTRAG.c.FA == fa).values(PRIO=n))

    def erledigen(self, fa: str, erledigt: bool = True, benutzer: str = "") -> None:
        with self.engine.begin() as c:
            c.execute(RX_AUFTRAG.update().where(RX_AUFTRAG.c.FA == fa).values(
                ERLEDIGT_AM=dt.datetime.now() if erledigt else None, GEAENDERT_AM=dt.datetime.now(),
                GEAENDERT_VON=benutzer[:100] or None))
        if not erledigt:
            self._nummerieren([a.fa for a in self.auftraege() if a.fa != fa] + [fa])

    def loeschen(self, fa: str) -> None:
        with self.engine.begin() as c:
            c.execute(RX_AUFTRAG.delete().where(RX_AUFTRAG.c.FA == fa))


# ---------------------------------------------------------------------- Import aus RAM Planung.xlsx
def _zelle(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return "" if s in ("-", "0", "#REF!", "kein Auftrag") else s


def lese_pipeline(datei: str | Path) -> list[dict[str, Any]]:
    """Pipeline (FA, Teil, Termin, AP, Zuständigkeit, Anmerkung, Werkzeug) in der Reihenfolge des Blatts,
    ergänzt um den fest eingeplanten Extruder aus der Prio-Liste."""
    import openpyxl
    wb = openpyxl.load_workbook(datei, data_only=True, read_only=True)
    if "Pipeline" not in wb.sheetnames:
        raise PlanungFehler("Blatt „Pipeline“ nicht gefunden")
    extruder: dict[str, str] = {}
    if "Prio-Liste" in wb.sheetnames:
        for r in wb["Prio-Liste"].iter_rows(min_row=2, max_col=11, values_only=True):
            r = list(r) + [None] * 11
            fa, ex = _zelle(r[2]), _zelle(r[1])
            m = re.match(r"Extruder\s*0*(\d+)\s*/\s*(\d+)", ex)
            if fa and m:
                extruder[fa] = m.group(2)            # Maschinennummer
    out = []
    for r in wb["Pipeline"].iter_rows(min_row=2, max_col=8, values_only=True):
        r = list(r) + [None] * 8
        fa = _zelle(r[0])
        if not re.fullmatch(r"\d{5,}", fa):
            continue
        out.append({"fa": fa, "teilenummer": _zelle(r[1]), "termin": r[2] if r[2] else None,
                    "arbeitsplatz": _zelle(r[4]), "zustaendig": _zelle(r[5]), "anmerkung": _zelle(r[6]),
                    "werkzeug": _zelle(r[7]), "maschinennr": extruder.get(fa, "")})
    return out


def importiere_pipeline(datei: str | Path, planung: PlanungRepo, stamm: Any, benutzer: str = "import") -> dict[str, int]:
    """Neue Aufträge anlegen, vorhandene ergänzen; die Reihenfolge der Excel wird zur Prio.
    Häkchen (gerüstet …) bleiben, wie sie in RAMEX gesetzt sind – die Farben der Excel lassen sich nicht
    zuverlässig lesen (bedingte Formatierung)."""
    nach_nr = {a.maschinennr: a.key for a in stamm.anlagen() if a.maschinennr}
    vorhanden = {a.fa for a in planung.auftraege(mit_erledigten=True)}
    zeilen = lese_pipeline(datei)
    for i, z in enumerate(zeilen, start=1):
        werte = {k: z[k] for k in ("teilenummer", "termin", "arbeitsplatz", "zustaendig", "anmerkung", "werkzeug")}
        if z["maschinennr"] in nach_nr:
            werte["anlage"] = nach_nr[z["maschinennr"]]
        werte["prio"] = i
        planung.speichern(z["fa"], werte, neu=z["fa"] not in vorhanden, benutzer=benutzer)
    reihenfolge = [z["fa"] for z in zeilen]
    rest = [a.fa for a in planung.auftraege() if a.fa not in reihenfolge]
    planung._nummerieren(reihenfolge + rest)
    return {"neu": sum(1 for z in zeilen if z["fa"] not in vorhanden),
            "aktualisiert": sum(1 for z in zeilen if z["fa"] in vorhanden)}
