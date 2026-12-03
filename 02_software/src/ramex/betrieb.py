"""Was macht der Extruder gerade – und wie? Abgeleitet aus Druck und Temperaturen (später PM Quality Live).

  Abschnitte   Zeitverlauf des Betriebszustands (läuft, heizt auf, kühlt ab, warm ohne Druck, steht),
               geglättet, damit das Nachfüllen zwischen zwei Kolbenhüben keinen Stillstand erzeugt.
  Stillstand   automatisch erkannt (alles außer „läuft“). Der Grund kommt vom Werker (RX_StillstandGrund);
               er gilt für den Stillstand, in dessen Zeitraum er erfasst wurde.
  Signale      für den Hallenmonitor: seit wann im aktuellen Zustand, Anlauf, Stabilität (Streuung von
               Spitzendruck und Temperaturen in der letzten Stunde).

Die Schwellen sind Startwerte – an echten PM-Quality-Kurven nachjustieren (Konstanten unten).
"""
from __future__ import annotations

import datetime as dt
from collections import deque
from dataclasses import dataclass, field
from statistics import mean, pstdev
from typing import Any, Iterable

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .db import metadata
from .prozessdaten import (DRUCK_LAEUFT_BAR, FENSTER_MIN, STEIGUNG_C_MIN, TEMP_WARM_C, TEMPERATUREN, Betrieb,
                           Verlauf)

MIN_ABSCHNITT_MIN = 6          # kürzere Abschnitte gehen im Nachbarn auf (Rauschen, Nachfüllen)
ANLAUF_H = 2.0                 # so lange nach dem Anlaufen gilt der Extruder als "im Anlauf"
STABIL_FENSTER_MIN = 60        # Stabilität über die letzte Stunde
DRUCK_BUCKET_MIN = 10          # Spitzendruck je 10 min (mindestens ein Kolbenhub)
# Stufen der Stabilität: (Temperatur-Streuung °C, Variationskoeffizient Spitzendruck %)
RUHIG = (2.0, 6.0)
UNRUHIG = (5.0, 15.0)

STANDARD_GRUENDE = ("Prüfung", "Qualitätsprobleme", "Hubrisse", "Kein Auftrag", "Rohrwechsel",
                    "Wartung / Reparatur", "Materialmangel", "Personalmangel", "Sonstiges")

RX_STILLSTANDGRUND = sa.Table(
    "RX_StillstandGrund", metadata,
    sa.Column("ID", sa.Integer, primary_key=True, autoincrement=True),
    sa.Column("ANLAGE", sa.String(30), nullable=False, index=True),
    sa.Column("ZEIT", sa.DateTime, nullable=False),          # Zeitpunkt innerhalb des Stillstands
    sa.Column("GRUND", sa.Unicode(60), nullable=False),
    sa.Column("BEMERKUNG", sa.Unicode(500)),
    sa.Column("BENUTZER", sa.Unicode(100)),
    sa.Column("ERFASST_AM", sa.DateTime, nullable=False),
)


@dataclass
class Abschnitt:
    von: dt.datetime
    bis: dt.datetime
    betrieb: Betrieb
    grund: str | None = None
    bemerkung: str | None = None
    offen_links: bool = False      # beginnt schon vor dem betrachteten Fenster

    @property
    def stillstand(self) -> bool:
        return self.betrieb not in (Betrieb.LAEUFT, Betrieb.UNBEKANNT)

    @property
    def dauer(self) -> dt.timedelta:
        return self.bis - self.von


def betrieb_je_punkt(v: Verlauf) -> list[Betrieb]:
    """Betriebszustand zu jedem Zeitpunkt – dieselben Regeln wie prozessdaten.betrieb(), gleitendes Fenster."""
    n = len(v)
    out: list[Betrieb] = []
    if n == 0:
        return out
    temps = []
    for i in range(n):
        w = [v.werte[k][i] for k in TEMPERATUREN if v.werte[k][i] is not None]
        temps.append(sum(w) / len(w) if w else None)
    druck = v.werte["druck"]
    fenster = dt.timedelta(minutes=FENSTER_MIN)
    links = 0
    maxq: deque[int] = deque()      # Indizes mit absteigendem Druck: Fenster-Maximum in O(1)
    for i in range(n):
        while druck[i] is not None and maxq and (druck[maxq[-1]] or 0) <= druck[i]:
            maxq.pop()
        if druck[i] is not None:
            maxq.append(i)
        while v.zeiten[i] - v.zeiten[links] > fenster:
            links += 1
        while maxq and maxq[0] < links:
            maxq.popleft()
        if i == links or temps[i] is None or temps[links] is None:
            out.append(out[-1] if out else Betrieb.UNBEKANNT)
            continue
        minuten = max((v.zeiten[i] - v.zeiten[links]).total_seconds() / 60, 1e-6)
        steigung = (temps[i] - temps[links]) / minuten
        p_max = druck[maxq[0]] if maxq else None
        if p_max is not None and p_max >= DRUCK_LAEUFT_BAR:
            out.append(Betrieb.LAEUFT)
        elif steigung >= STEIGUNG_C_MIN:
            out.append(Betrieb.AUFHEIZEN)
        elif steigung <= -STEIGUNG_C_MIN:
            out.append(Betrieb.ABKUEHLEN)
        else:
            out.append(Betrieb.BEREIT if temps[i] >= TEMP_WARM_C else Betrieb.STEHT)
    return out


def abschnitte(v: Verlauf, bis: dt.datetime | None = None) -> list[Abschnitt]:
    """Zusammenhängende Abschnitte gleichen Zustands; sehr kurze werden dem vorherigen zugeschlagen."""
    zustaende = betrieb_je_punkt(v)
    if not zustaende:
        return []
    roh: list[Abschnitt] = []
    for t, b in zip(v.zeiten, zustaende):
        if roh and roh[-1].betrieb is b:
            roh[-1].bis = t
        else:
            if roh:
                roh[-1].bis = t
            roh.append(Abschnitt(t, t, b))
    roh[-1].bis = max(bis or v.zeiten[-1], v.zeiten[-1])
    glatt: list[Abschnitt] = []
    kurz = dt.timedelta(minutes=MIN_ABSCHNITT_MIN)
    for a in roh:
        if glatt and (a.dauer < kurz or a.betrieb is glatt[-1].betrieb):
            glatt[-1].bis = a.bis
        else:
            glatt.append(a)
    # ein kurzer erster Abschnitt geht im zweiten auf
    if len(glatt) > 1 and glatt[0].dauer < kurz:
        glatt[1].von = glatt[0].von
        glatt.pop(0)
    glatt[0].offen_links = True
    return glatt


def gruende_zuordnen(abschn: list[Abschnitt], gruende: Iterable[dict[str, Any]]) -> list[Abschnitt]:
    """Je Stillstand der zuletzt erfasste Grund, dessen Zeitpunkt im Stillstand liegt."""
    gruende = sorted(gruende, key=lambda g: g["ERFASST_AM"])
    for a in abschn:
        if a.stillstand:
            treffer = [g for g in gruende if a.von <= g["ZEIT"] <= a.bis + dt.timedelta(minutes=1)]
            if treffer:
                a.grund, a.bemerkung = treffer[-1]["GRUND"], treffer[-1]["BEMERKUNG"]
    return abschn


@dataclass
class Signale:
    betrieb: Betrieb = Betrieb.UNBEKANNT
    seit: dt.datetime | None = None
    seit_offen: bool = False                 # Zustand dauert schon länger als das Fenster
    anlauf: bool = False
    stabil: str = ""                         # "ruhig" | "unruhig" | "stark" | "" (läuft nicht / zu kurz)
    temp_streuung: float | None = None       # °C, größte Standardabweichung einer Zone
    druck_cv: float | None = None            # % Variationskoeffizient des Spitzendrucks
    druck_spitze: float | None = None        # bar, Mittel der Spitzendrücke der letzten Stunde
    grund: str | None = None
    abschnitte: list[Abschnitt] = field(default_factory=list)

    @property
    def stillstand(self) -> bool:
        return self.betrieb not in (Betrieb.LAEUFT, Betrieb.UNBEKANNT)

    @property
    def stabil_text(self) -> str:
        return {"ruhig": "ruhig", "unruhig": "schwankt", "stark": "starke Schwankung"}.get(self.stabil, "")


def stabilitaet(fein: Verlauf, ab: dt.datetime) -> tuple[str, float | None, float | None, float | None]:
    """Streuung der Temperaturen und des Spitzendrucks je Hub-Fenster seit `ab` (höchstens die letzte Stunde)."""
    idx = [i for i, t in enumerate(fein.zeiten) if t >= ab]
    if len(idx) < 10 or (fein.zeiten[idx[-1]] - fein.zeiten[idx[0]]) < dt.timedelta(minutes=30):
        return "", None, None, None
    streuung = 0.0
    for k in TEMPERATUREN:
        w = [fein.werte[k][i] for i in idx if fein.werte[k][i] is not None]
        if len(w) > 2:
            streuung = max(streuung, pstdev(w))
    spitzen: dict[int, float] = {}
    t0 = fein.zeiten[idx[0]]
    for i in idx:
        p = fein.werte["druck"][i]
        if p is not None:
            b = int((fein.zeiten[i] - t0).total_seconds() // (DRUCK_BUCKET_MIN * 60))
            spitzen[b] = max(spitzen.get(b, 0.0), p)
    werte = list(spitzen.values())[:-1] or list(spitzen.values())   # letzter Eimer evtl. unvollständig
    if len(werte) < 2 or mean(werte) <= 0:
        return "", round(streuung, 1), None, None
    cv = pstdev(werte) / mean(werte) * 100
    stufe = "ruhig" if streuung <= RUHIG[0] and cv <= RUHIG[1] else \
        ("unruhig" if streuung <= UNRUHIG[0] and cv <= UNRUHIG[1] else "stark")
    return stufe, round(streuung, 1), round(cv, 1), round(mean(werte))


def signale(grob: Verlauf, fein: Verlauf, jetzt: dt.datetime, gruende: Iterable[dict[str, Any]] = ()) -> Signale:
    """grob: lange Historie (Abschnitte, „seit wann“), fein: letzte Stunde hoch aufgelöst (Stabilität)."""
    abschn = gruende_zuordnen(abschnitte(grob, jetzt), gruende)
    if not abschn:
        return Signale()
    akt = abschn[-1]
    s = Signale(betrieb=akt.betrieb, seit=akt.von, seit_offen=akt.offen_links, grund=akt.grund, abschnitte=abschn)
    if akt.betrieb is Betrieb.LAEUFT:
        s.anlauf = not akt.offen_links and (jetzt - akt.von) < dt.timedelta(hours=ANLAUF_H)
        ab = max(akt.von + dt.timedelta(minutes=10), jetzt - dt.timedelta(minutes=STABIL_FENSTER_MIN))
        s.stabil, s.temp_streuung, s.druck_cv, s.druck_spitze = stabilitaet(fein, ab)
    return s


def anteile(abschn: list[Abschnitt], von: dt.datetime, bis: dt.datetime) -> list[dict[str, Any]]:
    """Für Zustandsband/Leiste: Abschnitte als Prozent des Fensters."""
    spanne = max((bis - von).total_seconds(), 1.0)
    out = []
    for a in abschn:
        a_von, a_bis = max(a.von, von), min(a.bis, bis)
        if a_bis <= a_von:
            continue
        out.append({"links": (a_von - von).total_seconds() / spanne * 100,
                    "breite": (a_bis - a_von).total_seconds() / spanne * 100, "abschnitt": a})
    return out


class StillstandRepo:
    def __init__(self, engine: Engine):
        self.engine = engine

    def init_tabellen(self) -> None:
        metadata.create_all(self.engine, tables=[RX_STILLSTANDGRUND])

    def setze(self, anlage: str, grund: str, *, zeit: dt.datetime | None = None, bemerkung: str = "",
              benutzer: str = "", erlaubt: Iterable[str] = STANDARD_GRUENDE) -> None:
        grund = grund.strip()
        if grund not in tuple(erlaubt):
            raise ValueError("Grund aus der Liste wählen")
        jetzt = dt.datetime.now()
        with self.engine.begin() as c:
            c.execute(RX_STILLSTANDGRUND.insert().values(
                ANLAGE=anlage, ZEIT=zeit or jetzt, GRUND=grund, BEMERKUNG=bemerkung.strip()[:500] or None,
                BENUTZER=benutzer or None, ERFASST_AM=jetzt))

    def gruende(self, anlage: str | None, von: dt.datetime, bis: dt.datetime) -> list[dict[str, Any]]:
        q = sa.select(RX_STILLSTANDGRUND).where(RX_STILLSTANDGRUND.c.ZEIT >= von, RX_STILLSTANDGRUND.c.ZEIT <= bis)
        if anlage:
            q = q.where(RX_STILLSTANDGRUND.c.ANLAGE == anlage)
        with self.engine.connect() as c:
            return [dict(r) for r in c.execute(q.order_by(RX_STILLSTANDGRUND.c.ERFASST_AM)).mappings()]
