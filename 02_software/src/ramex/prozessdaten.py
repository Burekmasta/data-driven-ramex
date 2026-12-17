"""Prozessdaten der Extruder: Druck und vier Temperaturzonen als Zeitverlauf.

Die Oberfläche kennt nur das Protokoll `Prozessdatenquelle`. Heute liefert `Simulation` plausible Kurven
für Demo und Entwicklung; später liest eine Quelle für PM Quality Live dieselben Kanäle aus –
ohne dass Hallenplan oder Diagramme angepasst werden müssen.

Aus den Kurven wird der Betriebszustand abgeleitet (läuft, heizt auf, kühlt ab, bereit, steht).
"""
from __future__ import annotations

import datetime as dt
import math
import zlib
from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Protocol

KANAELE = ("druck", "t1", "t2", "t3", "t4")


@dataclass(frozen=True)
class Kanal:
    key: str
    name: str
    einheit: str


KANAL_INFO = {
    "druck": Kanal("druck", "Druck", "bar"),
    "t1": Kanal("t1", "Zone 1", "°C"),
    "t2": Kanal("t2", "Zone 2", "°C"),
    "t3": Kanal("t3", "Zone 3", "°C"),
    "t4": Kanal("t4", "Zone 4", "°C"),
}
TEMPERATUREN = ("t1", "t2", "t3", "t4")
# Weitere Kanäle (nur PM-QUALITY): eigene Diagramme unter Druck/Temperatur
ZUSATZ_INFO = {
    "zyklus": Kanal("zyklus", "Zykluszeit", "s"),
    "hub": Kanal("hub", "Hub", "mm"),
    "status": Kanal("status", "Produktionsstatus", ""),
}


@dataclass
class Verlauf:
    """Zeitreihe mit gemeinsamer Zeitachse; fehlende Werte sind None."""
    zeiten: list[dt.datetime] = field(default_factory=list)
    werte: dict[str, list[float | None]] = field(default_factory=lambda: {k: [] for k in KANAELE})

    def __len__(self) -> int:
        return len(self.zeiten)

    def letzter(self, kanal: str) -> float | None:
        for v in reversed(self.werte[kanal]):
            if v is not None:
                return v
        return None


class Betrieb(str, Enum):
    LAEUFT = "laeuft"
    AUFHEIZEN = "aufheizen"
    ABKUEHLEN = "abkuehlen"
    BEREIT = "bereit"
    STEHT = "steht"
    UNBEKANNT = "unbekannt"

    @property
    def text(self) -> str:
        return {"laeuft": "läuft", "aufheizen": "heizt auf", "abkuehlen": "kühlt ab", "bereit": "warm, ohne Druck",
                "steht": "steht", "unbekannt": "keine Prozessdaten"}[self.value]


# Schwellen für die Zustandserkennung (bei Anbindung von PM Quality Live an den echten Kurven nachjustieren)
DRUCK_LAEUFT_BAR = 20.0      # Spitzendruck im Beobachtungsfenster
TEMP_WARM_C = 200.0          # mittlere Zonentemperatur, ab der die Anlage als warm gilt
STEIGUNG_C_MIN = 0.6         # °C/min: schneller = heizt auf / kühlt ab
FENSTER_MIN = 15


def betrieb(v: Verlauf, jetzt: dt.datetime | None = None) -> Betrieb:
    """Betriebszustand aus den letzten FENSTER_MIN Minuten des Verlaufs."""
    if not v.zeiten:
        return Betrieb.UNBEKANNT
    ende = jetzt or v.zeiten[-1]
    ab = ende - dt.timedelta(minutes=FENSTER_MIN)
    idx = [i for i, t in enumerate(v.zeiten) if ab <= t <= ende]
    if len(idx) < 2:
        return Betrieb.UNBEKANNT

    def mittel_t(i: int) -> float | None:
        w = [v.werte[k][i] for k in TEMPERATUREN if v.werte[k][i] is not None]
        return sum(w) / len(w) if w else None

    t_a, t_e = mittel_t(idx[0]), mittel_t(idx[-1])
    drucke = [v.werte["druck"][i] for i in idx if v.werte["druck"][i] is not None]
    if t_a is None or t_e is None:
        return Betrieb.UNBEKANNT
    minuten = max((v.zeiten[idx[-1]] - v.zeiten[idx[0]]).total_seconds() / 60, 1e-6)
    steigung = (t_e - t_a) / minuten
    if drucke and max(drucke) >= DRUCK_LAEUFT_BAR:
        return Betrieb.LAEUFT
    if steigung >= STEIGUNG_C_MIN:
        return Betrieb.AUFHEIZEN
    if steigung <= -STEIGUNG_C_MIN:
        return Betrieb.ABKUEHLEN
    return Betrieb.BEREIT if t_e >= TEMP_WARM_C else Betrieb.STEHT


def aktuelle_werte(v: Verlauf, minuten: int = 10) -> dict[str, float | None]:
    """Anzeigewerte: Temperaturen zuletzt gemessen, Druck als Spitzenwert der letzten Minuten
    (der Momentanwert springt mit jedem Kolbenhub zwischen Nachfüllen und Pressen)."""
    out: dict[str, float | None] = {k: v.letzter(k) for k in KANAELE}
    if v.zeiten:
        ab = v.zeiten[-1] - dt.timedelta(minutes=minuten)
        w = [x for t, x in zip(v.zeiten, v.werte["druck"]) if t >= ab and x is not None]
        out["druck"] = max(w) if w else None
    return out


SCHWINGEND = ("druck", "zyklus", "hub")     # ändern sich mit jedem Hub: beim Verdichten Hüllkurve behalten


def verdichten(v: Verlauf, punkte: int) -> Verlauf:
    """Auf höchstens `punkte` Stützstellen reduzieren. Je Intervall zwei Stützstellen: Druck, Zykluszeit und Hub
    als Minimum und Maximum in zeitlicher Reihenfolge (Hüllkurve – jeder Hub bleibt sichtbar wie in PM-QUALITY,
    statt nur der Spitzen), Temperaturen als Mittelwert, Status als letzter Wert."""
    n = len(v)
    if n <= punkte or punkte < 4:
        return v
    out = Verlauf()
    eimer = punkte // 2
    for b in range(eimer):
        lo, hi = b * n // eimer, max((b + 1) * n // eimer, b * n // eimer + 1)
        out.zeiten += [v.zeiten[lo], v.zeiten[max(hi - 1, lo)]]
        for k in v.werte:
            ws = v.werte[k][lo:hi]
            w = [x for x in ws if x is not None]
            liste = out.werte.setdefault(k, [])
            if not w:
                liste += [None, None]
            elif k in SCHWINGEND:
                i_min = min(range(len(ws)), key=lambda i: ws[i] if ws[i] is not None else float("inf"))
                i_max = max(range(len(ws)), key=lambda i: ws[i] if ws[i] is not None else float("-inf"))
                liste += [ws[i_min], ws[i_max]] if i_min <= i_max else [ws[i_max], ws[i_min]]
            elif k == "status":
                liste += [w[-1], w[-1]]
            else:
                m = sum(w) / len(w)
                liste += [m, m]
    return out


class Prozessdatenquelle(Protocol):
    name: str

    def verlauf(self, maschinennr: str, von: dt.datetime, bis: dt.datetime, schritt_s: int = 60) -> Verlauf: ...


# ---------------------------------------------------------------------------------------------- Simulation
RAUM_C = 22.0


def _rauschen(seed: int, n: int) -> float:
    """Deterministisches Rauschen in [-1, 1]: gleiche Zeit -> gleicher Wert, auch nach Neuladen der Seite."""
    x = math.sin(n * 12.9898 + seed * 78.233) * 43758.5453
    return (x - math.floor(x)) * 2 - 1


def _abkuehlen(start: float, s: float, zone: int) -> float:
    """Heizung aus: exponentiell Richtung Raumtemperatur (Zeitkonstante gut 3 h)."""
    return RAUM_C + (start - RAUM_C) * math.exp(-s / (3.2 * 3600 + zone * 600))


def _heizen(start: float, ziel: float, s: float, zone: int) -> float:
    """Heizung an: linear mit ~2,8 °C/min, die letzten 20 °C weich in den Sollwert."""
    rate = (2.8 - 0.15 * zone) / 60          # °C/s
    d = ziel - start
    if d <= 20:
        return ziel - d * math.exp(-s / 600)
    t_lin = (d - 20) / rate
    return start + rate * s if s < t_lin else ziel - 20 * math.exp(-(s - t_lin) / 600)


@dataclass(frozen=True)
class _Phase:
    art: str               # "laeuft" | "aus" | "heizen" | "bereit"
    ab: dt.datetime


class Simulation:
    """Plausible RAM-Extrusion: vier Heizzonen nahe Sintertemperatur, Druck als Sägezahn je Kolbenhub.

    Szenario je Maschinennummer (Standard "laeuft"), verankert an der Startzeit der Simulation:
      laeuft     läuft; vor 1–3 Tagen ein Stillstand mit Abkühlen und Wiederaufheizen (für die Wochenansicht)
      aufheizen  kalt, seit 70 min Heizung an, erreicht die Sollwerte in gut 2 h und läuft dann
      abkuehlen  seit 40 min Heizung aus
      bereit     warm, seit 25 min kein Druck (z. B. wartet auf Material)
      steht      seit 30 h aus und kalt
      anlauf     nach Stillstand wieder aufgeheizt, läuft seit knapp einer Stunde
      unruhig    läuft, aber Spitzendruck und Temperaturen schwanken deutlich
    """
    name = "Simulation"

    def __init__(self, szenarien: dict[str, str] | None = None, start: dt.datetime | None = None):
        self.szenarien = dict(szenarien or {})
        self.start = start or dt.datetime.now()

    def _phasen(self, nr: str, seed: int) -> list[_Phase]:
        t0 = self.start
        h = dt.timedelta(hours=1)
        anfang = t0 - 30 * 24 * h
        sz = self.szenarien.get(nr, "laeuft")
        if sz == "aufheizen":
            return [_Phase("laeuft", anfang), _Phase("aus", t0 - 40 * h), _Phase("heizen", t0 - 70 * h / 60)]
        if sz == "abkuehlen":
            return [_Phase("laeuft", anfang), _Phase("aus", t0 - 40 * h / 60)]
        if sz == "bereit":
            return [_Phase("laeuft", anfang), _Phase("bereit", t0 - 25 * h / 60)]
        if sz == "steht":
            return [_Phase("laeuft", anfang), _Phase("aus", t0 - 30 * h)]
        if sz == "anlauf":
            return [_Phase("laeuft", anfang), _Phase("aus", t0 - 20 * h), _Phase("heizen", t0 - 7 * h / 2)]
        stopp = t0 - (26 + seed % 48) * h
        return [_Phase("laeuft", anfang), _Phase("aus", stopp), _Phase("heizen", stopp + 6 * h)]

    @staticmethod
    def _sollwerte(seed: int) -> tuple[float, float, float, float]:
        d = (seed % 11) - 5
        return (330.0 + d, 365.0 + d, 378.0 + d, 352.0 + d)

    def verlauf(self, maschinennr: str, von: dt.datetime, bis: dt.datetime, schritt_s: int = 60) -> Verlauf:
        seed = zlib.crc32(str(maschinennr).encode()) % 10007
        phasen = self._phasen(str(maschinennr), seed)
        soll = self._sollwerte(seed)
        hub_s = 420 + seed % 300                    # Kolbenhub 7–12 min
        p_max = 150.0 + seed % 110                  # Spitzendruck je Maschine
        self._unruhig = self.szenarien.get(str(maschinennr)) == "unruhig"
        v = Verlauf()
        t = von
        schritt = dt.timedelta(seconds=max(1, schritt_s))
        while t <= bis:
            v.zeiten.append(t)
            for k, w in zip(KANAELE, self._werte(t, phasen, soll, hub_s, p_max, seed)):
                v.werte[k].append(w)
            t += schritt
        return v

    def _werte(self, t: dt.datetime, phasen: list[_Phase], soll: tuple[float, ...], hub_s: int, p_max: float,
               seed: int) -> tuple[float, ...]:
        i = max((j for j, p in enumerate(phasen) if p.ab <= t), default=0)
        phase = phasen[i]
        s = (t - phase.ab).total_seconds()
        n = int(t.timestamp() // 30)
        temp_start = self._temp_am_phasenbeginn(phasen, i, soll)
        temps: list[float] = []
        for z, ziel in enumerate(soll):
            start = temp_start[z]
            if phase.art in ("laeuft", "bereit"):
                tz = ziel
            elif phase.art == "aus":
                tz = _abkuehlen(start, s, z)
            else:
                tz = _heizen(start, ziel, s, z)
            if self._unruhig and phase.art != "aus" and abs(tz - ziel) < 3:   # Regelschwingung der Heizzonen
                tz += 5.5 * math.sin(t.timestamp() / (25 * 60) * 2 * math.pi + z)
            temps.append(round(tz + 0.8 * _rauschen(seed + z, n), 1))
        druck = 0.0
        heiss = phase.art == "laeuft" or (phase.art == "heizen" and min(t_ - z_ for t_, z_ in zip(temps, soll)) > -5)
        if heiss and phase.art != "bereit":
            pos = (t.timestamp() + seed * 37) % hub_s / hub_s
            spitze = p_max
            if self._unruhig:       # jeder Hub anders: ungleichmäßige Pulverfüllung
                hub_nr = int((t.timestamp() + seed * 37) // hub_s)
                spitze = p_max * (1 + 0.28 * _rauschen(seed + 77, hub_nr))
            if pos < 0.88:          # Kolben presst: Druck steigt mit dem Verdichten des Pulvers
                druck = 35 + (spitze - 35) * (pos / 0.88) ** 1.6
            else:                   # Rückhub und Nachfüllen
                druck = 4.0
            druck += 3 * _rauschen(seed + 9, n)
        return (round(max(druck, 0.0), 1), *temps)

    def _temp_am_phasenbeginn(self, phasen: list[_Phase], i: int, soll: tuple[float, ...]) -> list[float]:
        """Temperatur, mit der eine Phase startet (Ende der vorherigen Phase) – ohne Sprünge in den Kurven."""
        if i == 0:
            return list(soll)
        vorher = phasen[i - 1]
        dauer = (phasen[i].ab - vorher.ab).total_seconds()
        start = self._temp_am_phasenbeginn(phasen, i - 1, soll)
        out = []
        for z, ziel in enumerate(soll):
            if vorher.art in ("laeuft", "bereit"):
                out.append(ziel)
            elif vorher.art == "aus":
                out.append(_abkuehlen(start[z], dauer, z))
            else:
                out.append(_heizen(start[z], ziel, dauer, z))
        return out


PM_QUALITY = ("pm_quality", "pmquality", "pm_quality_live", "pmql")


def quelle_aus_konfig(art: str, szenarien: dict[str, str] | None = None, einstellungen: dict | None = None,
                      basis: Any = None) -> Prozessdatenquelle | None:
    """[prozessdaten] quelle = "simulation" | "pm_quality" | "" (aus).

    pm_quality liest nur den lokalen Speicher; befüllt wird er vom Sammler (ramex web bzw. ramex prozessdaten)."""
    art = (art or "").strip().lower()
    if not art or art == "keine":
        return None
    if art == "simulation":
        return Simulation(szenarien)
    if art in PM_QUALITY:
        from pathlib import Path

        from .pmquality import PmEinstellungen, PmQualityQuelle
        return PmQualityQuelle(PmEinstellungen.aus_dict(einstellungen or {}, Path(basis or ".")))
    raise ValueError(f"[prozessdaten] quelle: unbekannt '{art}' (erlaubt: simulation, pm_quality, keine)")
