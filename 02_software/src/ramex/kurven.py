"""Prozesskurven als SVG (serverseitig, ohne JavaScript-Bibliothek – läuft auch im abgeschotteten Werksnetz).

Zwei übereinanderliegende Felder mit gemeinsamer Zeitachse statt einer Doppelachse:
oben Druck (bar), unten die vier Temperaturzonen (°C). Senkrechte Marker zeigen Messungen, Proben und
die nächste fällige Messung; rechts von "jetzt" liegt die Zukunft (grau hinterlegt).
"""
from __future__ import annotations

import datetime as dt
import math
from dataclasses import dataclass
from html import escape
from typing import Any

from .prozessdaten import KANAL_INFO, TEMPERATUREN, Verlauf  # noqa: F401

WOCHENTAG = ("Mo", "Di", "Mi", "Do", "Fr", "Sa", "So")


@dataclass(frozen=True)
class Marker:
    zeit: dt.datetime
    art: str          # "messung_io" | "messung_nio" | "probe" | "faellig"
    text: str
    ref: str = ""     # Messung: Auftrag, Probe: Proben-ID – für die Details beim Anklicken


@dataclass(frozen=True)
class _Mass:
    breite: int
    links: int
    rechts: int
    oben: int
    h_druck: int
    abstand: int
    h_temp: int
    unten: int
    schrift: int

    @property
    def hoehe(self) -> int:
        return self.oben + self.h_druck + self.abstand + self.h_temp + self.unten


GROSS = _Mass(breite=1000, links=52, rechts=76, oben=64, h_druck=150, abstand=34, h_temp=240, unten=44, schrift=12)
KLEIN = _Mass(breite=320, links=2, rechts=2, oben=4, h_druck=34, abstand=6, h_temp=52, unten=2, schrift=12)


def _nice_oben(wert: float, schritt: float) -> float:
    return max(schritt, math.ceil(wert / schritt) * schritt)


def _temp_bereich(v: Verlauf) -> tuple[float, float]:
    w = [x for k in TEMPERATUREN for x in v.werte[k] if x is not None]
    if not w:
        return 0.0, 400.0
    lo, hi = min(w), max(w)
    lo = max(0.0, math.floor((lo - 10) / 50) * 50)
    hi = _nice_oben(hi + 10, 50)
    if hi - lo < 100:
        lo = max(0.0, hi - 100)
    return lo, hi


def _pfad(xs: list[float], ys: list[float | None]) -> str:
    teile, neu = [], True
    for x, y in zip(xs, ys):
        if y is None:
            neu = True
            continue
        teile.append(f"{'M' if neu else 'L'}{x:.1f},{y:.1f}")
        neu = False
    return "".join(teile)


def _zeit_ticks(von: dt.datetime, bis: dt.datetime) -> tuple[list[dt.datetime], str]:
    stunden = (bis - von).total_seconds() / 3600
    if stunden > 72:
        t = von.replace(hour=0, minute=0, second=0, microsecond=0) + dt.timedelta(days=1)
        ticks = []
        while t <= bis:
            ticks.append(t)
            t += dt.timedelta(days=1)
        return ticks, "tag"
    schritt = next(s for s in (0.5, 1, 2, 3, 4, 6, 12) if stunden / s <= 9)
    t = von.replace(minute=0, second=0, microsecond=0)
    ticks = []
    while t <= bis:
        if t >= von and (t.hour * 60 + t.minute) % int(schritt * 60) == 0:
            ticks.append(t)
        t += dt.timedelta(minutes=30)
    return ticks, "uhr"


def diagramm(v: Verlauf, von: dt.datetime, bis: dt.datetime, jetzt: dt.datetime,
             marker: list[Marker] | None = None, *, kompakt: bool = False, titel: str = "",
             band: list[dict[str, Any]] | None = None, kombi: bool = False) -> str:
    """band: Betriebsabschnitte (betrieb.anteile) als farbige Leiste über dem Druckfeld.
    kombi: ein gemeinsames Feld für alle Signale – der Server zeichnet nur Rahmen, Zeitachse, Betrieb und Marker;
    Linien und Werteachse zeichnet der Browser (Signale ein-/ausblendbar, siehe extruder.html)."""
    m = KLEIN if kompakt else GROSS
    pb = m.breite - m.links - m.rechts
    spanne = max((bis - von).total_seconds(), 1.0)

    def x(t: dt.datetime) -> float:
        return m.links + (t - von).total_seconds() / spanne * pb

    def ms(t: dt.datetime) -> int:
        return int(t.timestamp() * 1000)

    # kombi: Positionen als data-t (ms), damit der Browser sie beim Verschieben des Ausschnitts neu setzt
    def dt_attr(t: dt.datetime, x0: float | None = None) -> str:
        if not kombi:
            return ""
        return f' data-t="{ms(t)}"' + (f' data-x0="{x0:.1f}"' if x0 is not None else "")

    y0_d = m.oben
    y0_t = m.oben + m.h_druck + m.abstand
    d_max = _nice_oben(max([w for w in v.werte["druck"] if w is not None] or [0]) * 1.05, 50)
    t_lo, t_hi = _temp_bereich(v)

    def yd(w: float) -> float:
        return y0_d + m.h_druck - w / d_max * m.h_druck

    def yt(w: float) -> float:
        return y0_t + m.h_temp - (w - t_lo) / (t_hi - t_lo) * m.h_temp

    xs = [x(t) for t in v.zeiten]
    # klein: füllt die Kachel in beliebigem Seitenverhältnis (keine Schrift im Bild, Striche skalieren nicht mit)
    dehnen = 'preserveAspectRatio="none" ' if kompakt else ""
    o: list[str] = [f'<svg class="kurve{" klein" if kompakt else ""}" viewBox="0 0 {m.breite} {m.hoehe}" {dehnen}'
                    f'role="img" aria-label="{escape(titel or "Prozessverlauf")}" '
                    f'data-von="{int(von.timestamp() * 1000)}" data-bis="{int(bis.timestamp() * 1000)}" '
                    f'data-links="{m.links}" data-plotbreite="{pb}" data-breite="{m.breite}" '
                    f'data-oben="{y0_d}" data-unten="{y0_t + m.h_temp}">']
    if titel:
        o.append(f"<title>{escape(titel)}</title>")

    # Zukunft hinterlegen, "jetzt"-Linie
    xj = min(max(x(jetzt), m.links), m.links + pb)
    if xj < m.links + pb:
        o.append(f'<rect class="zukunft"{dt_attr(jetzt)} x="{xj:.1f}" y="{y0_d}" width="{m.links + pb - xj:.1f}" '
                 f'height="{y0_t + m.h_temp - y0_d}"/>')

    # Raster und Achsen
    for wert in (() if kombi else (0, d_max / 2, d_max)):
        y = yd(wert)
        o.append(f'<line class="raster{" basis" if wert == 0 else ""}" x1="{m.links}" x2="{m.links + pb}" '
                 f'y1="{y:.1f}" y2="{y:.1f}"/>')
        if not kompakt:
            o.append(f'<text class="achse" x="{m.links - 8}" y="{y + 4:.1f}" text-anchor="end">{wert:.0f}</text>')
    t_schritt = 50 if t_hi - t_lo <= 200 else 100
    wert = t_lo
    while wert <= t_hi + 0.1 and not kombi:
        y = yt(wert)
        o.append(f'<line class="raster{" basis" if wert == t_lo else ""}" x1="{m.links}" x2="{m.links + pb}" '
                 f'y1="{y:.1f}" y2="{y:.1f}"/>')
        if not kompakt:
            o.append(f'<text class="achse" x="{m.links - 8}" y="{y + 4:.1f}" text-anchor="end">{wert:.0f}</text>')
        wert += t_schritt
    if band and not kompakt:
        o.append(f'<text class="achse" x="{m.links - 8}" y="31" text-anchor="end">Betrieb</text>')
        for b in band:
            a = b["abschnitt"]
            text = f"{a.betrieb.text} {a.von:%d.%m. %H:%M}–{a.bis:%H:%M}" + (f" · {a.grund}" if a.grund else "")
            zeit = (f' data-t="{ms(max(a.von, von))}" data-t2="{ms(min(a.bis, bis))}"' if kombi else "")
            o.append(f'<rect class="band b-{a.betrieb.value}{" ohne-grund" if a.stillstand and not a.grund else ""}"{zeit} '
                     f'x="{m.links + b["links"] / 100 * pb:.1f}" y="22" width="{max(b["breite"] / 100 * pb, 1):.1f}" '
                     f'height="12" rx="2"><title>{escape(text)}</title></rect>')
    if not kompakt:
        if not kombi:
            o.append(f'<text class="feldtitel" x="{m.links}" y="14">Druck (bar)</text>')
            o.append(f'<text class="feldtitel" x="{m.links}" y="{y0_t - 12}">Temperatur (°C)</text>')
        ticks, art = _zeit_ticks(von, bis) if not kombi else ([], "")
        if kombi:      # Zeitachse zeichnet der Browser passend zum gewählten Ausschnitt
            o.append(f'<g class="x-achse" data-y="{y0_t + m.h_temp}"></g>')
        for t in ticks:
            xt = x(t)
            text = f"{WOCHENTAG[t.weekday()]} {t:%d.%m.}" if art == "tag" else f"{t:%H:%M}"
            o.append(f'<line class="tick" x1="{xt:.1f}" x2="{xt:.1f}" y1="{y0_t + m.h_temp}" '
                     f'y2="{y0_t + m.h_temp + 4}"/>')
            o.append(f'<text class="achse" x="{xt:.1f}" y="{y0_t + m.h_temp + 20}" text-anchor="middle">{text}</text>')

    # Marker (unter den Kurven, damit die Linien lesbar bleiben)
    for mk in sorted(marker or [], key=lambda k: k.zeit):
        if mk.zeit > bis and mk.art == "faellig" and not kompakt:
            # fällige Messung liegt hinter dem Fenster: Hinweis am rechten Rand
            o.append(f'<text class="achse faellig-text" x="{m.links + pb}" y="{y0_d - 16}" text-anchor="end">'
                     f'nächste Messung {mk.zeit:%d.%m. %H:%M} →</text>')
            continue
        if mk.art != "faellig" and not (von <= mk.zeit <= bis) or mk.zeit > bis:
            continue
        xm = x(max(mk.zeit, von))     # überfällig vor Fensterbeginn: am linken Rand
        klick = kombi and mk.art != "faellig"
        o.append(f'<g class="marker {mk.art}{" klickbar" if klick else ""}"{dt_attr(max(mk.zeit, von), xm)}'
                 + (f' data-art="{mk.art}" data-ref="{escape(mk.ref)}" data-zeit="{ms(mk.zeit)}" tabindex="0" '
                    f'role="button" aria-label="{escape(mk.text)} – Details"' if klick else "")
                 + f'><title>{escape(mk.text)}{" – anklicken für Details" if klick else ""}</title>'
                 f'<line x1="{xm:.1f}" x2="{xm:.1f}" y1="{y0_d}" y2="{y0_t + m.h_temp}"/>'
                 + (f'<line class="treffer" x1="{xm:.1f}" x2="{xm:.1f}" y1="{y0_d - 10}" y2="{y0_t + m.h_temp}"/>'
                    if klick else ""))
        if not kompakt:
            if mk.art == "probe":
                o.append(f'<rect x="{xm - 5:.1f}" y="{y0_d - 5}" width="10" height="10" rx="2"/>')
            elif mk.art == "faellig":
                o.append(f'<path d="M{xm:.1f},{y0_d - 7} l7,7 l-7,7 l-7,-7z"/>')
                anker = "end" if xm > m.links + pb * 0.75 else "start"
                versatz = -10 if anker == "end" else 10
                text = "Messung fällig" if mk.zeit <= jetzt else f"Messung fällig {mk.zeit:%H:%M}"
                o.append(f'<text class="achse faellig-text" x="{xm + versatz:.1f}" y="{y0_d - 16}" '
                         f'text-anchor="{anker}">{text}</text>')
            else:
                o.append(f'<circle cx="{xm:.1f}" cy="{y0_d}" r="6"/>')
        o.append("</g>")
    if xj < m.links + pb:
        o.append(f'<g class="jetzt-g"{dt_attr(jetzt, xj)}>')
        o.append(f'<line class="jetzt" x1="{xj:.1f}" x2="{xj:.1f}" y1="{y0_d}" y2="{y0_t + m.h_temp}"/>')
        if not kompakt:
            o.append(f'<text class="achse jetzt-text" x="{xj + 6:.1f}" y="{y0_t + m.h_temp - 8}">jetzt</text>')
        o.append("</g>")

    if kombi:
        o.append(f'<clipPath id="kurve-feld"><rect x="{m.links}" y="0" width="{pb}" height="{m.hoehe}"/></clipPath>')
        o.append('<g class="y-achse"></g><g class="linien" clip-path="url(#kurve-feld)"></g><g class="direkt-texte"></g>')
        o.append(f'<line class="fadenkreuz" x1="0" x2="0" y1="{y0_d}" y2="{y0_t + m.h_temp}" visibility="hidden"/>')
        o.append("</svg>")
        return "".join(o)

    # Kurven
    o.append(f'<path class="linie druck" d="{_pfad(xs, [None if w is None else yd(w) for w in v.werte["druck"]])}"/>')
    enden: list[tuple[float, str]] = []
    for k in TEMPERATUREN:
        ys = [None if w is None else yt(w) for w in v.werte[k]]
        o.append(f'<path class="linie {k}" d="{_pfad(xs, ys)}"/>')
        letzte = next((y for y in reversed(ys) if y is not None), None)
        if letzte is not None:
            enden.append((letzte, k))
    if not kompakt and enden:
        # Direktbeschriftung am Ende der Linien, gegen Überlappen auseinandergeschoben
        enden.sort()
        lagen: list[float] = []
        for y, _ in enden:
            lagen.append(max(y, lagen[-1] + 15) if lagen else y)
        x_ende = max(xs[i] for k in TEMPERATUREN for i, w in enumerate(v.werte[k]) if w is not None)
        for (y, k), ly in zip(enden, lagen):
            o.append(f'<text class="direkt" x="{x_ende + 8:.1f}" y="{ly + 4:.1f}">{KANAL_INFO[k].name}</text>')
    if not kompakt:
        o.append(f'<line class="fadenkreuz" x1="0" x2="0" y1="{y0_d}" y2="{y0_t + m.h_temp}" visibility="hidden"/>')
    o.append("</svg>")
    return "".join(o)


def nebenkurve(v: Verlauf, kanal: str, von: dt.datetime, bis: dt.datetime, jetzt: dt.datetime) -> str:
    """Eigenes kleines Diagramm für einen Zusatzkanal (Zykluszeit, Hub, Status) – gleiche Zeitachse wie oben."""
    from .prozessdaten import ZUSATZ_INFO
    m = GROSS
    info = ZUSATZ_INFO[kanal]
    h, oben, unten = 90, 24, 24
    pb = m.breite - m.links - m.rechts
    spanne = max((bis - von).total_seconds(), 1.0)
    werte = v.werte.get(kanal) or []
    da = [w for w in werte if w is not None]
    lo, hi = (min(da), max(da)) if da else (0.0, 1.0)
    if hi - lo < 1e-9:
        lo, hi = lo - 1, hi + 1
    rand = (hi - lo) * 0.08
    lo, hi = lo - rand, hi + rand

    def x(t: dt.datetime) -> float:
        return m.links + (t - von).total_seconds() / spanne * pb

    def y(w: float) -> float:
        return oben + h - (w - lo) / (hi - lo) * h

    einheit = f" ({info.einheit})" if info.einheit else ""
    o = [f'<svg class="kurve neben" viewBox="0 0 {m.breite} {oben + h + unten}" role="img" '
         f'aria-label="{escape(info.name)}"><title>{escape(info.name)}</title>',
         f'<text class="feldtitel" x="{m.links}" y="14">{escape(info.name + einheit)}</text>']
    for wert in (lo + rand, hi - rand):
        yy = y(wert)
        o.append(f'<line class="raster" x1="{m.links}" x2="{m.links + pb}" y1="{yy:.1f}" y2="{yy:.1f}"/>')
        o.append(f'<text class="achse" x="{m.links - 8}" y="{yy + 4:.1f}" text-anchor="end">{wert:.4g}</text>')
    xj = min(max(x(jetzt), m.links), m.links + pb)
    if xj < m.links + pb:
        o.append(f'<line class="jetzt" x1="{xj:.1f}" x2="{xj:.1f}" y1="{oben}" y2="{oben + h}"/>')
    xs = [x(t) for t in v.zeiten]
    stufe = kanal == "status"          # Status springt: als Treppe zeichnen
    if stufe:
        teile, vorher = [], None
        for xx, w in zip(xs, werte):
            if w is None:
                vorher = None
                continue
            teile.append(f"{'M' if vorher is None else 'H'}{xx:.1f}" + ("," + f"{y(w):.1f}" if vorher is None else "")
                         + ("" if vorher is None or vorher == w else f"V{y(w):.1f}"))
            vorher = w
        d = "".join(teile)
    else:
        d = _pfad(xs, [None if w is None else y(w) for w in werte])
    o.append(f'<path class="linie {kanal}" d="{d}"/>')
    if not da:
        o.append(f'<text class="achse" x="{m.links + pb / 2:.1f}" y="{oben + h / 2:.1f}" text-anchor="middle">'
                 f'keine Werte</text>')
    o.append("</svg>")
    return "".join(o)


def mini(spitzen: list[tuple[dt.datetime, float | None]], band: list[dict[str, Any]], von: dt.datetime,
         bis: dt.datetime, jetzt: dt.datetime, faellig: dt.datetime | None = None) -> str:
    """Kachelbild im Hallenplan: Spitzendruck (je 10 min), darunter der Betriebszustand als schmales Band.
    Füllt die Kachel in jedem Seitenverhältnis (keine Schrift im Bild)."""
    b, h, h_druck, y_band = 300, 60, 50, 56
    spanne = max((bis - von).total_seconds(), 1.0)

    def x(t: dt.datetime) -> float:
        return (t - von).total_seconds() / spanne * b

    p_max = _nice_oben(max([p for _, p in spitzen if p is not None] or [0]) * 1.1, 50)
    o = [f'<svg class="mini" viewBox="0 0 {b} {h}" preserveAspectRatio="none" aria-hidden="true">']
    xj = min(max(x(jetzt), 0), b)
    if xj < b:
        o.append(f'<rect class="zukunft" x="{xj:.1f}" y="0" width="{b - xj:.1f}" height="{h}"/>')
    o.append(f'<line class="raster basis" x1="0" x2="{b}" y1="{h_druck}" y2="{h_druck}"/>')
    pfad = _pfad([x(t) for t, _ in spitzen], [None if p is None else h_druck - 2 - p / p_max * (h_druck - 4)
                                               for _, p in spitzen])
    if pfad:
        o.append(f'<path class="linie druck" d="{pfad}"/>')
    for a in band:
        ab = a["abschnitt"]
        o.append(f'<rect class="band b-{ab.betrieb.value}" x="{a["links"] / 100 * b:.2f}" y="{y_band}" '
                 f'width="{max(a["breite"] / 100 * b, .8):.2f}" height="{h - y_band}"/>')
    o.append("</svg>")   # fällige Messung steht als Text in der Kachel, nicht im Bild
    return "".join(o)


def zeitstrahl(band: list[dict[str, Any]], von: dt.datetime, bis: dt.datetime) -> str:
    """Kachel im Hallenplan: Betriebszustand der letzten Stunden als breiter Strahl (wie ein OEE-Board),
    feine Striche je volle Stunde. Keine Schrift im Bild."""
    b, h = 300, 20
    spanne = max((bis - von).total_seconds(), 1.0)
    o = [f'<svg class="strahl" viewBox="0 0 {b} {h}" preserveAspectRatio="none" aria-hidden="true">',
         f'<rect class="band b-unbekannt" x="0" y="0" width="{b}" height="{h}"/>']
    for a in band:
        ab = a["abschnitt"]
        o.append(f'<rect class="band b-{ab.betrieb.value}" x="{a["links"] / 100 * b:.2f}" y="0" '
                 f'width="{max(a["breite"] / 100 * b, .8):.2f}" height="{h}"/>')
    t = von.replace(minute=0, second=0, microsecond=0) + dt.timedelta(hours=1)
    while t < bis:
        x = (t - von).total_seconds() / spanne * b
        o.append(f'<line class="stunde" x1="{x:.1f}" x2="{x:.1f}" y1="0" y2="{h}"/>')
        t += dt.timedelta(hours=1)
    o.append("</svg>")
    return "".join(o)


def laufanteil(band: list[dict[str, Any]]) -> float | None:
    """Anteil 'läuft' am Fenster in Prozent (Verfügbarkeit im Sinne der OEE, ohne geplante Stillstände)."""
    gesamt = sum(a["breite"] for a in band if a["abschnitt"].betrieb.value != "unbekannt")
    if gesamt < 1:
        return None
    return sum(a["breite"] for a in band if a["abschnitt"].betrieb.value == "laeuft") / gesamt * 100


def tooltip_daten(v: Verlauf) -> dict[str, Any]:
    """Stützstellen für Fadenkreuz und Tooltip im Browser."""
    return {"t": [int(t.timestamp() * 1000) for t in v.zeiten],
            **{k: v.werte[k] for k in ("druck", *TEMPERATUREN, "zyklus", "hub", "status") if k in v.werte}}
