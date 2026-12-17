"""Materialprüfergebnisse eines Fertigungsauftrags im Überblick: alle Proben in zeitlicher Reihenfolge,
je Merkmal Trend (Mittelwert je Probe, Einzelwerte), Toleranz, Kennzahlen (Min, Ø, Max, Streuung, Cpk,
Anzahl außerhalb) und eine Trendrichtung.

Quelle: Messungen_Material / Messungen_Ring / Messungen_Rueck (Spalte AUFTRAG), Toleranzen wie auf der
Probenseite aus Stamm_Material (Material + Verfahren) bzw. Stamm_Teilenummer. Nur lesend.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from html import escape
from statistics import mean, pstdev
from typing import Any, Callable

import sqlalchemy as sa
from sqlalchemy.engine import Engine

from .messwerte import KOPF, SPALTEN, TITEL, Spalte, _grenzen, _ticks, _vorhandene, runden, zahl


@dataclass
class ProbePunkt:
    pid: str
    datum: Any
    werte: list[float]
    mittel: float
    aus: int                                   # Einzelwerte außerhalb (Toleranz oder Einzel-Minimum)


@dataclass
class Merkmal:
    spalte: Spalte
    punkte: list[ProbePunkt]
    kennzahlen: dict[str, Any] = field(default_factory=dict)
    bild: str = ""
    gross: str = ""


@dataclass
class AuftragBlock:
    tabelle: str
    titel: str
    merkmale: list[Merkmal]


def trend(sp: Spalte, mittelwerte: list[float]) -> dict[str, Any]:
    """Richtung über die Proben: Regressionsgerade der Probenmittel. Gemessen an der Toleranzbreite
    (ohne Toleranz am Mittelwert): ab 15 % Änderung über den Auftrag 'steigt'/'fällt'."""
    n = len(mittelwerte)
    if n < 3:
        return {"richtung": "", "text": "zu wenig Proben für einen Trend", "aenderung": None}
    xs = list(range(n))
    mx, my = mean(xs), mean(mittelwerte)
    nenner = sum((x - mx) ** 2 for x in xs)
    steigung = sum((x - mx) * (y - my) for x, y in zip(xs, mittelwerte)) / nenner
    aenderung = steigung * (n - 1)
    if sp.grenze_min is not None and sp.grenze_max is not None and sp.grenze_max > sp.grenze_min:
        bezug = sp.grenze_max - sp.grenze_min
    else:
        bezug = abs(my) or 1.0
    anteil = aenderung / bezug
    if abs(anteil) < 0.15:
        return {"richtung": "stabil", "text": "stabil", "aenderung": aenderung}
    richtung = "steigt" if aenderung > 0 else "faellt"
    # Richtung auf eine Grenze zu?
    kritisch = (richtung == "steigt" and sp.grenze_max is not None) or \
               (richtung == "faellt" and (sp.grenze_min is not None or sp.grenze_einzel is not None))
    return {"richtung": richtung, "kritisch": kritisch, "aenderung": aenderung,
            "text": ("steigt" if aenderung > 0 else "fällt") + f" um {runden(abs(aenderung))} {sp.einheit}".rstrip()}


def kennzahlen(sp: Spalte, punkte: list[ProbePunkt]) -> dict[str, Any]:
    alle = [w for p in punkte for w in p.werte]
    mw = mean(alle)
    s = pstdev(alle) if len(alle) > 1 else 0.0
    cpk = None
    if s > 0:
        kandidaten = []
        if sp.grenze_max is not None:
            kandidaten.append((sp.grenze_max - mw) / (3 * s))
        if sp.grenze_min is not None:
            kandidaten.append((mw - sp.grenze_min) / (3 * s))
        cpk = min(kandidaten) if kandidaten else None
    letzte = punkte[-1].mittel
    return {"proben": len(punkte), "werte": len(alle), "min": min(alle), "max": max(alle), "mittel": mw,
            "streuung": s, "cpk": cpk, "aus": sum(p.aus for p in punkte),
            "proben_aus": sum(1 for p in punkte if p.aus), "letzte": letzte,
            "trend": trend(sp, [p.mittel for p in punkte])}


def auftrag_varianten(nr: str) -> list[str]:
    """SAP-Auftragsnummern stehen mal mit, mal ohne führende Nullen (12-stellig) in den Tabellen."""
    nr = (nr or "").strip()
    kurz = nr.lstrip("0") or nr
    return list(dict.fromkeys([nr, kurz] + ([kurz.zfill(12)] if kurz.isdigit() and len(kurz) < 12 else [])))


def auftrag_labor(engine: Engine, nr: str, *, material_spec: Callable[[str, str], dict[str, Any] | None],
                  teil_spec: Callable[[str], dict[str, Any] | None], verfahren: str = "RAM-Ex") -> dict[str, Any]:
    """Alle Laborwerte eines Auftrags. Gibt Kopf (Proben, Teile, Materialien, Zeitraum) und Blöcke zurück."""
    nr = (nr or "").strip()
    bloecke: list[AuftragBlock] = []
    proben: dict[str, dict[str, Any]] = {}
    for tabelle, defs in SPALTEN.items():
        da = _vorhandene(engine, tabelle)
        if not {"PROBEID", "AUFTRAG"} <= da:
            continue
        defs = [d for d in defs if d[0] in da]
        kopf = [k for k in KOPF if k in da] + [k for k in ("VERFAHREN",) if k in da]
        t = sa.table(tabelle, *[sa.column(k) for k in kopf + [d[0] for d in defs]])
        q = sa.select(*t.c).where(t.c.AUFTRAG.in_(auftrag_varianten(nr)))
        if "ID" in da:
            q = q.order_by(t.c.ID)
        with engine.connect() as c:
            rows = [dict(r) for r in c.execute(q).mappings()]
        if not rows:
            continue
        je: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            je.setdefault(str(r["PROBEID"]), []).append(r)
            p = proben.setdefault(str(r["PROBEID"]), {"PROBEID": r["PROBEID"], "DATUM": None, "TEILENUMMER": "",
                                                       "MATERIAL": "", "CHARGE": "", "MASCHINE": "", "GESPERRT": 0,
                                                       "ANZAHL": 0})
            if r.get("DATUM") and (p["DATUM"] is None or r["DATUM"] < p["DATUM"]):
                p["DATUM"] = r["DATUM"]
            for k in ("TEILENUMMER", "MATERIAL", "CHARGE", "MASCHINE"):
                p[k] = p[k] or (r.get(k) or "")
            if tabelle == "Messungen_Material":
                p["ANZAHL"] += 1
                p["GESPERRT"] += str(r.get("STATUS") or "").lower() == "gesperrt"
        # zeitliche Reihenfolge der Proben (erstes Prüfdatum, sonst Reihenfolge der Einträge)
        reihenfolge = sorted(je, key=lambda pid: (min((r["DATUM"] for r in je[pid] if r.get("DATUM")),
                                                      default=None) is None,
                                                  min((r["DATUM"] for r in je[pid] if r.get("DATUM")), default=0),
                                                  rows.index(je[pid][0])))
        erste = rows[-1]
        if tabelle == "Messungen_Material":
            spec = material_spec(str(erste.get("MATERIAL") or ""), str(erste.get("VERFAHREN") or verfahren))
        else:
            spec = teil_spec(str(erste.get("TEILENUMMER") or ""))
        merkmale = []
        for key, name, einheit, praefix in defs:
            sp = Spalte(key, name, einheit, *_grenzen(spec, praefix))
            punkte = []
            for pid in reihenfolge:
                werte = [w for w in (zahl(r.get(key)) for r in je[pid]) if w is not None]
                if werte:
                    datum = min((r["DATUM"] for r in je[pid] if r.get("DATUM")), default=None)
                    punkte.append(ProbePunkt(pid, datum, werte, mean(werte),
                                             sum(1 for w in werte if sp.ausserhalb(w) or sp.unter_einzel(w))))
            if not punkte:
                continue
            m = Merkmal(sp, punkte, kennzahlen(sp, punkte))
            m.bild, m.gross = trend_bild(m), trend_bild(m, gross=True)
            merkmale.append(m)
        if merkmale:
            bloecke.append(AuftragBlock(tabelle, TITEL[tabelle], merkmale))
    liste = sorted(proben.values(), key=lambda p: (p["DATUM"] is None, p["DATUM"] or 0, p["PROBEID"]))
    datum = [p["DATUM"] for p in liste if p["DATUM"]]
    return {"nr": nr, "bloecke": bloecke, "proben": liste,
            "teile": sorted({p["TEILENUMMER"] for p in liste if p["TEILENUMMER"]}),
            "materialien": sorted({p["MATERIAL"] for p in liste if p["MATERIAL"]}),
            "maschinen": sorted({str(p["MASCHINE"]) for p in liste if p["MASCHINE"]}),
            "von": min(datum) if datum else None, "bis": max(datum) if datum else None,
            "gesperrt": sum(1 for p in liste if p["GESPERRT"])}


def trend_bild(m: Merkmal, gross: bool = False) -> str:
    """Verlauf über die Proben: Einzelwerte blass, Mittelwert je Probe als Linie mit Punkten, Toleranzband,
    Einzel-Minimum, Regressionsgerade (Trend). gross: Werteachse, Werte an den Punkten, Proben-IDs."""
    sp, punkte = m.spalte, m.punkte
    if gross:
        B, H, L, R, O, U = 960, 480, 72, 150, 28, 72
    else:
        B, H, L, R, O, U = 280, 150, 44, 12, 12, 20
    pb, ph = B - L - R, H - O - U
    alle = [w for p in punkte for w in p.werte] + \
        [g for g in (sp.grenze_min, sp.grenze_max, sp.grenze_einzel) if g is not None]
    lo, hi = min(alle), max(alle)
    if hi - lo < 1e-9:
        lo, hi = lo - abs(lo or 1) * 0.05, hi + abs(hi or 1) * 0.05
    rand = (hi - lo) * 0.1
    lo, hi = lo - rand, hi + rand
    n = len(punkte)

    def x(i: float) -> float:
        return L + (i + 0.5) / n * pb

    def y(w: float) -> float:
        return O + ph - (w - lo) / (hi - lo) * ph

    titel = f"{sp.name} ({sp.einheit}) über {n} Proben"
    o = [f'<svg class="mw-bild{" gross" if gross else ""}" viewBox="0 0 {B} {H}" role="img" '
         f'aria-label="{escape(titel)}"><title>{escape(titel)}</title>']
    if gross:
        for t in _ticks(lo, hi):
            o.append(f'<line class="raster" x1="{L}" x2="{L + pb}" y1="{y(t):.1f}" y2="{y(t):.1f}"/>'
                     f'<text class="achse" x="{L - 10}" y="{y(t) + 5:.1f}" text-anchor="end">{runden(t)}</text>')
        o.append(f'<text class="achse einheit" x="{L - 10}" y="{O - 10}" text-anchor="end">{escape(sp.einheit)}</text>')
    rechts: list[tuple[float, str, str]] = []
    if sp.grenze_min is not None or sp.grenze_max is not None:
        a = y(min(sp.grenze_max if sp.grenze_max is not None else hi, hi))
        b = y(max(sp.grenze_min if sp.grenze_min is not None else lo, lo))
        o.append(f'<rect class="mw-soll" x="{L}" y="{a:.1f}" width="{pb}" height="{max(b - a, 0):.1f}"/>')
        for g, name in ((sp.grenze_max, "Max"), (sp.grenze_min, "Min")):
            if g is not None:
                o.append(f'<line class="mw-grenze" x1="{L}" x2="{L + pb}" y1="{y(g):.1f}" y2="{y(g):.1f}"/>')
                if gross:
                    rechts.append((y(g), f"{name} {runden(g)}", "mw-grenze-text"))
                else:
                    o.append(f'<text class="achse" x="{L - 6}" y="{y(g) + 4:.1f}" text-anchor="end">{runden(g)}</text>')
    if sp.grenze_einzel is not None:
        ye = y(sp.grenze_einzel)
        o.append(f'<line class="mw-einzel" x1="{L}" x2="{L + pb}" y1="{ye:.1f}" y2="{ye:.1f}"/>')
        if gross:
            rechts.append((ye, f"Einzel ≥ {runden(sp.grenze_einzel)}", "mw-einzel-text"))
    if not gross and sp.grenze_min is None and sp.grenze_max is None:
        da = [w for p in punkte for w in p.werte]
        for w in (min(da), max(da)):
            o.append(f'<text class="achse" x="{L - 6}" y="{y(w) + 4:.1f}" text-anchor="end">{runden(w)}</text>')
    o.append(f'<line class="raster basis" x1="{L}" x2="{L + pb}" y1="{O + ph}" y2="{O + ph}"/>')
    # Trendgerade (Regression der Probenmittel)
    tr = m.kennzahlen.get("trend") or {}
    if n >= 3 and tr.get("aenderung") is not None:
        mys = [p.mittel for p in punkte]
        my, mx = mean(mys), (n - 1) / 2
        st = tr["aenderung"] / (n - 1)
        o.append(f'<line class="mw-trend{" kritisch" if tr.get("kritisch") else ""}" x1="{x(0):.1f}" '
                 f'y1="{y(my - st * mx):.1f}" x2="{x(n - 1):.1f}" y2="{y(my + st * mx):.1f}">'
                 f'<title>Trend: {escape(tr.get("text", ""))}</title></line>')
    # Einzelwerte blass
    for i, p in enumerate(punkte):
        for w in p.werte:
            aus = sp.ausserhalb(w) or sp.unter_einzel(w)
            o.append(f'<circle class="mw-einzelwert{" aus" if aus else ""}" cx="{x(i):.1f}" cy="{y(w):.1f}" '
                     f'r="{3 if gross else 2}"/>')
    # Mittelwert je Probe
    o.append('<path class="mw-linie mittel" d="' + "".join(
        f'{"M" if i == 0 else "L"}{x(i):.1f},{y(p.mittel):.1f}' for i, p in enumerate(punkte)) + '"/>')
    beschriften = gross and n <= 30
    for i, p in enumerate(punkte):
        aus = sp.ausserhalb(p.mittel) or p.aus
        from .hallenplan import _datum
        d = p.datum if hasattr(p.datum, "strftime") else _datum(p.datum)
        datum = d.strftime("%d.%m. %H:%M") if d else ""
        o.append(f'<circle class="mw-punkt{" aus" if aus else ""}" cx="{x(i):.1f}" cy="{y(p.mittel):.1f}" '
                 f'r="{6 if gross else 4}"><title>{escape(p.pid)} {datum}: Ø {runden(p.mittel)} {escape(sp.einheit)}'
                 f' ({len(p.werte)} Werte{", " + str(p.aus) + " außerhalb" if p.aus else ""})</title></circle>')
        if beschriften:
            o.append(f'<text class="wert{" aus" if aus else ""}" x="{x(i):.1f}" y="{y(p.mittel) - 12:.1f}" '
                     f'text-anchor="middle">{runden(p.mittel)}</text>')
            schritt = max(1, math.ceil(n / 12))
            if i % schritt == 0 or i == n - 1:
                o.append(f'<text class="achse klein" x="{x(i):.1f}" y="{O + ph + 22}" text-anchor="middle">'
                         f'{escape(p.pid)}</text>')
                if datum:
                    o.append(f'<text class="achse klein" x="{x(i):.1f}" y="{O + ph + 38}" text-anchor="middle">'
                             f'{datum}</text>')
    if gross:
        rechts.sort()
        lagen: list[float] = []
        for yy, _, _ in rechts:
            lagen.append(max(yy, lagen[-1] + 18) if lagen else yy)
        for (yy, text, kl), ly in zip(rechts, lagen):
            o.append(f'<text class="achse {kl}" x="{L + pb + 12}" y="{ly + 5:.1f}">{escape(text)}</text>')
        o.append(f'<text class="achse" x="{L + pb / 2:.1f}" y="{H - 4}" text-anchor="middle">'
                 f'Proben in zeitlicher Reihenfolge</text>')
    else:
        o.append(f'<text class="achse" x="{L}" y="{H - 4}">erste</text>'
                 f'<text class="achse" x="{L + pb}" y="{H - 4}" text-anchor="end">letzte Probe</text>')
    o.append("</svg>")
    return "".join(o)
