"""Messwerte aus der Materialdatenbank anzeigen (nur lesen).

- je Probe: alle Prüfkörper aus Messungen_Material / Messungen_Ring / Messungen_Rueck mit Mittelwert und Grenzen
- Verlauf: letzte Proben (je Proben-ID die Mittelwerte), gefiltert nach Teilenummer, Material, Maschine, Auftrag

Die Werte stehen im alten System teils als Text ("31,488"); gerechnet wird mit dem Dezimaltrennzeichen.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

# Anzeige: (Spalte in Messungen_*, Kurzname, Einheit, Spalte in Stamm_* für MIN/MAX oder None)
SPALTEN: dict[str, list[tuple[str, str, str, str | None]]] = {
    "Messungen_Material": [
        ("DICHTE", "Dichte", "g/cm³", "DICHTE"),
        ("HSHORE", "Shore", "Shore A", "SHORE"),
        ("HKUGELDRUCK", "Kugeldruck", "N/mm²", "KUGELDRUCK"),
        ("ZUGFESTIGKEIT_LAENGS", "Zugfest. längs", "MPa", "ZUGFESTIGKEIT_LAENGS"),
        ("BRUCHSPANNUNG_LAENGS", "Bruchsp. längs", "MPa", None),
        ("BRUCHDEHNUNG_LAENGS", "Bruchdehn. längs", "%", "BRUCHDEHNUNG_LAENGS"),
        ("DEHNUNG_BEI_ZUGFESTIGKEIT_LAENGS", "Dehn. bei Fmax längs", "%", None),
        ("ZUGFESTIGKEIT_QUER", "Zugfest. quer", "MPa", "ZUGFESTIGKEIT_QUER"),
        ("BRUCHSPANNUNG_QUER", "Bruchsp. quer", "MPa", None),
        ("BRUCHDEHNUNG_QUER", "Bruchdehn. quer", "%", "BRUCHDEHNUNG_QUER"),
        ("DEHNUNG_BEI_ZUGFESTIGKEIT_QUER", "Dehn. bei Fmax quer", "%", None),
        ("EMODUL", "E-Modul", "MPa", "EMODUL"),
        ("STRECKSPANNUNG", "Streckspannung", "MPa", "STRECKSPANNUNG"),
        ("STRECKDEHNUNG", "Streckdehnung", "%", "STRECKDEHNUNG"),
        ("QUERSCHNITT", "Querschnitt", "mm²", None),
    ],
    "Messungen_Ring": [
        ("ZUGFESTIGKEIT_RINGE", "Zugfestigkeit", "MPa", "ZUGFESTIGKEIT_RINGE"),
        ("BRUCHDEHNUNG_RINGE", "Bruchdehnung", "%", "BRUCHDEHNUNG_RINGE"),
        ("BRUCHSPANNUNG_RINGE", "Bruchspannung", "MPa", "BRUCHSPANNUNG_RINGE"),
        ("DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE", "Dehn. bei Fmax", "%", "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE"),
        ("ZUGSPANNUNG_RINGE_50PROZENT", "Zugsp. 50 %", "MPa", "ZUGSPANNUNG_RINGE_50PROZENT"),
    ],
    "Messungen_Rueck": [
        ("RUECKSTELLVERHALTEN_F4S", "Kraft (4 s)", "N", "FORCE4S"),
    ],
}
TITEL = {"Messungen_Material": "Flachzug, Dichte, Härte", "Messungen_Ring": "Ringzug",
         "Messungen_Rueck": "Rückstellverhalten"}
# Spalten der Verlaufsübersicht (Mittelwert je Probe)
VERLAUF_SPALTEN = ("DICHTE", "HSHORE", "ZUGFESTIGKEIT_LAENGS", "BRUCHDEHNUNG_LAENGS", "ZUGFESTIGKEIT_QUER",
                   "BRUCHDEHNUNG_QUER")
KOPF = ("ID", "PROBEID", "DATUM", "TEILENUMMER", "AUFTRAG", "CHARGE", "MASCHINE", "MATERIAL", "STATUS", "NEST",
        "PRUEFKOERPER", "PRUFER", "BEMERKUNG")


def zahl(v: Any) -> float | None:
    """'31,488' / '31.488' / 31.488 -> 31.488; leer, Text -> None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:            # 1.234,5 -> 1234.5
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def runden(x: float | None) -> str:
    if x is None:
        return ""
    if abs(x) >= 100:
        t = f"{x:.0f}"
    elif abs(x) >= 10:
        t = f"{x:.1f}"
    else:                                # Dichte braucht drei Nachkommastellen
        t = f"{x:.3f}".rstrip("0").rstrip(".")
    return t.replace(".", ",")


@dataclass
class Spalte:
    key: str
    name: str
    einheit: str
    grenze_min: float | None = None
    grenze_max: float | None = None
    grenze_einzel: float | None = None         # SINGLEMIN: kein Einzelwert darunter

    @property
    def einzel(self) -> str:
        return "" if self.grenze_einzel is None else f"Einzel ≥ {runden(self.grenze_einzel)}"

    @property
    def grenzen(self) -> str:
        if self.grenze_min is None and self.grenze_max is None:
            return ""
        if self.grenze_max is None:
            return f"≥ {runden(self.grenze_min)}"
        if self.grenze_min is None:
            return f"≤ {runden(self.grenze_max)}"
        return f"{runden(self.grenze_min)} – {runden(self.grenze_max)}"

    def ausserhalb(self, x: float | None) -> bool:
        return x is not None and ((self.grenze_min is not None and x < self.grenze_min)
                                  or (self.grenze_max is not None and x > self.grenze_max))

    def unter_einzel(self, x: float | None) -> bool:
        return x is not None and self.grenze_einzel is not None and x < self.grenze_einzel


@dataclass
class Block:
    tabelle: str
    titel: str
    spalten: list[Spalte]
    zeilen: list[dict[str, Any]]               # Kopf + {key: float|None}
    mittel: dict[str, float | None] = field(default_factory=dict)
    bilder: dict[str, str] = field(default_factory=dict)    # je Spalte ein kleines SVG-Diagramm
    gross: dict[str, str] = field(default_factory=dict)     # dasselbe groß, für die Ansicht nach Klick


def _vorhandene(engine: Engine, tabelle: str) -> set[str]:
    try:
        return {c["name"].upper() for c in sa.inspect(engine).get_columns(tabelle)}
    except Exception:
        return set()


def _mittel(werte: list[float | None]) -> float | None:
    w = [x for x in werte if x is not None]
    return sum(w) / len(w) if w else None


def _grenzen(spec: dict[str, Any] | None, praefix: str | None) -> tuple[float | None, float | None, float | None]:
    """MIN, MAX und SINGLEMIN aus Stamm_Material / Stamm_Teilenummer (nur wenn die Prüfung vorgesehen ist)."""
    if not spec or not praefix:
        return None, None, None
    s = {k.upper(): v for k, v in spec.items()}
    methode = s.get(praefix)
    if methode is None or str(methode).strip() in ("", "None"):
        return None, None, None
    return zahl(s.get(praefix + "MIN")), zahl(s.get(praefix + "MAX")), zahl(s.get(praefix + "SINGLEMIN"))


def messwerte_probe(engine: Engine, pid: str, *, material_spec: dict[str, Any] | None = None,
                    teil_spec: dict[str, Any] | None = None) -> list[Block]:
    """Alle Prüfkörper einer Probe, je Messtabelle ein Block (nur Spalten mit Werten)."""
    out: list[Block] = []
    for tabelle, defs in SPALTEN.items():
        da = _vorhandene(engine, tabelle)
        if "PROBEID" not in da:
            continue
        defs = [d for d in defs if d[0] in da]
        kopf = [k for k in KOPF if k in da]
        t = sa.table(tabelle, *[sa.column(k) for k in kopf + [d[0] for d in defs]])
        q = sa.select(*t.c).where(t.c.PROBEID == pid)
        if "ID" in da:
            q = q.order_by(t.c.ID)
        with engine.connect() as c:
            rows = [dict(r) for r in c.execute(q).mappings()]
        if not rows:
            continue
        spec = material_spec if tabelle == "Messungen_Material" else teil_spec
        spalten = []
        for key, name, einheit, praefix in defs:
            if any(zahl(r.get(key)) is not None for r in rows):
                spalten.append(Spalte(key, name, einheit, *_grenzen(spec, praefix)))
        zeilen = [{**{k: r.get(k) for k in kopf}, **{s.key: zahl(r.get(s.key)) for s in spalten}} for r in rows]
        mittel = {s.key: _mittel([z[s.key] for z in zeilen]) for s in spalten}
        out.append(Block(tabelle, TITEL[tabelle], spalten, zeilen, mittel,
                         {s.key: bild(s, zeilen, mittel[s.key]) for s in spalten},
                         {s.key: bild_gross(s, zeilen, mittel[s.key]) for s in spalten}))
    return out


def verlauf(engine: Engine, *, teil: str = "", material: str = "", maschine: str = "", auftrag: str = "",
            charge: str = "", tage: int = 0, limit: int = 50) -> tuple[list[Spalte], list[dict[str, Any]]]:
    """Letzte Proben aus Messungen_Material, je Proben-ID eine Zeile mit Mittelwerten (neueste zuerst)."""
    tabelle = "Messungen_Material"
    da = _vorhandene(engine, tabelle)
    if "PROBEID" not in da:
        return [], []
    defs = [d for d in SPALTEN[tabelle] if d[0] in VERLAUF_SPALTEN and d[0] in da]
    kopf = [k for k in KOPF if k in da]
    t = sa.table(tabelle, *[sa.column(k) for k in kopf + [d[0] for d in defs]])
    bed = [t.c.PROBEID.is_not(None)]
    for wert, spalte in ((teil, "TEILENUMMER"), (material, "MATERIAL"), (maschine, "MASCHINE"),
                         (auftrag, "AUFTRAG"), (charge, "CHARGE")):
        if wert and spalte in da:
            bed.append(t.c[spalte] == wert.strip())
    if tage and "DATUM" in da:
        bed.append(t.c.DATUM >= dt.datetime.now() - dt.timedelta(days=tage))
    ordnung = sa.func.max(t.c.ID if "ID" in da else t.c.DATUM)
    pids_q = sa.select(t.c.PROBEID).where(*bed).group_by(t.c.PROBEID).order_by(ordnung.desc()).limit(limit)
    with engine.connect() as c:
        pids = [p for (p,) in c.execute(pids_q).all()]
        if not pids:
            return [Spalte(k, n, e) for k, n, e, _ in defs], []
        rows = [dict(r) for r in c.execute(sa.select(*t.c).where(t.c.PROBEID.in_(pids))).mappings()]
    je: dict[str, list[dict[str, Any]]] = {}
    for r in rows:
        je.setdefault(r["PROBEID"], []).append(r)
    zeilen = []
    for pid in pids:
        rs = je.get(pid, [])
        erste = rs[0] if rs else {}
        z: dict[str, Any] = {k: erste.get(k) for k in kopf if k not in ("ID", "NEST")}
        z["DATUM"] = max((r["DATUM"] for r in rs if r.get("DATUM")), default=None) if "DATUM" in da else None
        z["ANZAHL"] = len(rs)
        z["GESPERRT"] = sum(1 for r in rs if str(r.get("STATUS") or "").lower() == "gesperrt")
        for k, *_ in defs:
            z[k] = _mittel([zahl(r.get(k)) for r in rs])
        zeilen.append(z)
    spalten = [Spalte(k, n, e) for k, n, e, _ in defs if any(z[k] is not None for z in zeilen)]
    return spalten, zeilen


def bild(sp: Spalte, zeilen: list[dict[str, Any]], mittel: float | None) -> str:
    """Kleines Diagramm einer Spalte: je Prüfkörper ein Punkt, Mittelwert gestrichelt, Toleranz als Band,
    Einzel-Minimum als Linie. Punkte außerhalb rot. Serverseitig als SVG (läuft auch ohne JavaScript)."""
    from html import escape
    werte = [z.get(sp.key) for z in zeilen]
    da = [w for w in werte if w is not None]
    if not da:
        return ""
    B, H, L, R, O, U = 280, 150, 44, 12, 12, 24
    pb, ph = B - L - R, H - O - U
    alle = da + [g for g in (sp.grenze_min, sp.grenze_max, sp.grenze_einzel) if g is not None]
    lo, hi = min(alle), max(alle)
    if hi - lo < 1e-9:
        lo, hi = lo - abs(lo or 1) * 0.05, hi + abs(hi or 1) * 0.05
    rand = (hi - lo) * 0.12
    lo, hi = lo - rand, hi + rand
    n = len(werte)

    def x(i: int) -> float:
        return L + (i + 0.5) / n * pb

    def y(w: float) -> float:
        return O + ph - (w - lo) / (hi - lo) * ph

    titel = f"{sp.name} ({sp.einheit})" + (f", Soll {sp.grenzen}" if sp.grenzen else "")
    o = [f'<svg class="mw-bild" viewBox="0 0 {B} {H}" role="img" aria-label="{escape(titel)}"><title>{escape(titel)}</title>']
    if sp.grenze_min is not None or sp.grenze_max is not None:
        a = y(min(sp.grenze_max if sp.grenze_max is not None else hi, hi))
        b = y(max(sp.grenze_min if sp.grenze_min is not None else lo, lo))
        o.append(f'<rect class="mw-soll" x="{L}" y="{a:.1f}" width="{pb}" height="{max(b - a, 0):.1f}"/>')
        for g in (sp.grenze_min, sp.grenze_max):
            if g is not None:
                o.append(f'<line class="mw-grenze" x1="{L}" x2="{L + pb}" y1="{y(g):.1f}" y2="{y(g):.1f}"/>'
                         f'<text class="achse" x="{L - 6}" y="{y(g) + 4:.1f}" text-anchor="end">{runden(g)}</text>')
    if sp.grenze_einzel is not None:
        ye = y(sp.grenze_einzel)
        # Beschriftung nicht auf die der Toleranzgrenze legen
        yt = ye + 4
        for g in (sp.grenze_min, sp.grenze_max):
            if g is not None and abs(y(g) - ye) < 12:
                yt = y(g) + 4 + (12 if ye >= y(g) else -12)
        o.append(f'<line class="mw-einzel" x1="{L}" x2="{L + pb}" y1="{ye:.1f}" y2="{ye:.1f}"/>'
                 f'<text class="achse mw-einzel-text" x="{L - 6}" y="{yt:.1f}" text-anchor="end">'
                 f'{runden(sp.grenze_einzel)}</text>')
    if sp.grenze_min is None and sp.grenze_max is None and sp.grenze_einzel is None:
        for w in (min(da), max(da)):
            o.append(f'<text class="achse" x="{L - 6}" y="{y(w) + 4:.1f}" text-anchor="end">{runden(w)}</text>')
    o.append(f'<line class="raster basis" x1="{L}" x2="{L + pb}" y1="{O + ph}" y2="{O + ph}"/>')
    if mittel is not None:
        o.append(f'<line class="mw-mittel" x1="{L}" x2="{L + pb}" y1="{y(mittel):.1f}" y2="{y(mittel):.1f}">'
                 f'<title>Mittelwert {runden(mittel)}</title></line>')
    # Verbindung der Prüfkörper (Reihenfolge der Prüfung), dann die Punkte
    pfad, neu = "", True
    for i, w in enumerate(werte):
        if w is None:
            neu = True
            continue
        pfad += f'{"M" if neu else "L"}{x(i):.1f},{y(w):.1f}'
        neu = False
    o.append(f'<path class="mw-linie" d="{pfad}"/>')
    for i, w in enumerate(werte):
        if w is None:
            continue
        aus = sp.ausserhalb(w) or sp.unter_einzel(w)
        z = zeilen[i]
        name = f"Nest {z['NEST']}" if z.get("NEST") else f"Prüfkörper {i + 1}"
        o.append(f'<circle class="mw-punkt{" aus" if aus else ""}" cx="{x(i):.1f}" cy="{y(w):.1f}" r="4">'
                 f'<title>{escape(name)}: {runden(w)} {escape(sp.einheit)}</title></circle>')
        if n <= 12:
            o.append(f'<text class="achse" x="{x(i):.1f}" y="{H - 6}" text-anchor="middle">{i + 1}</text>')
    o.append("</svg>")
    return "".join(o)


def _ticks(lo: float, hi: float, n: int = 5) -> list[float]:
    """Gut lesbare Achsenwerte zwischen lo und hi."""
    import math
    roh = (hi - lo) / n
    p = 10 ** math.floor(math.log10(roh)) if roh > 0 else 1
    schritt = next(f * p for f in (1, 2, 2.5, 5, 10) if f * p >= roh)
    w = math.ceil(lo / schritt) * schritt
    out = []
    while w <= hi + schritt * 1e-9:
        out.append(round(w, 10))
        w += schritt
    return out


def bild_gross(sp: Spalte, zeilen: list[dict[str, Any]], mittel: float | None) -> str:
    """Große Ansicht (nach Klick): Werteachse mit Raster, Wert an jedem Punkt, Prüfkörper beschriftet,
    Toleranz, Einzel-Minimum und Mittelwert rechts benannt."""
    from html import escape
    werte = [z.get(sp.key) for z in zeilen]
    da = [w for w in werte if w is not None]
    if not da:
        return ""
    B, H, L, R, O, U = 960, 480, 72, 150, 28, 64
    pb, ph = B - L - R, H - O - U
    alle = da + [g for g in (sp.grenze_min, sp.grenze_max, sp.grenze_einzel) if g is not None]
    lo, hi = min(alle), max(alle)
    if hi - lo < 1e-9:
        lo, hi = lo - abs(lo or 1) * 0.05, hi + abs(hi or 1) * 0.05
    rand = (hi - lo) * 0.1
    lo, hi = lo - rand, hi + rand
    n = len(werte)

    def x(i: int) -> float:
        return L + (i + 0.5) / n * pb

    def y(w: float) -> float:
        return O + ph - (w - lo) / (hi - lo) * ph

    titel = f"{sp.name} ({sp.einheit})"
    o = [f'<svg class="mw-bild gross" viewBox="0 0 {B} {H}" role="img" aria-label="{escape(titel)}">'
         f'<title>{escape(titel)}</title>']
    for t in _ticks(lo, hi):
        o.append(f'<line class="raster" x1="{L}" x2="{L + pb}" y1="{y(t):.1f}" y2="{y(t):.1f}"/>'
                 f'<text class="achse" x="{L - 10}" y="{y(t) + 5:.1f}" text-anchor="end">{runden(t)}</text>')
    o.append(f'<text class="achse einheit" x="{L - 10}" y="{O - 10}" text-anchor="end">{escape(sp.einheit)}</text>')
    rechts: list[tuple[float, str, str]] = []          # (y, Text, Klasse) – rechts neben dem Feld
    if sp.grenze_min is not None or sp.grenze_max is not None:
        a = y(min(sp.grenze_max if sp.grenze_max is not None else hi, hi))
        b = y(max(sp.grenze_min if sp.grenze_min is not None else lo, lo))
        o.append(f'<rect class="mw-soll" x="{L}" y="{a:.1f}" width="{pb}" height="{max(b - a, 0):.1f}"/>')
        for g, name in ((sp.grenze_max, "Max"), (sp.grenze_min, "Min")):
            if g is not None:
                o.append(f'<line class="mw-grenze" x1="{L}" x2="{L + pb}" y1="{y(g):.1f}" y2="{y(g):.1f}"/>')
                rechts.append((y(g), f"{name} {runden(g)}", "mw-grenze-text"))
    if sp.grenze_einzel is not None:
        ye = y(sp.grenze_einzel)
        o.append(f'<line class="mw-einzel" x1="{L}" x2="{L + pb}" y1="{ye:.1f}" y2="{ye:.1f}"/>')
        rechts.append((ye, f"Einzel ≥ {runden(sp.grenze_einzel)}", "mw-einzel-text"))
    if mittel is not None:
        o.append(f'<line class="mw-mittel" x1="{L}" x2="{L + pb}" y1="{y(mittel):.1f}" y2="{y(mittel):.1f}"/>')
        rechts.append((y(mittel), f"Ø {runden(mittel)}", "mw-mittel-beschr"))
    o.append(f'<line class="raster basis" x1="{L}" x2="{L + pb}" y1="{O + ph}" y2="{O + ph}"/>')
    # Beschriftungen rechts gegen Überlappen auseinanderschieben
    rechts.sort()
    lagen: list[float] = []
    for yy, _, _ in rechts:
        lagen.append(max(yy, lagen[-1] + 18) if lagen else yy)
    for (yy, text, kl), ly in zip(rechts, lagen):
        o.append(f'<text class="achse {kl}" x="{L + pb + 12}" y="{ly + 5:.1f}">{escape(text)}</text>')
    pfad, neu = "", True
    for i, w in enumerate(werte):
        if w is None:
            neu = True
            continue
        pfad += f'{"M" if neu else "L"}{x(i):.1f},{y(w):.1f}'
        neu = False
    o.append(f'<path class="mw-linie" d="{pfad}"/>')
    for i, w in enumerate(werte):
        z = zeilen[i]
        unten = f"Nest {z['NEST']}" if z.get("NEST") else ""
        o.append(f'<text class="achse" x="{x(i):.1f}" y="{O + ph + 22}" text-anchor="middle">{i + 1}</text>')
        if unten and n <= 16:
            o.append(f'<text class="achse klein" x="{x(i):.1f}" y="{O + ph + 40}" text-anchor="middle">'
                     f'{escape(unten)}</text>')
        if w is None:
            continue
        aus = sp.ausserhalb(w) or sp.unter_einzel(w)
        o.append(f'<circle class="mw-punkt{" aus" if aus else ""}" cx="{x(i):.1f}" cy="{y(w):.1f}" r="6">'
                 f'<title>Prüfkörper {i + 1}: {runden(w)} {escape(sp.einheit)}</title></circle>')
        if n <= 24:
            o.append(f'<text class="wert{" aus" if aus else ""}" x="{x(i):.1f}" y="{y(w) - 12:.1f}" '
                     f'text-anchor="middle">{runden(w)}</text>')
    o.append(f'<text class="achse" x="{L + pb / 2:.1f}" y="{H - 4}" text-anchor="middle">Prüfkörper</text>')
    o.append("</svg>")
    return "".join(o)
