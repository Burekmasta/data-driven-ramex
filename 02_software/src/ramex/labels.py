"""Probenlabels: ein gemeinsames Layout für den Druck (ZPL, Zebra) und die Vorschau im Browser (SVG).

Der QR-Code enthält eine Tastenfolge für die Parametermaske in testXpert ("Parameter fürs Protokoll"):
die Feldwerte, getrennt durch Tab. Der Scanner tippt sie wie eine Tastatur – ein Scan füllt alle Felder.
Welche Felder in welcher Reihenfolge, steht je Prüfmethode in SCAN_VORLAGEN bzw. [scan] in der ramex.toml;
ohne Vorlage enthält der Code nur die Proben-ID (Parameter "ProbenID").
Druck und Vorschau verwenden dieselben Koordinaten – was im Browser zu sehen ist, kommt so aus dem Drucker.
"""
from __future__ import annotations

import datetime as dt
import html
import socket
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol

from .config import Drucker as DruckerKonfig


@dataclass
class LabelDaten:
    pid: str
    pruefmethode: str
    teilenummer: str = ""
    charge: str = ""
    material: str = ""
    anlage: str = ""
    datum: dt.date | None = None
    auftrag: str = ""
    verfahren: str = ""
    inhalt: str = ""                 # Inhalt des QR-Codes; leer = Proben-ID


# Reihenfolge der Felder in der testXpert-Maske; zwischen zwei Einträgen sendet der Scanner Tab.
# "" = Feld überspringen (bleibt, wie es ist). Platzhalter: siehe scan_inhalt().
# Die Auswahllisten (Prüfmethode, Prüfkörper, Verfahren, Prüfer, Bemerkung) behält testXpert von Probe zu Probe;
# sie werden übersprungen – Buchstaben in Auswahllisten bzw. auf Häkchen wirken dort als Tastenkürzel.
SCAN_VORLAGEN: dict[str, list[str]] = {
    # testXpert III, Parameter fürs Protokoll: Teilenummer, Auftrags-Nr., Werkstoff, Charge, Prüfmethode,
    # Prüfkörper, Verfahren, Prüfer (übersprungen), Probenherstellungsdatum; Bemerkung bleibt leer
    "Flachzug": ["{teilenummer}", "{auftrag}", "{material}", "{charge}", "{pruefmethode}", "Flachzug gestanzt",
                 "{verfahren}", "", "{datum}"],
}
PLATZHALTER = ("pid", "teilenummer", "auftrag", "material", "charge", "verfahren", "pruefmethode", "datum", "anlage")


def scan_inhalt(label: LabelDaten, vorlage: list[str] | None, tabs: int = 1, ende: str = "") -> str:
    """Tastenfolge für den Scanner: Feldwerte mit Tab dazwischen. Ohne Vorlage nur die Proben-ID."""
    if not vorlage:
        return label.pid
    werte = {"pid": label.pid, "teilenummer": label.teilenummer, "auftrag": label.auftrag,
             "material": label.material, "charge": label.charge, "verfahren": label.verfahren,
             "pruefmethode": label.pruefmethode, "anlage": label.anlage,
             "datum": (label.datum or dt.date.today()).strftime("%d.%m.%Y")}
    felder = [f.format_map(werte).replace("\t", "").replace("\r", "").replace("\n", "") for f in vorlage]
    while len(felder) > 1 and not felder[-1]:      # übersprungene Felder am Ende: kein Tab ins Leere
        felder.pop()
    return ("\t" * max(1, tabs)).join(felder) + {"": "", "tab": "\t", "enter": "\r"}[ende]


def pruefe_vorlagen(vorlagen: dict[str, Any]) -> dict[str, list[str]]:
    """[scan.vorlagen] aus der ramex.toml prüfen: Liste von Texten, nur bekannte Platzhalter."""
    import string
    out = {}
    for methode, felder in vorlagen.items():
        if not isinstance(felder, list) or not all(isinstance(f, str) for f in felder):
            raise ValueError(f"[scan.vorlagen] {methode}: Liste von Texten erwartet")
        for f in felder:
            for _, name, _, _ in string.Formatter().parse(f):
                if name is not None and name not in PLATZHALTER:
                    raise ValueError(f"[scan.vorlagen] {methode}: unbekannter Platzhalter {{{name}}} "
                                     f"(möglich: {', '.join(PLATZHALTER)})")
        out[str(methode)] = list(felder)
    return out


@dataclass
class Layout:
    breite: int
    hoehe: int
    qr_x: int
    qr_y: int
    modul: int                       # Kantenlänge eines QR-Moduls in Dots
    groesse: int = 21                # Module je Seite (QR Version 1 = 21, je Version +4)
    texte: list[tuple[int, int, int, str, bool]] = field(default_factory=list)   # x, y, Höhe, Text, fett


def layout(label: LabelDaten, d: DruckerKonfig) -> Layout:
    dpmm = d.dpi / 25.4
    breite, hoehe = round(d.breite_mm * dpmm), round(d.hoehe_mm * dpmm)
    rand = round(2 * dpmm)
    n = qr_groesse(label.inhalt or label.pid)
    # kurzer Code (nur PID) halb so hoch wie das Label, langer Code (Tastenfolge) so hoch wie möglich
    modul = max(2, min(6, int(hoehe * 0.5 / n) if n <= 25 else (hoehe - 2 * rand) // n))
    text_x = rand + n * modul + rand
    gross, klein = round(hoehe * 0.15), round(hoehe * 0.09)
    datum = (label.datum or dt.date.today()).strftime("%d.%m.%Y")
    lay = Layout(breite, hoehe, rand, rand, modul, n)
    lay.texte.append((text_x, rand, gross, label.pid, True))
    y = rand + gross + round(klein * 0.6)
    for zeile, fett in ((label.pruefmethode, True),
                        (f"Teil {label.teilenummer}" if label.teilenummer else "", False),
                        (f"Ch. {label.charge}" if label.charge else "", False),
                        (" · ".join(x for x in (label.anlage, datum) if x), False)):
        if zeile:
            lay.texte.append((text_x, y, klein, zeile, fett))
            y += round(klein * 1.3)
    return lay


def _feld(text: str) -> str:
    """ZPL-Feldinhalt escapen (mit ^FH\\): ^ ~ \\ und Steuerzeichen (Tab, Enter) als Hex."""
    text = text.replace("\\", "\\5C").replace("^", "\\5E").replace("~", "\\7E")
    return "".join(f"\\{ord(c):02X}" if ord(c) < 32 else c for c in text)


def zpl(label: LabelDaten, d: DruckerKonfig, anzahl: int = 1) -> str:
    lay = layout(label, d)
    teile = ["^XA", "^CI28", f"^PW{lay.breite}", f"^LL{lay.hoehe}", "^LH0,0",
             # QR-Code, Fehlerkorrektur M, automatische Kodierung
             f"^FO{lay.qr_x},{lay.qr_y}^BQN,2,{lay.modul}^FH\\^FDMA,{_feld(label.inhalt or label.pid)}^FS"]
    for x, y, h, text, fett in lay.texte:
        breite = lay.breite - x - lay.qr_x
        teile.append(f"^FO{x},{y}^A0N,{h},{h}^FB{breite},1,0,L^FH\\^FD{_feld(text)}^FS")
    teile += [f"^PQ{max(1, int(anzahl))}", "^XZ"]
    return "\n".join(teile) + "\n"


def _qr(text: str):
    try:
        import segno
    except ImportError:
        return None
    # wie der Zebra-Drucker: Fehlerkorrektur M, kleinste passende Version
    return segno.make(text, error="m", micro=False, boost_error=False)


def qr_groesse(text: str) -> int:
    q = _qr(text)
    return q.symbol_size(border=0)[0] if q else 21 + 4 * max(0, (len(text) - 14) // 16)


def _qr_module(text: str) -> list[list[bool]] | None:
    q = _qr(text)
    return [[bool(v) for v in zeile] for zeile in q.matrix] if q else None


def qr_svg(text: str, groesse_px: int = 200) -> str:
    """QR-Code allein als SVG (Scanner-Test am Bildschirm)."""
    matrix = _qr_module(text) or []
    n = len(matrix) + 8
    pfad = "".join(f"M{c + 4},{r + 4}h1v1h-1z" for r, zeile in enumerate(matrix) for c, v in enumerate(zeile) if v)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {n} {n}" width="{groesse_px}" height="{groesse_px}" '
            f'shape-rendering="crispEdges" role="img" aria-label="QR-Code"><rect width="{n}" height="{n}" fill="#fff"/>'
            f'<path d="{pfad}" fill="#000"/></svg>')


def svg(label: LabelDaten, d: DruckerKonfig) -> str:
    """Vorschau als SVG in denselben Koordinaten (Dots) wie der ZPL-Druck."""
    lay = layout(label, d)
    teile = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {lay.breite} {lay.hoehe}" class="label-svg" '
             f'role="img" aria-label="Label {html.escape(label.pid)} {html.escape(label.pruefmethode)}">',
             f'<rect width="{lay.breite}" height="{lay.hoehe}" rx="10" fill="#fff"/>']
    matrix = _qr_module(label.inhalt or label.pid)
    if matrix:
        m = lay.modul
        pfad = "".join(f"M{lay.qr_x + c * m},{lay.qr_y + r * m}h{m}v{m}h-{m}z"
                       for r, zeile in enumerate(matrix) for c, v in enumerate(zeile) if v)
        teile.append(f'<path d="{pfad}" fill="#000"/>')
    else:
        g = lay.groesse * lay.modul
        teile.append(f'<rect x="{lay.qr_x}" y="{lay.qr_y}" width="{g}" height="{g}" fill="none" stroke="#000" '
                     f'stroke-dasharray="6 4"/><text x="{lay.qr_x + g / 2}" y="{lay.qr_y + g / 2}" font-size="16" '
                     f'text-anchor="middle" fill="#000">QR</text>')
    for x, y, h, text, fett in lay.texte:
        teile.append(f'<text x="{x}" y="{y + h * 0.82:.0f}" font-size="{h}" font-family="Helvetica, Arial, sans-serif" '
                     f'font-weight="{700 if fett else 400}" fill="#000">{html.escape(text)}</text>')
    teile.append("</svg>")
    return "".join(teile)


class Drucker(Protocol):
    name: str

    def drucke(self, daten: str) -> None: ...


class NetzwerkDrucker:
    """Zebra über RAW-TCP (Port 9100) – kein Druckertreiber nötig."""

    def __init__(self, name: str, host: str, port: int = 9100, timeout: float = 10.0):
        self.name, self.host, self.port, self.timeout = name, host, port, timeout

    def drucke(self, daten: str) -> None:
        with socket.create_connection((self.host, self.port), timeout=self.timeout) as s:
            s.sendall(daten.encode("utf-8"))


class DateiDrucker:
    """Schreibt .zpl-Dateien (Test, Demo)."""

    def __init__(self, name: str, ordner: Path):
        self.name, self.ordner = name, ordner

    def drucke(self, daten: str) -> None:
        self.ordner.mkdir(parents=True, exist_ok=True)
        (self.ordner / f"{dt.datetime.now():%Y%m%d_%H%M%S_%f}.zpl").write_text(daten, encoding="utf-8")


def drucker_aus_konfig(name: str, d: DruckerKonfig) -> Drucker:
    if d.art == "netzwerk":
        if not d.host:
            raise ValueError(f"Drucker {name}: host fehlt")
        return NetzwerkDrucker(name, d.host, d.port)
    return DateiDrucker(name, d.ordner)
