"""Probenlabels: ein gemeinsames Layout für den Druck (ZPL, Zebra) und die Vorschau im Browser (SVG).

Der QR-Code enthält die Proben-ID. Im Labor wird er in TestXpert in den Parameter "ProbenID" gescannt; damit
landet die PID in der Exportdatei und der Transfer ordnet die Messung ohne Handeingabe zu.
Druck und Vorschau verwenden dieselben Koordinaten – was im Browser zu sehen ist, kommt so aus dem Drucker.
"""
from __future__ import annotations

import datetime as dt
import html
import socket
from dataclasses import dataclass, field
from pathlib import Path
from typing import Protocol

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


@dataclass
class Layout:
    breite: int
    hoehe: int
    qr_x: int
    qr_y: int
    modul: int                       # Kantenlänge eines QR-Moduls in Dots
    texte: list[tuple[int, int, int, str, bool]] = field(default_factory=list)   # x, y, Höhe, Text, fett


def layout(label: LabelDaten, d: DruckerKonfig) -> Layout:
    dpmm = d.dpi / 25.4
    breite, hoehe = round(d.breite_mm * dpmm), round(d.hoehe_mm * dpmm)
    rand = round(2 * dpmm)
    modul = max(2, min(6, int(hoehe * 0.5 / 21)))      # QR Version 1 = 21 Module
    text_x = rand + 21 * modul + rand
    gross, klein = round(hoehe * 0.15), round(hoehe * 0.09)
    datum = (label.datum or dt.date.today()).strftime("%d.%m.%Y")
    lay = Layout(breite, hoehe, rand, rand, modul)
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
    """ZPL-Feldinhalt escapen (mit ^FH\\): Steuerzeichen ^ ~ \\ als Hex."""
    return text.replace("\\", "\\5C").replace("^", "\\5E").replace("~", "\\7E")


def zpl(label: LabelDaten, d: DruckerKonfig, anzahl: int = 1) -> str:
    lay = layout(label, d)
    teile = ["^XA", "^CI28", f"^PW{lay.breite}", f"^LL{lay.hoehe}", "^LH0,0",
             # QR-Code, Fehlerkorrektur M, automatische Kodierung
             f"^FO{lay.qr_x},{lay.qr_y}^BQN,2,{lay.modul}^FH\\^FDMA,{_feld(label.pid)}^FS"]
    for x, y, h, text, fett in lay.texte:
        breite = lay.breite - x - lay.qr_x
        teile.append(f"^FO{x},{y}^A0N,{h},{h}^FB{breite},1,0,L^FH\\^FD{_feld(text)}^FS")
    teile += [f"^PQ{max(1, int(anzahl))}", "^XZ"]
    return "\n".join(teile) + "\n"


def _qr_module(text: str) -> list[list[bool]] | None:
    try:
        import segno
    except ImportError:
        return None
    q = segno.make(text, error="m", micro=False)
    return [[bool(v) for v in zeile] for zeile in q.matrix]


def svg(label: LabelDaten, d: DruckerKonfig) -> str:
    """Vorschau als SVG in denselben Koordinaten (Dots) wie der ZPL-Druck."""
    lay = layout(label, d)
    teile = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {lay.breite} {lay.hoehe}" class="label-svg" '
             f'role="img" aria-label="Label {html.escape(label.pid)} {html.escape(label.pruefmethode)}">',
             f'<rect width="{lay.breite}" height="{lay.hoehe}" rx="10" fill="#fff"/>']
    matrix = _qr_module(label.pid)
    if matrix:
        m = lay.modul
        pfad = "".join(f"M{lay.qr_x + c * m},{lay.qr_y + r * m}h{m}v{m}h-{m}z"
                       for r, zeile in enumerate(matrix) for c, v in enumerate(zeile) if v)
        teile.append(f'<path d="{pfad}" fill="#000"/>')
    else:
        g = 21 * lay.modul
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
