"""Probenlabels als ZPL (Zebra-Etikettendrucker) mit DataMatrix-Code der Proben-ID.

Der Code wird im Labor in TestXpert in den Parameter "ProbenID" gescannt; damit landet die PID
in der Exportdatei und der Transfer ordnet die Messung ohne Handeingabe zu.
"""
from __future__ import annotations

import datetime as dt
import socket
from dataclasses import dataclass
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


def _feld(text: str) -> str:
    """ZPL-Feldinhalt escapen (mit ^FH\\): Steuerzeichen ^ ~ \\ als Hex."""
    return text.replace("\\", "\\5C").replace("^", "\\5E").replace("~", "\\7E")


def zpl(label: LabelDaten, d: DruckerKonfig, anzahl: int = 1) -> str:
    dpmm = d.dpi / 25.4
    breite, hoehe = round(d.breite_mm * dpmm), round(d.hoehe_mm * dpmm)
    rand = round(2 * dpmm)
    modul = max(3, round(hoehe / 60))          # DataMatrix-Modulgröße in Dots
    text_x = rand + modul * 22 + rand          # rechts neben dem Code
    gross, klein = round(hoehe * 0.17), round(hoehe * 0.095)
    datum = (label.datum or dt.date.today()).strftime("%d.%m.%Y")
    zeilen = [
        label.pruefmethode,
        f"Teil {label.teilenummer}" if label.teilenummer else "",
        f"Ch. {label.charge}" if label.charge else "",
        " ".join(x for x in (label.anlage, datum) if x),
    ]
    teile = ["^XA", "^CI28", f"^PW{breite}", f"^LL{hoehe}", "^LH0,0",
             f"^FO{rand},{rand}^BXN,{modul},200^FH\\^FD{_feld(label.pid)}^FS",
             f"^FO{text_x},{rand}^A0N,{gross},{gross}^FH\\^FD{_feld(label.pid)}^FS"]
    y = rand + gross + round(klein * 0.5)
    for z in (z for z in zeilen if z):
        teile.append(f"^FO{text_x},{y}^A0N,{klein},{klein}^FB{breite - text_x - rand},1,0,L^FH\\^FD{_feld(z)}^FS")
        y += round(klein * 1.25)
    teile += [f"^PQ{max(1, int(anzahl))}", "^XZ"]
    return "\n".join(teile) + "\n"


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
    """Schreibt .zpl-Dateien (Test, oder Vorschau z. B. mit labelary.com)."""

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
