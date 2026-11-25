"""Nur für die Vorführung: erzeugt Zwick-Exportdateien, wie TestXpert sie nach einer Prüfung ablegt –
mit der gescannten Proben-ID im Parameter "ProbenID". Die Datei läuft danach durch den echten Transfer."""
from __future__ import annotations

import random
from pathlib import Path
from typing import Any

from . import pruefplan as pp

NESTER = (1, 2, 3)
PROBEN_JE_NEST = 3


def _werte(rnd: random.Random, mitte: float, streuung: float, n: int) -> list[float]:
    return [round(rnd.gauss(mitte, streuung), 2) for _ in range(n)]


def zwick_export(pfad: Path, *, pid: str, methode: str, probe: dict[str, Any], io: bool) -> Path:
    """Schreibt eine Exportdatei (.xlsx) mit den Blättern 'Parameter serie' und 'Ergebnisse serie'.
    n.i.O.-Variante: Nest 2 liegt außerhalb der Spezifikation."""
    import openpyxl

    rnd = random.Random(f"{pid}-{methode}-{io}")
    param = {"Auftrags-Nr.": probe.get("AUFTRAG") or "", "Teile-Nr.": probe.get("TEILENUMMER") or "",
             "Werkstoff": probe.get("MATERIAL") or "", "Charge": probe.get("CHARGE") or "",
             "Prüfer": "Demo", "Prüfmethode": methode, "Verfahren": probe.get("VERFAHREN") or "",
             "Bemerkung": "", "ProbenID": pid,
             "Prüfkörper": {pp.RINGZUG: "Ring", pp.RUECK: "Ring", pp.SCHLAUCHZUG: "Schlauch"}.get(methode,
                                                                                                   pp.GESTANZT)}
    if methode in (pp.FLACHZUG, pp.SCHLAUCHZUG):
        kopf = ["Nest Nr.", "sM", "eB", "Dichte", "SO"]
        zeilen = []
        for n in NESTER:
            sm = _werte(rnd, 6.0 if (not io and n == 2) else 24.0, 1.0, PROBEN_JE_NEST)
            eb = _werte(rnd, 480, 25, PROBEN_JE_NEST)
            for i in range(PROBEN_JE_NEST):
                zeilen.append([n, sm[i], eb[i], round(rnd.uniform(1.16, 1.24), 3) if i == 0 else None, 9.42])
    elif methode == pp.RINGZUG:
        kopf = ["Nest Nr.", "smax"]
        zeilen = [[n, v] for n in NESTER for v in _werte(rnd, 62 if (not io and n == 2) else 24, 1.5, PROBEN_JE_NEST)]
    else:
        kopf = ["Nest Nr.", "F(4 s)"]
        zeilen = [[n, v] for n in NESTER for v in _werte(rnd, 140 if (not io and n == 2) else 48, 3, PROBEN_JE_NEST)]

    wb = openpyxl.Workbook()
    ps = wb.active
    ps.title = "Parameter serie"
    for k, v in param.items():
        ps.append([k, None, v])
    es = wb.create_sheet("Ergebnisse serie")
    es.append([None, *kopf])
    es.append([None, *["" for _ in kopf]])
    for i, z in enumerate(zeilen, 1):
        es.append([f"Probe {i}", *z])
    pfad.parent.mkdir(parents=True, exist_ok=True)
    wb.save(pfad)
    return pfad
