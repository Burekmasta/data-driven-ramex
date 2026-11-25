"""Einlesen der Zwick/TestXpert-Exportdatei (.xls oder .xlsx).

Aufbau (Folien 3–5):
  * Blatt "Parameter serie": Stichwort in Spalte A, Wert in Spalte C.
  * Blatt "Ergebnisse serie": Zeile 1 = Kennwerte ab Spalte B (erste Lücke = Ende),
    Zeile 2 = Einheiten, ab Zeile 3 eine Zeile pro Probe (Spalte A nicht leer).
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .kennwerte import kennwert_fuer_ueberschrift

PARAMETER_BLATT = "parameter serie"
ERGEBNIS_BLATT = "ergebnisse serie"
MAX_PARAMETERZEILEN = 30
MAX_ZEILEN = 1000

# Stichwort im Export -> internes Feld
PARAMETER_STICHWORTE: dict[str, str] = {
    "Auftrags-Nr.": "auftrag",
    "Teile-Nr.": "teilenummer",
    "Teilenummer": "teilenummer",
    "Werkstoff": "material",
    "Material": "material",
    "Charge": "charge",
    "Prüfer": "pruefer",
    "Prüfmethode": "pruefmethode",
    "Prüfkörper": "pruefkoerper",
    "Verfahren": "verfahren",
    "Bemerkung": "bemerkung",
    "Probenherstellungsdatum": "probenannahme",
    # NEU: vom Label gescannte Proben-ID (muss in TestXpert als Parameter angelegt werden)
    "ProbenID": "probenid",
    "Proben-ID": "probenid",
    "PID": "probenid",
}


class ExportFehler(Exception):
    """Die Exportdatei ist nicht lesbar oder nicht wie erwartet aufgebaut."""


@dataclass
class ZwickExport:
    datei: Path
    parameter: dict[str, str]
    ueberschriften: list[str]                 # Spalte B.. (ohne Spalte A)
    zeilen: list[list[Any]]                   # pro Probe die Werte zu den Überschriften
    probenbezeichnungen: list[str] = field(default_factory=list)

    def param(self, name: str) -> str:
        return self.parameter.get(name, "")

    def spalten_index(self, kennwert_key: str) -> int | None:
        """Index der ersten Spalte, deren Überschrift auf den Kennwert passt."""
        for i, u in enumerate(self.ueberschriften):
            if kennwert_fuer_ueberschrift(u) == kennwert_key:
                return i
        return None

    def werte(self, kennwert_key: str) -> list[float | None] | None:
        idx = self.spalten_index(kennwert_key)
        if idx is None:
            return None
        return [zahl(z[idx]) for z in self.zeilen]

    def nester(self) -> list[int] | None:
        werte = self.werte("NEST")
        if werte is None:
            return None
        if any(w is None for w in werte):
            raise ExportFehler("Nestspalte enthält leere Zellen")
        return [int(w) for w in werte]  # type: ignore[arg-type]


def zahl(wert: Any) -> float | None:
    """Zellwert -> float; leere/nicht-numerische Zellen -> None. Akzeptiert '1,23' und '1.23'."""
    if wert is None or isinstance(wert, bool):
        return None
    if isinstance(wert, (int, float)):
        return float(wert)
    s = str(wert).strip().replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _text(wert: Any) -> str:
    if wert is None:
        return ""
    if isinstance(wert, (dt.datetime, dt.date)):
        return wert.strftime("%d.%m.%Y")
    if isinstance(wert, float) and wert.is_integer():
        return str(int(wert))
    return str(wert).strip()


def _blatt_finden(namen: list[str], gesucht: str) -> str:
    norm = {n.strip().lower().replace("_", " "): n for n in namen}
    if gesucht not in norm:
        raise ExportFehler(f"Blatt '{gesucht}' nicht gefunden (vorhanden: {', '.join(namen)})")
    return norm[gesucht]


def _lade_tabellen(pfad: Path) -> dict[str, list[list[Any]]]:
    endung = pfad.suffix.lower()
    if endung in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(pfad, read_only=True, data_only=True)
        try:
            return {ws.title: [list(r) for r in ws.iter_rows(max_row=MAX_ZEILEN, values_only=True)]
                    for ws in wb.worksheets}
        finally:
            wb.close()
    if endung == ".xls":
        try:
            import xlrd
        except ImportError:
            raise ExportFehler("Für .xls-Exporte (TestXpert II) wird das Paket xlrd benötigt: "
                               ".venv\\Scripts\\python -m pip install xlrd") from None

        wb = xlrd.open_workbook(str(pfad))
        out: dict[str, list[list[Any]]] = {}
        for sh in wb.sheets():
            rows = []
            for r in range(min(sh.nrows, MAX_ZEILEN)):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate.xldate_as_datetime(cell.value, wb.datemode))
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
            out[sh.name] = rows
        return out
    raise ExportFehler(f"Unbekanntes Dateiformat: {pfad.name}")


def lese_export(pfad: str | Path) -> ZwickExport:
    pfad = Path(pfad)
    try:
        tabellen = _lade_tabellen(pfad)
    except ExportFehler:
        raise
    except Exception as e:  # beschädigte Datei, gesperrt, ...
        raise ExportFehler(f"Datei nicht lesbar: {e}") from e

    namen = list(tabellen)
    param_rows = tabellen[_blatt_finden(namen, PARAMETER_BLATT)]
    daten_rows = tabellen[_blatt_finden(namen, ERGEBNIS_BLATT)]

    parameter: dict[str, str] = {}
    for row in param_rows[:MAX_PARAMETERZEILEN]:
        if not row:
            continue
        stichwort = _text(row[0])
        feld = PARAMETER_STICHWORTE.get(stichwort)
        if feld and feld not in parameter:
            wert = _text(row[2]) if len(row) > 2 else ""
            parameter[feld] = "" if wert == "0" else wert

    if not daten_rows:
        raise ExportFehler("Blatt 'Ergebnisse serie' ist leer")
    kopf = daten_rows[0]
    ueberschriften: list[str] = []
    for zelle in kopf[1:]:
        t = _text(zelle)
        if not t:
            break
        ueberschriften.append(t)
    if not ueberschriften:
        raise ExportFehler("Keine Kennwerte in Zeile 1 gefunden")

    zeilen: list[list[Any]] = []
    bez: list[str] = []
    for row in daten_rows[2:]:
        if not row or _text(row[0]) == "":
            break
        werte = list(row[1:1 + len(ueberschriften)])
        werte += [None] * (len(ueberschriften) - len(werte))
        zeilen.append(werte)
        bez.append(_text(row[0]))
    if not zeilen:
        raise ExportFehler("Keine Messzeilen gefunden (ab Zeile 3, Spalte A)")

    return ZwickExport(pfad, parameter, ueberschriften, zeilen, bez)
