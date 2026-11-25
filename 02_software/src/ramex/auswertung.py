"""Spezifikationsprüfung – reine Logik, ohne Datenbank und ohne Excel.

Ersetzt im VBA: Spezification.MethodenAuswahl, get_Mittelwert_Spalte, NIOString und
Tools.MesswerteVorhanden(Loop). Auswertemethoden laut Folie 9:

  M1   Mittelwert der ganzen Spalte                         -> sperrt komplette Messreihe
  MN2  Mittelwert je Nest gegen Min/Max                     -> sperrt Nest
  MN3  wie MN2 + jeder Einzelwert >= SingleMin              -> sperrt Nest
  MN4  jeder Einzelwert gegen Min/Max                       -> sperrt Nest
  MN5  1. Messwert je Nest gegen Min/Max (Dichte, Härte)     -> sperrt Nest
  MN6  Mittelwert der ersten 2 Werte je Nest                -> sperrt Nest
  M7   Mittelwert der ersten 3 Werte der Spalte             -> sperrt komplette Messreihe
  None / leer: keine Prüfung
"""
from __future__ import annotations

from dataclasses import dataclass, field
from statistics import mean
from typing import Any, Iterable, Mapping

from .kennwerte import Pruefmerkmal
from .zwick import ZwickExport, zahl

METHODEN = {"M1", "MN2", "MN3", "MN4", "MN5", "MN6", "M7"}
NEST_METHODEN = {"MN2", "MN3", "MN4", "MN5", "MN6"}


class SpezFehler(Exception):
    """Spezifikation in der Datenbank ist unvollständig oder widersprüchlich."""


def ist_wahr(wert: Any) -> bool:
    if isinstance(wert, bool):
        return wert
    if wert is None:
        return False
    return str(wert).strip().lower() in {"1", "true", "wahr", "ja", "-1"}


@dataclass(frozen=True)
class Grenzwerte:
    methode: str            # "" = keine Prüfung
    min: float | None
    max: float | None
    single_min: float | None

    @property
    def aktiv(self) -> bool:
        return self.methode != ""


def _feld(spec: Mapping[str, Any], *namen: str) -> Any:
    # Spaltennamen case-insensitiv, außerdem Tippfehler-Varianten aus der echten DB
    # (z. B. BRUCHDEHNUNG_LAENGSSMIN, ZUGSPANNUNG_RINGE_50PROZENTSMIN laut VBA-Kommentaren)
    lower = {k.lower(): v for k, v in spec.items()}
    for n in namen:
        if n.lower() in lower:
            return lower[n.lower()]
    return None


def grenzwerte(spec: Mapping[str, Any], prefix: str) -> Grenzwerte:
    roh = _feld(spec, prefix)
    methode = "" if roh is None else str(roh).strip()
    if methode.lower() == "none":
        methode = ""
    if methode and methode not in METHODEN:
        raise SpezFehler(f"Unbekannte Auswertemethode '{methode}' bei {prefix}")
    return Grenzwerte(
        methode=methode,
        min=zahl(_feld(spec, prefix + "MIN", prefix + "SMIN")),
        max=zahl(_feld(spec, prefix + "MAX")),
        single_min=zahl(_feld(spec, prefix + "SINGLEMIN")),
    )


def spec_rohwerte(spec: Mapping[str, Any], prefix: str) -> dict[str, str]:
    """Die 4 Spezifikationswerte als Text – für MaterialSpecLog/TeilenummerSpecLog."""
    def t(v: Any) -> str:
        return "" if v is None else str(v)
    return {
        prefix: t(_feld(spec, prefix)),
        prefix + "MIN": t(_feld(spec, prefix + "MIN", prefix + "SMIN")),
        prefix + "MAX": t(_feld(spec, prefix + "MAX")),
        prefix + "SINGLEMIN": t(_feld(spec, prefix + "SINGLEMIN")),
    }


# ---------------------------------------------------------------------------
# Nester
# ---------------------------------------------------------------------------

def nestgruppen(nester: list[int]) -> list[tuple[int, list[int]]]:
    """Aufeinanderfolgende Zeilen mit gleicher Nestnummer -> (nest, [zeilenindizes]).

    Abweichung VBA: dort wurde stur "erste Zeile des Nests + 2" angenommen (immer 3 Proben).
    Hier zählt die tatsächliche Nestspalte, auch bei 2 oder 4 Proben je Nest.
    """
    gruppen: list[tuple[int, list[int]]] = []
    for i, n in enumerate(nester):
        if gruppen and gruppen[-1][0] == n:
            gruppen[-1][1].append(i)
        else:
            gruppen.append((n, [i]))
    return gruppen


def _ausserhalb(w: float, g: Grenzwerte) -> bool:
    # Fehlende Grenze = keine Grenze (VBA wäre hier mit Laufzeitfehler abgebrochen)
    return (g.min is not None and w < g.min) or (g.max is not None and w > g.max)


# ---------------------------------------------------------------------------
# Ergebnis
# ---------------------------------------------------------------------------

@dataclass
class MerkmalErgebnis:
    merkmal: Pruefmerkmal
    grenz: Grenzwerte
    kennwert: str                    # tatsächlich verwendete Spalte (bei KOMBI evtl. Partner)
    nio: bool = False
    gesperrte_nester: set[int] = field(default_factory=set)
    nio_zeilen: set[int] = field(default_factory=set)
    befunde: list[str] = field(default_factory=list)


@dataclass
class Auswertung:
    ergebnisse: list[MerkmalErgebnis]
    reihe_gesperrt: bool = False      # M1/M7 n.i.O. -> ganze Messreihe

    @property
    def nio(self) -> bool:
        return any(e.nio for e in self.ergebnisse)

    @property
    def gesperrte_nester(self) -> set[int]:
        s: set[int] = set()
        for e in self.ergebnisse:
            s |= e.gesperrte_nester
        return s

    def nio_zelle(self, zeile: int, kennwert: str) -> bool:
        return any(e.nio and e.kennwert == kennwert and zeile in e.nio_zeilen for e in self.ergebnisse)

    def nio_text(self) -> str:
        """Nur die n.i.O.-Merkmale (VBA NIOString listete alle geprüften Merkmale auf)."""
        zeilen = []
        for e in self.ergebnisse:
            if e.nio:
                g = e.grenz
                grenzen = " | ".join(f"{n} {_fmt(w)}" for n, w in (("Min", g.min), ("Max", g.max),
                                                                    ("SingleMin", g.single_min)) if w is not None)
                zeilen.append(f"{e.merkmal.bezeichnung} [{g.methode}] {grenzen}: " + "; ".join(e.befunde))
        return "\n".join(zeilen)


# ---------------------------------------------------------------------------
# Spaltenwahl (KOMBI-Flags)
# ---------------------------------------------------------------------------

def _spaltenmittel(export: ZwickExport, kennwert: str) -> float | None:
    w = export.werte(kennwert)
    if w is None:
        return None
    vals = [x for x in w if x is not None]
    return mean(vals) if vals else None


def waehle_kennwert(export: ZwickExport, m: Pruefmerkmal, spec: Mapping[str, Any]) -> str:
    """VBA get_Mittelwert_Spalte: bei gesetztem KOMBI-Flag die Spalte mit dem größeren Mittelwert."""
    if m.kombi_flag and m.kombi_partner and ist_wahr(_feld(spec, m.kombi_flag)):
        a = _spaltenmittel(export, m.kennwert)
        b = _spaltenmittel(export, m.kombi_partner)
        if b is not None and (a is None or b >= a):
            return m.kombi_partner
    return m.kennwert


# ---------------------------------------------------------------------------
# Vollständigkeitsprüfung (vor der Auswertung)
# ---------------------------------------------------------------------------

def _zeilen_fuer_methode(methode: str, anzahl: int, nester: list[int] | None) -> list[int]:
    if methode in {"M1", "MN2", "MN3", "MN4"}:
        return list(range(anzahl))
    if methode == "M7":
        return [0, 1, 2]  # Index >= anzahl gilt als fehlend
    if nester is None:
        return []
    if methode == "MN5":
        return [zeilen[0] for _, zeilen in nestgruppen(nester)]
    if methode == "MN6":
        out: list[int] = []
        for _, zeilen in nestgruppen(nester):
            out += zeilen[:2] if len(zeilen) >= 2 else [-1]  # -1 = zweiter Wert fehlt
        return out
    return []


def fehlende_messwerte(export: ZwickExport, merkmale: Iterable[Pruefmerkmal],
                       spec: Mapping[str, Any], nester: list[int] | None) -> list[Pruefmerkmal]:
    """Merkmale, die laut Spezifikation geprüft werden müssen, aber im Export fehlen/unvollständig sind."""
    fehlend: list[Pruefmerkmal] = []
    for m in merkmale:
        g = grenzwerte(spec, m.spec)
        if not g.aktiv:
            continue
        # nur_wenn_vorhanden gilt nur für die Auswertung: gefordert ist gefordert (wie VBA MesswerteVorhanden)
        if g.methode in NEST_METHODEN and nester is None:
            raise SpezFehler(f"{m.bezeichnung}: Methode {g.methode} braucht eine Nestspalte")
        benoetigt = [m.kennwert]
        if m.kombi_flag and m.kombi_partner and ist_wahr(_feld(spec, m.kombi_flag)):
            benoetigt.append(m.kombi_partner)
        for kw in benoetigt:
            werte = export.werte(kw)
            if werte is None:
                fehlend.append(m)
                break
            idx = _zeilen_fuer_methode(g.methode, len(werte), nester)
            if any(i < 0 or i >= len(werte) or werte[i] is None for i in idx):
                fehlend.append(m)
                break
    return fehlend


# ---------------------------------------------------------------------------
# Auswertung
# ---------------------------------------------------------------------------

def _fmt(x: float) -> str:
    return f"{x:.3f}".rstrip("0").rstrip(".")


def pruefe_merkmal(export: ZwickExport, m: Pruefmerkmal, spec: Mapping[str, Any],
                   nester: list[int] | None) -> MerkmalErgebnis | None:
    g = grenzwerte(spec, m.spec)
    if not g.aktiv:
        return None
    kennwert = waehle_kennwert(export, m, spec)
    werte = export.werte(kennwert)
    if werte is None:
        if m.nur_wenn_vorhanden or m.spec == "KUGELDRUCK":
            return None  # fehlende Kugel wurde vorher per Kommentar akzeptiert
        raise SpezFehler(f"{m.bezeichnung}: Spalte fehlt im Export")
    erg = MerkmalErgebnis(m, g, kennwert)
    alle = list(range(len(werte)))

    def reihe(idx: list[int], text: str) -> None:
        vals = [werte[i] for i in idx if werte[i] is not None]
        if not vals:
            return
        mw = mean(vals)
        if _ausserhalb(mw, g):
            erg.nio = True
            erg.nio_zeilen.update(alle)
            erg.befunde.append(f"{text} Mittelwert {_fmt(mw)}")

    if g.methode == "M1":
        reihe(alle, "Messreihe")
    elif g.methode == "M7":
        reihe(alle[:3], "Messreihe (erste 3)")
    else:
        if nester is None:
            raise SpezFehler(f"{m.bezeichnung}: Methode {g.methode} braucht eine Nestspalte")
        for nest, zeilen in nestgruppen(nester):
            vals = [(i, werte[i]) for i in zeilen if werte[i] is not None]
            if not vals:
                continue
            fehler: list[str] = []
            if g.methode in ("MN2", "MN3"):
                mw = mean(v for _, v in vals)
                if _ausserhalb(mw, g):
                    fehler.append(f"Mittelwert {_fmt(mw)}")
                if g.methode == "MN3" and g.single_min is not None:
                    fehler += [f"Einzelwert {_fmt(v)} < SingleMin" for _, v in vals if v < g.single_min]
            elif g.methode == "MN4":
                fehler += [f"Einzelwert {_fmt(v)}" for _, v in vals if _ausserhalb(v, g)]
            elif g.methode == "MN5":
                v = werte[zeilen[0]]
                if v is not None and _ausserhalb(v, g):
                    fehler.append(f"Messwert {_fmt(v)}")
            elif g.methode == "MN6":
                v2 = [werte[i] for i in zeilen[:2] if werte[i] is not None]
                if v2 and _ausserhalb(mean(v2), g):
                    fehler.append(f"Mittelwert(2) {_fmt(mean(v2))}")
            if fehler:
                erg.nio = True
                erg.gesperrte_nester.add(nest)
                erg.nio_zeilen.update(zeilen)
                erg.befunde.append(f"Nest {nest}: " + ", ".join(fehler))
    return erg


def werte_aus(export: ZwickExport, merkmale: Iterable[Pruefmerkmal], spec: Mapping[str, Any],
              nester: list[int] | None) -> Auswertung:
    ergebnisse = [e for m in merkmale if (e := pruefe_merkmal(export, m, spec, nester)) is not None]
    aus = Auswertung(ergebnisse)
    reihe_nio = any(e.nio and e.grenz.methode in ("M1", "M7") for e in ergebnisse)
    if reihe_nio:
        aus.reihe_gesperrt = True
        # Abweichung VBA: dort wurde bei M1/M7 im Nest-Modus kein Nest gesperrt -> Status blieb "Frei".
        if nester is not None:
            for e in ergebnisse:
                if e.nio and e.grenz.methode in ("M1", "M7"):
                    e.gesperrte_nester.update(set(nester))
    return aus
