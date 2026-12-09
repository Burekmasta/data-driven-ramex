"""Welche Prüfungen gehören zu einer Probe, und welcher Status folgt aus welcher Prüfung.

Ersetzt im VBA: die Fallunterscheidung über Vorschau.Caption in Tools.Vorschau_Starten und
Spezification.SpezifikationsCheck (FL / FL RI / FL RI RÜ / Moldflon / Schlauch).
"""
from __future__ import annotations

from enum import Enum
from typing import Any, Mapping

from . import kennwerte as kw
from .auswertung import ist_wahr

FLACHZUG = "Flachzug"
RINGZUG = "Ringzug"
RUECK = "Rückstellverhalten"
SCHLAUCHZUG = "Schlauchzug"
PRUEFMETHODEN = (FLACHZUG, RINGZUG, RUECK, SCHLAUCHZUG)     # Prüfmethoden im Zwick-Export

# Eigene Prüfgeräte mit eigenem Label. Die Werte kommen weiterhin über den Flachzug-Export der Zwick;
# das Label kennzeichnet den Prüfkörper für das jeweilige Gerät.
DICHTE = "Dichte"
SHORE = "Shore"
KUGEL = "Kugeldruck"
GERAET_JE_SPEC = {"DICHTE": DICHTE, "SHORE": SHORE, "KUGELDRUCK": KUGEL}   # alle übrigen Grenzwerte -> Flachzug
PRUEFUNGEN = (FLACHZUG, DICHTE, SHORE, KUGEL, RINGZUG, RUECK, SCHLAUCHZUG)  # alles, wofür ein Label gedruckt wird

GESTANZT = "Flachzug gestanzt"
GESPRITZT = "Flachzug gespritzt"

# Statuswerte in Messungen_Material.Status – exakt wie im VBA, weil der DataViewer sie liest
STATUS_FREI = "Frei"
STATUS_GESPERRT = "Gesperrt"
STATUS_FL_IO = "FL IO"
STATUS_FL_RI_IO = "FL RI IO"
STATUS_FL_RUE_IO = "FL RÜ IO"


class AblaufFehler(Exception):
    """Prüfmethode/Prüfkörper/Teilenummer passen nicht zusammen."""


class Ablauf(str, Enum):
    MOLDFLON = "Moldflon (ohne Nester)"
    FLACH_RING_RUECK = "Flach + Ring + Rück"
    FLACH_RING = "Flach + Ring"
    NUR_FLACH = "Nur Flach"
    SCHLAUCH = "Schlauch"

    @property
    def mit_nestern(self) -> bool:
        return self is not Ablauf.MOLDFLON

    @property
    def pruefungen(self) -> tuple[str, ...]:
        return {
            Ablauf.MOLDFLON: (FLACHZUG,),
            Ablauf.FLACH_RING_RUECK: (FLACHZUG, RINGZUG, RUECK),
            Ablauf.FLACH_RING: (FLACHZUG, RINGZUG),
            Ablauf.NUR_FLACH: (FLACHZUG,),
            Ablauf.SCHLAUCH: (SCHLAUCHZUG,),
        }[self]


def bestimme_ablauf(pruefmethode: str, pruefkoerper: str, teil_stamm: Mapping[str, Any] | None) -> Ablauf:
    if pruefmethode not in PRUEFMETHODEN:
        raise AblaufFehler(f"Ungültige Prüfmethode '{pruefmethode}'")
    if pruefkoerper == GESPRITZT:
        if pruefmethode != FLACHZUG:
            raise AblaufFehler(f"Prüfkörper '{GESPRITZT}' nur mit Prüfmethode Flachzug")
        return Ablauf.MOLDFLON
    if teil_stamm is not None:
        kombi_rueck = ist_wahr(teil_stamm.get("KOMBI_FL_RI_RÜ", teil_stamm.get("KOMBI_FL_RI_RUE")))
        if pruefmethode == SCHLAUCHZUG:
            raise AblaufFehler("Schlauchzug ist für Teilenummern mit Kombi-Prüfung nicht vorgesehen")
        if pruefmethode == RUECK and not kombi_rueck:
            raise AblaufFehler("Rückstellverhalten ist für diese Teilenummer nicht vorgesehen (nur FL + RI)")
        return Ablauf.FLACH_RING_RUECK if kombi_rueck else Ablauf.FLACH_RING
    if pruefmethode in (RINGZUG, RUECK):
        raise AblaufFehler(f"{pruefmethode} nur für Teilenummern aus Stamm_Teilenummer möglich")
    return Ablauf.SCHLAUCH if pruefmethode == SCHLAUCHZUG else Ablauf.NUR_FLACH


def merkmale_fuer(pruefmethode: str, pruefkoerper: str) -> tuple[kw.Pruefmerkmal, ...]:
    if pruefmethode == RINGZUG:
        return kw.MERKMALE_RING
    if pruefmethode == RUECK:
        return kw.MERKMALE_RUECK
    if pruefmethode == SCHLAUCHZUG:
        return kw.MERKMALE_SCHLAUCH
    if pruefkoerper == GESPRITZT:
        return kw.MERKMALE_FLACH_GESPRITZT
    if pruefkoerper == GESTANZT:
        return kw.MERKMALE_FLACH_GESTANZT
    # VBA hat bei unbekanntem Prüfkörper still gar nichts geprüft und freigegeben.
    raise AblaufFehler(f"Unbekannter Prüfkörper '{pruefkoerper}' für Flachzug")


def status_nach_pruefung(ablauf: Ablauf, pruefmethode: str, ring_vorhanden: bool, rueck_vorhanden: bool) -> str:
    """Status aller Zeilen der Probe in Messungen_Material (gesperrte Nester werden danach separat gesetzt)."""
    if ablauf is Ablauf.FLACH_RING_RUECK:
        if pruefmethode == FLACHZUG:
            return STATUS_FL_IO
        if pruefmethode == RINGZUG:
            return STATUS_FREI if rueck_vorhanden else STATUS_FL_RI_IO
        return STATUS_FREI if ring_vorhanden else STATUS_FL_RUE_IO
    if ablauf is Ablauf.FLACH_RING:
        return STATUS_FL_IO if pruefmethode == FLACHZUG else STATUS_FREI
    return STATUS_FREI


def geraet_fuer_spec(spec: str) -> str:
    """Grenzwert-Spalte in Stamm_Material -> Prüfung (Label), z. B. DICHTE -> Dichte, ZUGFESTIGKEIT_LAENGS -> Flachzug."""
    return GERAET_JE_SPEC.get(spec.upper(), FLACHZUG)


def pruefungen_aus_material(material_spec: Mapping[str, Any]) -> list[str]:
    """Wo in Stamm_Material ein Grenzwert (Auswertemethode) steht, ist die zugehörige Prüfung nötig."""
    from .auswertung import grenzwerte
    noetig = {geraet_fuer_spec(g) for g in kw.MATERIAL_SPEC_LOG_GRUPPEN if grenzwerte(material_spec, g).aktiv}
    return [p for p in PRUEFUNGEN if p in noetig]


def pruefplan_neue_probe(material_spec: Mapping[str, Any] | None, teil_stamm: Mapping[str, Any] | None,
                         ersatz: list[str] | tuple[str, ...] = ()) -> list[str]:
    """Prüfaufträge (= Labels) für eine neue Probe, wie im alten System aus den Stammdaten:
    Grenzwerte in Stamm_Material (je Material/Verfahren) bestimmen die Prüfungen, Stamm_Teilenummer
    ergänzt Ring/Rück. Fehlt das Material in Stamm_Material: `ersatz` (Einstellung am Extruder) bzw. Flachzug."""
    plan = pruefungen_aus_material(material_spec) if material_spec is not None else []
    if not plan:
        plan = list(ersatz) or [FLACHZUG]
    plan = list(dict.fromkeys(plan))
    if teil_stamm is not None and FLACHZUG in plan:
        plan.append(RINGZUG)
        if ist_wahr(teil_stamm.get("KOMBI_FL_RI_RÜ", teil_stamm.get("KOMBI_FL_RI_RUE"))):
            plan.append(RUECK)
    return list(dict.fromkeys(plan))
