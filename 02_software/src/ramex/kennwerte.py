"""Kennwerte (Spalten der Zwick-Exportdatei) und Prüfmerkmale (was gegen welche Spezifikation geprüft wird).

Ersetzt im VBA: Tools.getKennwerte, Tools.getSpalte und die vielen kopierten Blöcke in
Spezification.SpezifikationsCheck / Tools.MesswerteVorhanden. Alles steht hier genau einmal als Tabelle.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Kennwert:
    key: str                 # interner Name == Datenbankspalte in Messungen_*
    aliase: tuple[str, ...]  # Spaltenüberschriften im Zwick-Export (Groß-/Kleinschreibung zählt!)


# Quelle: Folie 7 "Datenübertragung Zuordnung" + Tools.getKennwerte.
# Abweichung zum VBA: "sMQ"/"s-MQ" -> ZUGFESTIGKEIT_QUER (so steht es in der Doku; das VBA mappt
# fälschlich "sQ"/"s-Q", wodurch Zugfestigkeit quer nie gespeichert wurde). "sQ"/"s-Q" bleiben als Alias.
KENNWERTE: tuple[Kennwert, ...] = (
    Kennwert("BRUCHSPANNUNG_LAENGS", ("s-B", "sB")),
    Kennwert("BRUCHSPANNUNG_QUER", ("s-BQ", "sBQ")),
    Kennwert("ZUGFESTIGKEIT_LAENGS", ("s-M", "sM")),
    Kennwert("ZUGFESTIGKEIT_QUER", ("s-MQ", "sMQ", "s-Q", "sQ")),
    Kennwert("BRUCHDEHNUNG_LAENGS", ("e-B", "eB")),
    Kennwert("BRUCHDEHNUNG_QUER", ("e-BQ", "eBQ")),
    Kennwert("DEHNUNG_BEI_ZUGFESTIGKEIT_LAENGS", ("e-M", "eM")),
    Kennwert("DEHNUNG_BEI_ZUGFESTIGKEIT_QUER", ("e-MQ", "eMQ")),
    Kennwert("EMODUL", ("E-Modul", "Emod")),
    Kennwert("QUERSCHNITT", ("S0", "SO")),
    Kennwert("NEST", ("N-Nr", "Nest-Nr.", "Nest Nr.")),
    Kennwert("HKUGELDRUCK", ("Kugel",)),
    Kennwert("HSHORE", ("Shore",)),
    Kennwert("DICHTE", ("Dichte",)),
    Kennwert("RUECKSTELLVERHALTEN_F4S", ("F(4 s)",)),
    Kennwert("ZUGFESTIGKEIT_RINGE", ("smax", "Fmax")),
    Kennwert("BRUCHDEHNUNG_RINGE", ("eR",)),
    Kennwert("BRUCHSPANNUNG_RINGE", ("sR",)),
    Kennwert("DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE", ("dL bei Fmax",)),
    Kennwert("ZUGSPANNUNG_RINGE_50PROZENT", ("s50",)),
    Kennwert("STRECKSPANNUNG", ("sY", "s-Y", "S-Y")),
    Kennwert("STRECKDEHNUNG", ("eY", "e-Y", "E-Y")),
)

_ALIAS_INDEX: dict[str, str] = {a: k.key for k in KENNWERTE for a in k.aliase}


def kennwert_fuer_ueberschrift(ueberschrift: str) -> str | None:
    """Spaltenüberschrift -> Kennwert-Key (None, wenn die Spalte nicht gespeichert wird)."""
    return _ALIAS_INDEX.get(ueberschrift.strip())


@dataclass(frozen=True)
class Pruefmerkmal:
    """Ein Merkmal, das gegen die Spezifikation geprüft wird.

    spec: Präfix der Spalten in Stamm_Material/Stamm_Teilenummer (Methode, ...MIN, ...MAX, ...SINGLEMIN).
    kennwert: Spalte im Export, aus der die Messwerte kommen.
    kombi_flag / kombi_partner: Ist das Flag in der Materialspezifikation gesetzt, wird die Spalte
        (kennwert oder kombi_partner) mit dem größeren Mittelwert verwendet (VBA: get_Mittelwert_Spalte).
    nur_wenn_vorhanden: Merkmal wird nur geprüft, wenn die Spalte im Export existiert (VBA: Kugel bei gestanzt).
    """
    spec: str
    bezeichnung: str
    kennwert: str
    kombi_flag: str | None = None
    kombi_partner: str | None = None
    nur_wenn_vorhanden: bool = False


_DICHTE = Pruefmerkmal("DICHTE", "Dichte", "DICHTE")
_ZF_L = Pruefmerkmal("ZUGFESTIGKEIT_LAENGS", "Zugfestigkeit längs", "ZUGFESTIGKEIT_LAENGS",
                     "KOMBI_SM_SB_LAENGS", "BRUCHSPANNUNG_LAENGS")
_ZF_Q = Pruefmerkmal("ZUGFESTIGKEIT_QUER", "Zugfestigkeit quer", "ZUGFESTIGKEIT_QUER",
                     "KOMBI_SM_SB_QUER", "BRUCHSPANNUNG_QUER")
_BD_L = Pruefmerkmal("BRUCHDEHNUNG_LAENGS", "Bruchdehnung längs", "BRUCHDEHNUNG_LAENGS",
                     "KOMBI_EM_EB_LAENGS", "DEHNUNG_BEI_ZUGFESTIGKEIT_LAENGS")
_BD_Q = Pruefmerkmal("BRUCHDEHNUNG_QUER", "Bruchdehnung quer", "BRUCHDEHNUNG_QUER",
                     "KOMBI_EM_EB_QUER", "DEHNUNG_BEI_ZUGFESTIGKEIT_QUER")
_SHORE = Pruefmerkmal("SHORE", "Shore-Härte", "HSHORE")
_EMOD = Pruefmerkmal("EMODUL", "E-Modul", "EMODUL")

KUGEL_SPEC = "KUGELDRUCK"

# Prüfprogramme je Prüfkörper/Prüfmethode (Folie 8 "Prüftypen" + VBA SpezifikationsCheck)
MERKMALE_FLACH_GESTANZT: tuple[Pruefmerkmal, ...] = (
    _DICHTE, _ZF_L, _ZF_Q, _BD_L, _BD_Q,
    Pruefmerkmal(KUGEL_SPEC, "Kugel-Härte", "HKUGELDRUCK", nur_wenn_vorhanden=True),
    _SHORE, _EMOD,
)
MERKMALE_SCHLAUCH = MERKMALE_FLACH_GESTANZT
MERKMALE_FLACH_GESPRITZT: tuple[Pruefmerkmal, ...] = (
    _DICHTE, _ZF_L, _ZF_Q, _BD_L, _BD_Q,
    Pruefmerkmal(KUGEL_SPEC, "Kugel-Härte", "HKUGELDRUCK"),
    _SHORE, _EMOD,
    Pruefmerkmal("STRECKSPANNUNG", "Streckspannung", "STRECKSPANNUNG"),
    Pruefmerkmal("STRECKDEHNUNG", "Streckdehnung", "STRECKDEHNUNG"),
    Pruefmerkmal("BRUCHSPANNUNG_MOLDFLON", "Bruchspannung MF", "BRUCHSPANNUNG_LAENGS"),
    Pruefmerkmal("BRUCHDEHNUNG_MOLDFLON", "Bruchdehnung MF", "BRUCHDEHNUNG_LAENGS"),
)
MERKMALE_RUECK: tuple[Pruefmerkmal, ...] = (
    Pruefmerkmal("FORCE4S", "Kraft (4 s)", "RUECKSTELLVERHALTEN_F4S"),
)
MERKMALE_RING: tuple[Pruefmerkmal, ...] = (
    Pruefmerkmal("ZUGFESTIGKEIT_RINGE", "Zugfestigkeit Ringe", "ZUGFESTIGKEIT_RINGE"),
    Pruefmerkmal("BRUCHDEHNUNG_RINGE", "Bruchdehnung Ringe", "BRUCHDEHNUNG_RINGE"),
    Pruefmerkmal("BRUCHSPANNUNG_RINGE", "Bruchspannung Ringe", "BRUCHSPANNUNG_RINGE"),
    Pruefmerkmal("DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE", "Dehnung bei Zugfestigkeit Ringe",
                 "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE"),
    Pruefmerkmal("ZUGSPANNUNG_RINGE_50PROZENT", "Zugspannung Ringe 50 %", "ZUGSPANNUNG_RINGE_50PROZENT"),
)

# Spalten der Spezifikations-Logtabellen (Reihenfolge wie im VBA DB_ToleranzLog)
MATERIAL_SPEC_LOG_GRUPPEN = (
    "DICHTE", "ZUGFESTIGKEIT_QUER", "BRUCHDEHNUNG_QUER", "KUGELDRUCK", "SHORE",
    "ZUGFESTIGKEIT_LAENGS", "BRUCHDEHNUNG_LAENGS", "STRECKSPANNUNG", "STRECKDEHNUNG", "EMODUL",
    "BRUCHSPANNUNG_MOLDFLON", "BRUCHDEHNUNG_MOLDFLON",
)
MATERIAL_KOMBI_FLAGS = ("KOMBI_SM_SB_QUER", "KOMBI_EM_EB_QUER", "KOMBI_SM_SB_LAENGS", "KOMBI_EM_EB_LAENGS")
RING_SPEC_LOG_GRUPPEN = tuple(m.spec for m in MERKMALE_RING)
RUECK_SPEC_LOG_GRUPPEN = ("FORCE4S",)
