"""Alles zu einem Fertigungsauftrag auf einen Blick: Zeitraum, Maschine, Messungen, Zwischenprüfung, Proben/Labor,
Rohrsatz und produzierte Meter. Der Zeitraum steuert die Kurve in der Extruder-Detailansicht.

Quellen (alle bestehend, nur lesend):
  EKTB_Leistungskennwerte.ZeitArchiv   Messzeitpunkte je Auftrag (n.i.O. ja/nein)
  EKTB_Messwerte.Messwerte             Messwerte der Zwischenprüfung je Merkmal
  RX_Probe / RX_Pruefauftrag           Proben mit Auftragsnummer und ihre Laborprüfungen
  RX_RohrEreignis                      Einbau, gemeldete Meter, Ausbau mit Auftragsnummer
"""
from __future__ import annotations

import datetime as dt
from statistics import mean
from typing import Any

from .hallenplan import _datum

RAND = dt.timedelta(minutes=30)          # Vorlauf/Nachlauf um den Auftrag in der Kurve


def _zahl(v: Any) -> float | None:
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def merkmal_statistik(messwerte: list[dict[str, Any]], stamm: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Je Merkmal: Anzahl, Min, Max, Mittel, letzter Wert (Text-Werte wie „X“ zählen nur mit).
    stamm: SAP-Merkmalsnummer -> Merkmal aus EKTB_SPC_Teilenummer (Name und Toleranz)."""
    stamm = stamm or {}
    gruppen: dict[str, list[dict[str, Any]]] = {}
    for m in messwerte:
        gruppen.setdefault(str(m.get("SAP_Merkmal") or "–"), []).append(m)
    out = []
    for merkmal, zeilen in gruppen.items():
        zahlen = [z for z in (_zahl(r.get("Messwert")) for r in zeilen) if z is not None]
        m = stamm.get(merkmal)
        usg, osg = (m.usg, m.osg) if m is not None else (None, None)
        aus = sum(1 for z in zahlen if (usg is not None and z < usg) or (osg is not None and z > osg))
        out.append({"merkmal": m.angabe if m is not None and m.angabe else merkmal, "nr": merkmal, "usg": usg,
                    "osg": osg, "ausserhalb": aus, "anzahl": len(zeilen), "min": min(zahlen) if zahlen else None,
                    "max": max(zahlen) if zahlen else None, "mittel": mean(zahlen) if zahlen else None,
                    "letzter": zeilen[-1].get("Messwert"), "datum": _datum(zeilen[-1].get("Datum"))})
    return out


def auftrag_uebersicht(nr: str, *, repo: Any, stamm: Any, lk: Any = None, rohre: Any = None, mw: Any = None,
                       spc: Any = None, jetzt: dt.datetime | None = None) -> dict[str, Any] | None:
    nr = (nr or "").strip()
    if not nr:
        return None
    jetzt = jetzt or dt.datetime.now()
    messungen = lk.auftrag_messungen(nr) if lk is not None else []
    messwerte = mw.nach_auftrag(nr) if mw is not None else []
    proben = [p for p in repo.suche_proben(text=nr, limit=500) if (p.get("AUFTRAG") or "").strip() == nr]
    for p in proben:
        p["pruefungen"] = repo.pruefauftraege(p["PROBEID"])
    rohr = rohre.ereignisse_auftrag(nr) if rohre is not None else []

    zeiten = [m.datum for m in messungen] + [d for d in (_datum(m.get("Datum")) for m in messwerte) if d] + \
             [p["ERSTELLT_AM"] for p in proben if p.get("ERSTELLT_AM")] + [e["ZEIT"] for e in rohr]
    if not zeiten:
        return None

    # Maschine(n): Maschinennummer aus Leistungskennwerte/Messwerte, Anlage aus Proben/Rohr -> Anlagenkürzel
    nr_zu_anlage = {a.maschinennr: a.key for a in stamm.anlagen() if a.maschinennr}
    anlagen: list[str] = []
    for k in ([nr_zu_anlage.get(m.maschine, "") for m in messungen]
              + [nr_zu_anlage.get(str(m.get("Maschine") or "").strip(), "") for m in messwerte]
              + [p.get("ANLAGE") or "" for p in proben] + [e.get("ANLAGE") or "" for e in rohr]):
        if k and k not in anlagen:
            anlagen.append(k)

    teile = sorted({m.teilenummer for m in messungen if m.teilenummer}
                   | {str(m.get("Teilenummer")) for m in messwerte if m.get("Teilenummer")}
                   | {p["TEILENUMMER"] for p in proben if p.get("TEILENUMMER")})
    # läuft der Auftrag noch? (ein eingebauter Rohrsatz trägt ihn, oder er ist der letzte Eintrag der Maschine)
    laeuft = bool(rohre is not None and any(
        s.get("AUFTRAG") == nr for a in anlagen for s in [rohre.eingebaut_in(a) or {}]))
    von = min(zeiten) - RAND
    bis = jetzt if laeuft else min(max(zeiten) + RAND, jetzt)
    meter = sum(float(e.get("METER") or 0) for e in rohr)
    merkmal_stamm: dict[str, Any] = {}
    for t in teile if spc is not None else []:
        try:
            td = spc.teiledaten(t)
        except Exception:
            td = None
        for m in (td.merkmale if td else []):
            if m.merkmalsnummer:
                merkmal_stamm.setdefault(str(m.merkmalsnummer), m)
    return {
        "nr": nr, "von": von, "bis": bis, "laeuft": laeuft, "anlagen": anlagen, "teile": teile,
        "messungen": messungen, "nio": sum(1 for m in messungen if m.nio.upper() == "NIO"),
        "merkmale": merkmal_statistik(messwerte, merkmal_stamm), "messwerte_anzahl": len(messwerte),
        "proben": proben, "rohr": rohr, "meter": meter,
        "saetze": sorted({e["BEZEICHNUNG"] for e in rohr}),
    }
