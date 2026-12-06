"""Terminprognose: wann wird ein Auftrag fertig?

Leistung je Stunde = Stundenleistung je Kavität × Anzahl Kavitäten (aus "Rohre", z. B. "6-Fach" = 6).
Stundenleistung, in dieser Reihenfolge:
  1. gemessen: letzter Wert des Merkmals "Stundenleistung" in der Messwerterfassung des laufenden Auftrags
  2. von Hand in der Belegung (Feld Stundenleistung je Kavität)
  3. Soll aus den Stammdaten des Teils
Später liefern Sensoren den Wert – dann ändert sich nur die Quelle, nicht die Rechnung.

Je Extruder: laufender FA (Restmenge = Soll − bisher geliefert), danach die geplanten Aufträge in Prio-Reihenfolge,
jeweils mit Rüstzeit dazwischen. Gerechnet wird in Arbeitszeit (Stunden je Tag, Tage je Woche aus ramex.toml).
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from typing import Any


@dataclass
class Prognose:
    fa: str
    anlage: str
    start: dt.datetime | None
    ende: dt.datetime | None
    leistung_h: float | None          # Menge je Stunde (alle Kavitäten)
    quelle: str                       # gemessen | Belegung | Stammdaten | ""
    rest: float | None                # noch zu fertigende Menge
    fehlt: str = ""                   # warum keine Prognose möglich ist
    laeuft: bool = False
    unsicher: str = ""                # Prognose gerechnet, aber mit Annahme (z. B. Ende des laufenden FA unbekannt)

    @property
    def stunden(self) -> float | None:
        return self.rest / self.leistung_h if self.rest is not None and self.leistung_h else None


def kavitaeten(rohre: str | None) -> int | None:
    m = re.search(r"(\d+)\s*-?\s*fach", rohre or "", re.I)
    return int(m.group(1)) if m else None


def plus_arbeitszeit(start: dt.datetime, stunden: float, stunden_pro_tag: float = 24, tage_pro_woche: int = 7,
                     tagesbeginn: float = 0) -> dt.datetime:
    """start + Arbeitsstunden. Gearbeitet wird an den ersten `tage_pro_woche` Wochentagen (Mo = 0), jeweils ab
    `tagesbeginn` Uhr `stunden_pro_tag` Stunden lang. Drei Schichten Mo–Fr = 24 h, 5 Tage, Beginn 6 Uhr:
    Montag 6:00 bis Samstag 6:00."""
    if stunden <= 0:
        return start
    if stunden_pro_tag >= 24 and tage_pro_woche >= 7:
        return start + dt.timedelta(hours=stunden)
    versatz = dt.timedelta(hours=tagesbeginn)
    if versatz:                                   # Arbeitstag beginnt nicht um 0 Uhr: Uhr verschieben
        return plus_arbeitszeit(start - versatz, stunden, stunden_pro_tag, tage_pro_woche) + versatz
    t, rest = start, stunden
    for _ in range(5000):                       # Sicherung gegen Endlosschleife (≈ 13 Jahre)
        tag0 = t.replace(hour=0, minute=0, second=0, microsecond=0)
        ende_tag = tag0 + dt.timedelta(hours=min(stunden_pro_tag, 24))
        if t.weekday() < tage_pro_woche and t < ende_tag:
            frei = (ende_tag - t).total_seconds() / 3600
            if rest <= frei:
                return t + dt.timedelta(hours=rest)
            rest -= frei
        t = tag0 + dt.timedelta(days=1)
    return t


def _zahl(w: Any) -> float | None:
    if w is None:
        return None
    try:
        return float(str(w).strip().replace(",", "."))
    except ValueError:
        return None


def gemessene_stundenleistung(mess: Any, anlage: Any) -> tuple[float, dt.datetime | None] | None:
    """Letzter Wert des Merkmals 'Stundenleistung' im laufenden Auftrag der Messwerterfassung."""
    if mess is None or getattr(mess, "mw", None) is None:
        return None
    try:
        mp = mess.messplatz(anlage.key)
    except Exception:
        return None
    if not mp.aktiv or mp.teil is None:
        return None
    m = next((m for m in mp.teil.merkmale if "stundenleistung" in (m.angabe or "").lower() and m.merkmalsnummer), None)
    if m is None:
        return None
    try:
        zeilen = mess.mw.verlauf(auftrag=mp.auftrag, teilenummer=mp.teilenummer, maschine=anlage.maschinennr,
                                 merkmal=m.merkmalsnummer)
    except Exception:
        return None
    werte = [(z.get("Datum"), z.get("ID") or 0, _zahl(z.get("Messwert"))) for z in zeilen]
    werte = [w for w in werte if w[2] is not None and w[2] > 0]
    if not werte:
        return None
    letzte = max(werte, key=lambda w: (w[0] or dt.datetime.min, w[1]))
    return letzte[2], letzte[0]


def berechnen(*, anlagen: list[Any], belegung: dict[str, Any], auftraege: list[Any], geliefert: dict[str, float],
              soll_aus_ablieferung: dict[str, float], gemessen: dict[str, tuple[float, Any]],
              jetzt: dt.datetime, stunden_pro_tag: float = 24, tage_pro_woche: int = 5,
              ruestzeit_h: float = 2.0, tagesbeginn: float = 0) -> tuple[dict[str, Prognose], dict[str, dt.datetime | None]]:
    """Gibt (Prognose je FA, Extruder frei ab) zurück. `auftraege` sind die offenen Aufträge der Planung
    (mit .extruder, .menge, .teil, .teilenummer, .laeuft_auf) in Prio-Reihenfolge."""
    nach_fa = {a.fa: a for a in auftraege}
    out: dict[str, Prognose] = {}
    frei_ab: dict[str, dt.datetime | None] = {}

    def zeit(start: dt.datetime, h: float) -> dt.datetime:
        return plus_arbeitszeit(start, h, stunden_pro_tag, tage_pro_woche, tagesbeginn)

    for an in anlagen:
        b = belegung.get(an.key)
        t: dt.datetime | None = jetzt
        annahme = ""
        laufende_leistung: tuple[float, str] | None = None
        laufendes_teil = ""
        # ---- laufender Auftrag
        if b is not None and b.fa:
            pa = nach_fa.get(b.fa)
            teil = (pa.teil if pa else {}) or {}
            laufendes_teil = b.teilenummer or (pa.teilenummer if pa else "")
            kav = kavitaeten(b.rohre) or kavitaeten(teil.get("ROHRE")) or 1
            sl, quelle = None, ""
            if an.key in gemessen:
                sl, quelle = gemessen[an.key][0], "gemessen"
            elif b.stundenleistung:
                sl, quelle = b.stundenleistung, "Belegung"
            elif teil.get("STUNDENLEISTUNG"):
                sl, quelle = teil["STUNDENLEISTUNG"], "Stammdaten"
            soll = (pa.menge if pa and pa.menge else None) or soll_aus_ablieferung.get(b.fa)
            rest = max(soll - geliefert.get(b.fa, 0.0), 0.0) if soll else None
            leistung = sl * kav if sl else None
            p = Prognose(b.fa, an.key, None, None, leistung, quelle, rest, laeuft=True)
            if leistung:
                laufende_leistung = (leistung, quelle)
            if rest is None:
                p.fehlt = "Menge des laufenden Auftrags fehlt"
                annahme = f"Ende von FA {b.fa} unbekannt – ab jetzt gerechnet"
            elif not leistung:
                p.fehlt = "Stundenleistung fehlt"
                annahme = f"Ende von FA {b.fa} unbekannt – ab jetzt gerechnet"
            else:
                p.ende = zeit(jetzt, rest / leistung)
                t = p.ende
            out[b.fa] = p
        # ---- geplante Aufträge danach
        for a in auftraege:
            if a.extruder != an.key or a.laeuft_auf or a.fa in out:
                continue
            teil = a.teil or {}
            kav = kavitaeten(teil.get("ROHRE")) or 1
            leistung, quelle = None, ""
            if teil.get("STUNDENLEISTUNG"):
                leistung, quelle = teil["STUNDENLEISTUNG"] * kav, "Stammdaten"
            elif laufende_leistung and a.teilenummer and a.teilenummer == laufendes_teil:
                leistung, quelle = laufende_leistung       # gleiches Teil wie gerade -> gleiche Leistung
            p = Prognose(a.fa, an.key, None, None, leistung, quelle, a.menge, unsicher=annahme)
            if t is None:
                p.fehlt = "vorheriger Auftrag ohne Prognose"
            elif not a.menge:
                p.fehlt, t = "Menge fehlt", None
            elif not leistung:
                p.fehlt, t = "Stundenleistung fehlt (Stammdaten Teil)", None
            else:
                p.start = zeit(t, ruestzeit_h)
                p.ende = zeit(p.start, a.menge / leistung)
                t = p.ende
            out[a.fa] = p
        frei_ab[an.key] = None if annahme and t == jetzt else t
    return out, frei_ab


FENSTER_TAGE = 14     # Zeitleiste in der Planung


def fuer_planung(*, cfg: Any, stamm: Any, belegung: Any, ablieferung: Any, mess: Any, auftraege: list[Any],
                 jetzt: dt.datetime | None = None) -> dict[str, dt.datetime | None]:
    """Prognose an die Aufträge hängen (a.prognose, a.balken) und Hinweise ergänzen. Gibt 'frei ab' je Extruder."""
    from .planung import Hinweis
    jetzt = jetzt or dt.datetime.now()
    anlagen = stamm.anlagen(nur_aktiv=True)
    bel = belegung.alle() if belegung is not None else {}
    geliefert: dict[str, float] = {}
    soll: dict[str, float] = {}
    if ablieferung is not None:
        for r in ablieferung.liste():
            if r["FA"]:
                geliefert[r["FA"]] = geliefert.get(r["FA"], 0.0) + (r["MENGE"] or 0)
                if r["SOLL"]:
                    soll[r["FA"]] = max(soll.get(r["FA"], 0.0), r["SOLL"])
    gemessen = {}
    for a in anlagen:
        g = gemessene_stundenleistung(mess, a) if bel.get(a.key) and bel[a.key].fa else None
        if g:
            gemessen[a.key] = g
    out, frei_ab = berechnen(anlagen=anlagen, belegung=bel, auftraege=[a for a in auftraege if not a.erledigt_am],
                             geliefert=geliefert, soll_aus_ablieferung=soll, gemessen=gemessen, jetzt=jetzt,
                             stunden_pro_tag=cfg.planung_stunden_pro_tag, tage_pro_woche=cfg.planung_tage_pro_woche,
                             ruestzeit_h=cfg.planung_ruestzeit_h, tagesbeginn=cfg.planung_tagesbeginn_h)
    fenster = dt.timedelta(days=FENSTER_TAGE).total_seconds()
    for a in auftraege:
        p = out.get(a.fa)
        a.prognose = p
        a.balken = None
        a.prognose_verfehlt = False
        if p is None or a.erledigt_am:
            continue
        if p.ende:
            start = p.start or jetzt
            links = max((start - jetzt).total_seconds() / fenster * 100, 0)
            rechts = min((p.ende - jetzt).total_seconds() / fenster * 100, 100)
            if rechts > links:
                a.balken = {"links": links, "breite": rechts - links,
                            "termin": ((dt.datetime.combine(a.termin, dt.time(23, 59)) - jetzt).total_seconds()
                                       / fenster * 100) if a.termin else None}
            if p.unsicher:
                a.hinweise.append(Hinweis(f"unsicher: {p.unsicher}", "info"))
            if a.termin and p.ende.date() > a.termin:
                tage = (p.ende.date() - a.termin).days
                a.hinweise.insert(0, Hinweis(f"Prognose: {tage} T nach Termin fertig ({p.ende:%d.%m.})", "err"))
                a.prognose_verfehlt = True
            else:
                a.hinweise.insert(0, Hinweis(f"fertig ca. {p.ende:%d.%m. %H:%M}", "ok"))
        elif p.fehlt:
            a.hinweise.append(Hinweis(f"keine Prognose: {p.fehlt}", "info"))
    return frei_ab
