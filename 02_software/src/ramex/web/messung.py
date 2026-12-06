"""Messwerterfassung im Browser (/messung/<Anlage>) – ersetzt die Maschinen-Exceldateien."""
from __future__ import annotations

import logging
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import RedirectResponse
from markupsafe import Markup

from ..messplatz import Entscheidung, MessService
from ..messwerterfassung import FREIGABE_MASSNAHMEN, LOGIK_MAX_ABWEICHUNG, ZEIT_KOMMENTARE, CpkErgebnis, Eingabe, MessFehler, wert

log = logging.getLogger(__name__)


def eingabe_aus_formular(form: Any) -> Eingabe:
    out: Eingabe = {}
    for k, v in form.multi_items():
        if not k.startswith("w_"):
            continue
        try:
            _, nr, x = k.split("_")
            nr_i, x_i = int(nr), int(x)
        except ValueError:
            continue
        if not (1 <= nr_i <= 30 and 1 <= x_i <= 100):
            continue
        liste = out.setdefault(nr_i, [])
        liste += [""] * (x_i - len(liste))
        liste[x_i - 1] = str(v).strip()[:30]
    return out


def cpk_svg(e: CpkErgebnis) -> Markup:
    """Regelkarte wie im Excel: Mittelwerte je Messfolge, Einzelwerte, OSG/USG und OEG/UEG."""
    if not e.gruppenmittel:
        return Markup("")
    b, h, rl, ro, ru = 560, 200, 44, 12, 24
    werte = [p[1] for p in e.punkte] + e.gruppenmittel
    grenzen = [g for g in (e.usg, e.osg, e.ueg, e.oeg) if g]
    lo = min(werte + grenzen) if e.usg is None else min(e.usg - 0.1, *werte)
    hi = max(werte + grenzen) if e.osg is None else max(e.osg + 0.1, *werte)
    if hi == lo:
        hi += 1
    gruppen = sorted({p[0] for p in e.punkte})
    n = max(len(gruppen), 2)

    def x(i: int) -> float:
        return rl + (b - rl - ro) * i / (n - 1)

    def y(v: float) -> float:
        return ro + (h - ro - ru) * (hi - v) / (hi - lo)

    teile = [f'<svg viewBox="0 0 {b} {h}" class="regelkarte" role="img" aria-label="Regelkarte {e.angabe}">']
    for wert_, name, klasse in ((e.osg, "OSG", "grenze"), (e.usg, "USG", "grenze"),
                                (e.oeg, "OEG", "eingriff"), (e.ueg, "UEG", "eingriff")):
        if wert_:
            teile.append(f'<line x1="{rl}" x2="{b - ro}" y1="{y(wert_):.1f}" y2="{y(wert_):.1f}" class="{klasse}"/>'
                         f'<text x="{rl - 6}" y="{y(wert_) + 4:.1f}" text-anchor="end">{name}</text>')
    index = {g: i for i, g in enumerate(gruppen)}
    for g, v in e.punkte:
        teile.append(f'<circle cx="{x(index[g]):.1f}" cy="{y(v):.1f}" r="2.5" class="punkt-wert"/>')
    pfad = " ".join(f"{'M' if i == 0 else 'L'}{x(i):.1f},{y(m):.1f}" for i, m in enumerate(e.gruppenmittel))
    teile.append(f'<path d="{pfad}" class="mittel"/>')
    teile.append("</svg>")
    return Markup("".join(teile))


def messung_router(mess: MessService, seite: Callable[..., Any], belegung: Any = None, planung: Any = None) -> APIRouter:
    r = APIRouter(prefix="/messung")

    def platz(key: str):
        try:
            return mess.messplatz(key)
        except MessFehler as e:
            raise HTTPException(404, str(e))

    def eingabe_seite(request: Request, key: str, eingabe: Eingabe | None = None, fehler: str | None = None,
                      zellen_nio: set[tuple[int, int]] | None = None):
        mp = platz(key)
        warnungen = []
        if mp.teil:
            formeln = [m.angabe for m in mp.teil.aktive if m.hat_formel]
            if formeln:
                warnungen.append("Formelfelder aus dem Excel werden nicht berechnet: " + ", ".join(formeln))
        return seite(request, "messung.html", mp=mp, eingabe=eingabe or {}, fehler=fehler,
                     verbindung=mess.verfuegbar, warnungen=warnungen, zellen_nio=zellen_nio or set(),
                     cpk_svg=cpk_svg, max_abweichung=LOGIK_MAX_ABWEICHUNG, wertf=wert)

    @r.get("/{key}")
    def messung(request: Request, key: str):
        return eingabe_seite(request, key)

    @r.post("/{key}/pruefen")
    async def pruefen(request: Request, key: str):
        form = await request.form()
        eingabe = eingabe_aus_formular(form)
        stand = int(form.get("stand", "-1") or -1)
        try:
            mp, b = mess.bewerten(key, eingabe, stand)
        except MessFehler as e:
            return eingabe_seite(request, key, eingabe, str(e))
        if b.blockiert:
            return eingabe_seite(request, key, eingabe, b.blockiert, b.vor.zellen_nio)
        if b.entscheidung_noetig:
            return seite(request, "messung_pruefen.html", mp=mp, b=b, eingabe=eingabe, stand=stand,
                         massnahmen=FREIGABE_MASSNAHMEN, zeit_kommentare=ZEIT_KOMMENTARE, fehler=None)
        return uebertragen_und_weiter(request, key, eingabe, stand, Entscheidung())

    def uebertragen_und_weiter(request: Request, key: str, eingabe: Eingabe, stand: int, ent: Entscheidung):
        try:
            erg = mess.uebertragen(key, eingabe, stand, ent, request.cookies.get("ramex_bediener", ""))
        except MessFehler as e:
            try:
                mp, b = mess.bewerten(key, eingabe, stand)
            except MessFehler:
                return eingabe_seite(request, key, eingabe, str(e))
            return seite(request, "messung_pruefen.html", mp=mp, b=b, eingabe=eingabe, stand=stand,
                         massnahmen=FREIGABE_MASSNAHMEN, zeit_kommentare=ZEIT_KOMMENTARE, fehler=str(e))
        code = "verworfen" if erg["verworfen"] else ("uebertragen_nio" if erg.get("nio") else "uebertragen")
        return RedirectResponse(f"/messung/{quote(key)}?m={code}", status_code=303)

    @r.post("/{key}/uebertragen")
    async def uebertragen(request: Request, key: str):
        form = await request.form()
        eingabe = eingabe_aus_formular(form)
        stand = int(form.get("stand", "-1") or -1)
        if form.get("zurueck"):
            return eingabe_seite(request, key, eingabe)
        ent = Entscheidung(freigabe_massnahme=str(form.get("freigabe", "")), nio_aktion=str(form.get("nio", "")),
                           eg_aktion=str(form.get("eg", "")), esp_kommentar=str(form.get("esp", "")),
                           zeit_kommentar=str(form.get("zeit", "")))
        return uebertragen_und_weiter(request, key, eingabe, stand, ent)

    def vorschlag(key: str, mp: Any) -> tuple[dict[str, str], str]:
        """Auftrag/Teil aus der Belegung vorbelegen: läuft dort schon ein anderer FA, diesen; ist der aktuelle FA
        hier schon gestartet, den Folge-FA (Teil aus der Planung)."""
        werte = {"auftrag": "", "teilenummer": mp.teilenummer, "charge": ""}
        if belegung is None:
            return werte, ""
        b = belegung.fuer(mp.anlage.key)
        if b.fa and b.fa != mp.auftrag:
            werte.update(auftrag=b.fa, teilenummer=b.teilenummer or mp.teilenummer)
            return werte, "aus der Belegung (aktueller FA)"
        import re as _re
        folge = next(iter(_re.findall(r"\d{5,}", f"{b.folge_fa} {b.folge_fa_manuell}")), "")
        if folge and folge != mp.auftrag:
            teil = ""
            if planung is not None:
                a = planung.auftrag(folge)
                teil = a.teilenummer if a else ""
            werte.update(auftrag=folge, teilenummer=teil or werte["teilenummer"])
            return werte, "aus der Belegung (Folge-FA)"
        return werte, ""

    @r.get("/{key}/auftrag")
    def auftrag(request: Request, key: str):
        mp = platz(key)
        werte, quelle = vorschlag(key, mp)
        return seite(request, "messung_auftrag.html", mp=mp, teile=mess.teileliste(), fehler=None,
                     werte=werte, warnung_laenge=False, verbindung=mess.verfuegbar, vorschlag=quelle)

    @r.post("/{key}/auftrag")
    async def auftrag_starten(request: Request, key: str):
        form = await request.form()
        werte = {k: str(form.get(k, "")).strip() for k in ("auftrag", "teilenummer", "charge")}
        mp = platz(key)
        if len(werte["auftrag"]) != 7 and not form.get("bestaetigt"):
            return seite(request, "messung_auftrag.html", mp=mp, teile=mess.teileliste(), werte=werte,
                         fehler=None, warnung_laenge=True, verbindung=mess.verfuegbar)
        try:
            mess.auftrag_starten(key, **werte)
        except MessFehler as e:
            return seite(request, "messung_auftrag.html", mp=mp, teile=mess.teileliste(), werte=werte,
                         fehler=str(e), warnung_laenge=False, verbindung=mess.verfuegbar)
        return RedirectResponse(f"/messung/{quote(key)}?m=auftrag_gestartet", status_code=303)

    @r.post("/{key}/beenden")
    def beenden(key: str):
        try:
            mess.auftrag_beenden(key)
        except MessFehler as e:
            raise HTTPException(404, str(e))
        return RedirectResponse(f"/messung/{quote(key)}?m=auftrag_beendet", status_code=303)

    @r.get("/{key}/verlauf")
    def verlauf(request: Request, key: str, merkmal: str = ""):
        try:
            mp, zeilen = mess.verlauf(key, merkmal)
        except MessFehler as e:
            raise HTTPException(404, str(e))
        namen = {m.merkmalsnummer: m.angabe for m in (mp.teil.aktive if mp.teil else [])}
        return seite(request, "messung_verlauf.html", mp=mp, zeilen=zeilen, merkmal=merkmal, namen=namen)

    return r
