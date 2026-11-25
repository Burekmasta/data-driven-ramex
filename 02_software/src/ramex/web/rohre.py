"""Bestandsführung Rohrsätze im Browser (/rohre)."""
from __future__ import annotations

import logging
import secrets
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, Depends, Header, HTTPException, Request
from fastapi.responses import RedirectResponse
from pydantic import BaseModel

from ..benachrichtigung import Mailer, Nachricht
from ..config import Konfig
from ..rohre import (AKTIV, ENTSORGT, ENTSORGUNGSGRUENDE, GROESSEN, NEU, ZUSTAENDE, EREIGNIS_TEXT, RohrFehler,
                     RohrRepo)
from ..stammdaten import StammdatenRepo
from .admin import admin_abhaengigkeit

log = logging.getLogger(__name__)

AKTIONEN = {
    "einbauen": "Einbauen", "strahlen_einbauen": "Sandstrahlen & Einbauen", "einlagern": "Einlagern",
    "strahlen_einlagern": "Sandstrahlen & Einlagern", "auftrag": "Neuer Fertigungsauftrag",
    "umbauen": "In anderen Extruder einbauen", "ausbauen": "Ausbauen", "meter": "Meter melden",
    "entsorgen": "Entsorgen", "bemerkung": "Nur Bemerkung speichern",
}

# Maße-Vorschläge je Kavität (VBA Initilize.Werkzeugmaße)
MASSE_VORSCHLAG = {
    "4x": ["31,5x50x1200", "35x50x1450", "35,5x50x1200", "36x50x1200"],
    "6x": [f"{d}x40x" for d in ("7", "7,8", "9,1", "10,3", "12", "12,8", "14,1", "14,3", "14,5", "15", "16", "18",
                                "18,3", "19,3", "19,4", "20", "20,3", "20,5", "21", "21,5", "23,3", "23,6", "23,8",
                                "26", "26,5", "26,8")],
    "10x": ["8x25x1160", "9,7x28x1160", "10x28x1160", "12x28x1160", "13x28x1160", "15x28x1160", "16x28x1160",
            "17x28x1160"],
    "12x": ["8x22x1160"],
}


def aktionen_fuer(satz: dict[str, Any]) -> list[str]:
    """Wie Initilize_cbBearbeiten: welche Aktionen im aktuellen Zustand möglich sind."""
    z = satz["ZUSTAND"]
    if z == ENTSORGT:
        return ["bemerkung"]
    if z == AKTIV:
        return ["meter", "auftrag", "umbauen", "ausbauen", "entsorgen", "bemerkung"]
    einbau = [] if (z == NEU and not satz["SANDSTRAHLUNGEN"]) else ["einbauen"]
    return einbau + ["strahlen_einbauen", "einlagern", "strahlen_einlagern", "entsorgen", "bemerkung"]


class MeterMeldung(BaseModel):
    anlage: str
    meter: float
    quelle: str = "pm_quality_live"


def rohre_router(cfg: Konfig, rohre: RohrRepo, stamm: StammdatenRepo, mailer: Mailer,
                 seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter()
    admin = admin_abhaengigkeit(cfg)

    def anlagen() -> list[Any]:
        return [a for a in stamm.anlagen(nur_aktiv=True)]

    @r.get("/rohre")
    def uebersicht(request: Request, zustand: str = "", groesse: str = "", masse: str = "", ort: str = "",
                   q: str = "", entsorgte: str = ""):
        saetze = rohre.saetze(zustand=zustand, groesse=groesse, masse=masse, ort=ort, suche=q,
                              mit_entsorgten=bool(entsorgte))
        filter_aktiv = any((zustand, groesse, masse, ort, q, entsorgte))
        return seite(request, "rohre.html", saetze=saetze, k=rohre.kennzahlen(), zustaende=ZUSTAENDE,
                     groessen=GROESSEN, typen=rohre.typen(), artikel=rohre.artikel(),
                     f={"zustand": zustand, "groesse": groesse, "masse": masse, "ort": ort, "q": q,
                        "entsorgte": entsorgte}, filter_aktiv=filter_aktiv)

    @r.get("/rohre/neu")
    def neu(request: Request, fehler: str | None = None):
        return seite(request, "rohre_neu.html", groessen=GROESSEN, vorschlag=MASSE_VORSCHLAG, fehler=fehler,
                     typen=rohre.typen(nur_aktiv=True), werte={})

    @r.post("/rohre/neu")
    async def neu_anlegen(request: Request):
        f = await request.form()
        werte = {k: str(f.get(k, "")).strip() for k in ("masse", "groesse", "anzahl", "werkzeugart", "bemerkung")}
        try:
            ids = rohre.anlegen(masse=werte["masse"], groesse=werte["groesse"], anzahl=int(werte["anzahl"] or 0),
                                werkzeugart=werte["werkzeugart"] or "Rohr", bemerkung=werte["bemerkung"],
                                benutzer=request.cookies.get("ramex_bediener", ""))
        except (RohrFehler, ValueError) as e:
            return seite(request, "rohre_neu.html", groessen=GROESSEN, vorschlag=MASSE_VORSCHLAG, fehler=str(e),
                         typen=rohre.typen(nur_aktiv=True), werte=werte)
        ziel = f"/rohre/{ids[0]}" if len(ids) == 1 else f"/rohre?masse={quote(werte['masse'])}&groesse={quote(werte['groesse'])}"
        return RedirectResponse(ziel + ("&" if "?" in ziel else "?") + "m=rohr_angelegt", status_code=303)

    @r.get("/rohre/auswertung")
    def auswertung(request: Request):
        return seite(request, "rohre_auswertung.html", zeilen=rohre.auswertung())

    @r.get("/rohre/typen", dependencies=[Depends(admin)])
    def typen(request: Request):
        return seite(request, "rohre_typen.html", typen=rohre.typen(), erfahrung=rohre.erfahrungswerte())

    @r.post("/rohre/typen/{typ_id}", dependencies=[Depends(admin)])
    async def typ_speichern(request: Request, typ_id: int):
        f = await request.form()
        try:
            rohre.typ_speichern(typ_id, kardex_tablar=str(f.get("tablar", "")),
                                standzeit_meter=f.get("standzeit", ""), max_strahlungen=f.get("max_strahlungen", ""),
                                aktiv=bool(f.get("aktiv")))
        except (RohrFehler, ValueError) as e:
            return seite(request, "rohre_typen.html", typen=rohre.typen(), erfahrung=rohre.erfahrungswerte(),
                         meldung=("err", str(e)))
        return RedirectResponse("/rohre/typen?m=gespeichert", status_code=303)

    @r.post("/rohre/artikel/{artikel_id}")
    async def artikel(request: Request, artikel_id: int):
        f = await request.form()
        try:
            a, unterschritten = rohre.artikel_buchen(artikel_id, int(f.get("delta", 0) or 0))
        except (RohrFehler, ValueError) as e:
            raise HTTPException(404, str(e))
        if unterschritten:   # Sandbearbeitung.Nachbestellen: Mail bei < 5 Säcken
            try:
                mailer.sende(Nachricht(cfg.mail.an("nachbestellen"), f"{a['NAME']} nachbestellen!",
                                       f"<html><body><p style='font-size:24px;font-weight:bold;color:#d70015'>Achtung!</p>"
                                       f"<p>Der Bestand {a['NAME']} ist auf {a['BESTAND']} {a['EINHEIT']} gefallen "
                                       f"(Mindestbestand {a['MINDESTBESTAND']}). Bitte nachbestellen.</p></body></html>"))
            except Exception:
                log.exception("Nachbestell-Mail fehlgeschlagen")
        return RedirectResponse("/rohre#lager", status_code=303)

    @r.get("/rohre/{satz_id}")
    def detail(request: Request, satz_id: int, fehler: str | None = None):
        s = rohre.satz(satz_id)
        if s is None:
            raise HTTPException(404, "Rohrsatz nicht gefunden")
        return seite(request, "rohr.html", s=s, ereignisse=rohre.ereignisse(satz_id), aktionen=aktionen_fuer(s),
                     aktion_text=AKTIONEN, ereignis_text=EREIGNIS_TEXT, anlagen=anlagen(), gruende=ENTSORGUNGSGRUENDE,
                     zustaende=ZUSTAENDE, fehler=fehler)

    @r.post("/rohre/{satz_id}/aktion")
    async def aktion(request: Request, satz_id: int):
        f = await request.form()
        g = {k: str(f.get(k, "")).strip() for k in ("aktion", "anlage", "auftrag", "material", "meter", "grund",
                                                     "tablar", "bemerkung")}
        try:
            text = rohre.aktion(satz_id, g["aktion"], anlage=g["anlage"], auftrag=g["auftrag"],
                                material=g["material"], meter=g["meter"] or None, grund=g["grund"],
                                tablar=g["tablar"], bemerkung=g["bemerkung"],
                                benutzer=request.cookies.get("ramex_bediener", ""))
        except RohrFehler as e:
            return detail(request, satz_id, fehler=str(e))
        log.info("Rohrsatz %s: %s", satz_id, text)
        return RedirectResponse(f"/rohre/{satz_id}?m=rohr_ok&t={quote(text)}", status_code=303)

    @r.post("/rohre/{satz_id}/korrektur", dependencies=[Depends(admin)])
    async def korrektur(request: Request, satz_id: int):
        f = await request.form()
        felder = ("BEZEICHNUNG", "ZUSTAND", "ORT", "ANLAGE", "SANDSTRAHLUNGEN", "METER_GESAMT", "METER_ZYKLUS",
                  "AUFTRAG", "MATERIAL", "BEMERKUNG")
        werte = {k: (str(f.get(k)).strip() or None) for k in felder if k in f}
        try:
            rohre.korrektur(satz_id, werte, benutzer=request.cookies.get("ramex_bediener", "") or "admin")
        except RohrFehler as e:
            return detail(request, satz_id, fehler=str(e))
        return RedirectResponse(f"/rohre/{satz_id}?m=gespeichert", status_code=303)

    # -------------------------------------------------------------- API (PM Quality Live)
    def api_schluessel(x_api_key: str | None = Header(default=None)) -> None:
        if cfg.api_schluessel and not (x_api_key and secrets.compare_digest(x_api_key, cfg.api_schluessel)):
            raise HTTPException(401, "API-Schlüssel fehlt oder ist falsch")

    @r.post("/api/rohre/meter", dependencies=[Depends(api_schluessel)])
    def api_meter(m: MeterMeldung):
        """Produzierte Meter einer Anlage dem eingebauten Rohrsatz gutschreiben (künftig aus PM Quality Live)."""
        try:
            text = rohre.meter_fuer_anlage(m.anlage, m.meter, quelle=m.quelle[:20], benutzer="api")
        except RohrFehler as e:
            raise HTTPException(422, str(e))
        s = rohre.eingebaut_in(m.anlage)
        return {"meldung": text, "satz": s["BEZEICHNUNG"] if s else None,
                "meter_zyklus": s["METER_ZYKLUS"] if s else None,
                "standzeit_prozent": s["standzeit"].prozent if s else None}

    @r.get("/api/rohre", dependencies=[Depends(api_schluessel)])
    def api_liste(zustand: str = ""):
        return [{k: v for k, v in s.items() if k != "standzeit"} | {"standzeit_prozent": s["standzeit"].prozent}
                for s in rohre.saetze(zustand=zustand)]

    return r
