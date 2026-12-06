"""Ablieferungen im Browser (/ablieferung): erfassen und auswerten (Ausschuss, Rohstoff, je Auftrag)."""
from __future__ import annotations

import datetime as dt
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import RedirectResponse

from ..ablieferung import ZAHLEN, AblieferungFehler, AblieferungRepo
from ..config import Konfig
from ..stammdaten import StammdatenRepo
from .belegung import hallen_reihenfolge

ZEITRAEUME = {"30": ("30 Tage", 30), "90": ("90 Tage", 90), "365": ("12 Monate", 365), "alle": ("Alles", None)}
FELDER = ("datum", "name", "teilenummer", "fa", "anlage", "rohstoff", "bemerkung", *[z.lower() for z in ZAHLEN])


def _fmt(x: Any) -> str:
    if x is None:
        return ""
    return ("%g" % x).replace(".", ",") if isinstance(x, float) else str(x)


def ablieferung_router(cfg: Konfig, ab: AblieferungRepo, stamm: StammdatenRepo, planung: Any,
                       seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter()

    @r.get("/ablieferung")
    def uebersicht(request: Request, zeitraum: str = "90", anlage: str = "", q: str = ""):
        zeitraum = zeitraum if zeitraum in ZEITRAEUME else "90"
        tage = ZEITRAEUME[zeitraum][1]
        von = dt.date.today() - dt.timedelta(days=tage) if tage else None
        f = {"von": von, "anlage": anlage, "suche": q}
        from ..ablieferung import position
        return seite(request, "ablieferung.html", a=ab.auswertung(**f), liste=[position(r) for r in ab.liste(**f, limit=80)],
                     zeitraum=zeitraum, zeitraeume=ZEITRAEUME, anlage=anlage, q=q,
                     anlagen=hallen_reihenfolge(stamm.anlagen(nur_aktiv=True)))

    def formular(request: Request, ab_id: int | None, fehler: str | None = None, werte: dict[str, Any] | None = None,
                 fa: str = ""):
        e = ab.eintrag(ab_id) if ab_id else None
        if ab_id and e is None:
            raise HTTPException(404, "Ablieferung nicht gefunden")
        auftrag = None
        if werte is None:
            werte = {k: "" for k in FELDER} | {"teillieferung": False, "abschliessen": True}
            if e:
                werte.update({k: _fmt(e[k.upper()]) for k in FELDER if k != "datum"},
                             datum=e["DATUM"].isoformat() if e["DATUM"] else "", teillieferung=e["TEILLIEFERUNG"],
                             abschliessen=False)
            else:
                werte["datum"] = dt.date.today().isoformat()
                werte["name"] = request.cookies.get("ramex_bediener", "")
                if fa and planung is not None:
                    auftrag = planung.auftrag(fa, stamm=stamm)
                    werte["fa"] = fa
                    if auftrag:
                        werte.update(teilenummer=auftrag.teilenummer, anlage=auftrag.extruder,
                                     soll=_fmt(auftrag.menge), rohstoff=auftrag.teil.get("MATERIAL") or "")
        bisher = ab.fuer_fa(werte["fa"]) if werte.get("fa") else []
        teile = [{"nr": t["TEILENUMMER"], "rohstoff": t.get("MATERIAL") or ""} for t in stamm.teile(nur_aktiv=True, limit=5000)]
        return seite(request, "ablieferung_form.html", e=e, w=werte, fehler=fehler, bisher=bisher, teile=teile,
                     anlagen=hallen_reihenfolge(stamm.anlagen(nur_aktiv=True)), planung_aktiv=planung is not None)

    @r.get("/ablieferung/neu")
    def neu(request: Request, fa: str = ""):
        return formular(request, None, fa=fa.strip())

    @r.get("/ablieferung/{ab_id}")
    def bearbeiten(request: Request, ab_id: int):
        return formular(request, ab_id)

    @r.post("/ablieferung/{ab_id}")
    async def speichern(request: Request, ab_id: str):
        f = await request.form()
        w: dict[str, Any] = {k: str(f.get(k, "")) for k in FELDER}
        w["teillieferung"], w["abschliessen"] = bool(f.get("teillieferung")), bool(f.get("abschliessen"))
        eid = None if ab_id == "neu" else int(ab_id)
        if f.get("aktion") == "loeschen" and eid:
            ab.loeschen(eid)
            return RedirectResponse(f"/ablieferung?m=beleg_ok&t={quote('Ablieferung gelöscht.')}", status_code=303)
        try:
            ab.speichern(eid, w, benutzer=request.cookies.get("ramex_bediener", ""))
        except AblieferungFehler as e:
            return formular(request, eid, fehler=str(e), werte=w)
        text = "Ablieferung gespeichert."
        if planung is not None and w["fa"] and w["abschliessen"] and not w["teillieferung"]:
            if planung.auftrag(w["fa"].strip()):
                planung.erledigen(w["fa"].strip(), True, request.cookies.get("ramex_bediener", ""))
                text += f" FA {w['fa'].strip()} in der Planung abgeschlossen."
        return RedirectResponse(f"/ablieferung?m=beleg_ok&t={quote(text)}", status_code=303)

    return r
