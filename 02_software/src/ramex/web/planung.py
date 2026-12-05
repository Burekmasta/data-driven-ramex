"""Auftragsplanung im Browser (/planung): Reihenfolge (Prio-Liste) und je Extruder (Pipeline)."""
from __future__ import annotations

from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import RedirectResponse

from ..config import Konfig
from ..planung import FLAGS, PlanungFehler, PlanungRepo
from ..stammdaten import StammdatenRepo
from .belegung import hallen_reihenfolge

FELDER = ("fa", "teilenummer", "arbeitsplatz", "anlage", "termin", "menge", "werkzeug", "zustaendig", "anmerkung")


def planung_router(cfg: Konfig, planung: PlanungRepo, stamm: StammdatenRepo, belegung: Any,
                   seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter()

    def benutzer(request: Request) -> str:
        return request.cookies.get("ramex_bediener", "")

    def zurueck(text: str, ansicht: str = "") -> RedirectResponse:
        ziel = "/planung" + (f"?ansicht={quote(ansicht)}&" if ansicht else "?")
        return RedirectResponse(ziel + f"m=beleg_ok&t={quote(text)}", status_code=303)

    @r.get("/planung")
    def liste(request: Request, ansicht: str = "prio", erledigte: str = ""):
        auftraege = planung.auftraege(stamm=stamm, belegung=belegung, mit_erledigten=bool(erledigte))
        anlagen = hallen_reihenfolge(stamm.anlagen(nur_aktiv=True))
        gruppen = []
        if ansicht == "extruder":
            for a in anlagen:
                gruppen.append({"anlage": a, "belegung": belegung.fuer(a.key) if belegung else None,
                                "auftraege": [x for x in auftraege if x.extruder == a.key]})
            ohne = [x for x in auftraege if not x.extruder or x.extruder not in {a.key for a in anlagen}]
            if ohne:
                gruppen.append({"anlage": None, "belegung": None, "auftraege": ohne})
        return seite(request, "planung.html", auftraege=auftraege, gruppen=gruppen, ansicht=ansicht,
                     erledigte=erledigte)

    def formular(request: Request, fa: str | None, fehler: str | None = None, werte: dict[str, Any] | None = None):
        a = planung.auftrag(fa, stamm=stamm, belegung=belegung) if fa else None
        if fa and a is None:
            raise HTTPException(404, "Auftrag nicht in der Planung")
        if werte is None:
            werte = {k: "" for k in FELDER} | {k.lower(): False for k in FLAGS}
            if a:
                werte.update(fa=a.fa, teilenummer=a.teilenummer, arbeitsplatz=a.arbeitsplatz, anlage=a.anlage,
                             termin=a.termin.strftime("%Y-%m-%d") if a.termin else "",
                             menge=("%g" % a.menge).replace(".", ",") if a.menge else "", werkzeug=a.werkzeug,
                             zustaendig=a.zustaendig, anmerkung=a.anmerkung,
                             **{k.lower(): v for k, v in a.flags.items()})
        teile = [{"nr": t["TEILENUMMER"], "werkzeug": t.get("WERKZEUG") or "", "extruder": t.get("EXTRUDER") or "",
                  "rohre": t.get("ROHRE") or "", "rohstoff": t.get("MATERIAL") or ""}
                 for t in stamm.teile(nur_aktiv=True, limit=5000)]
        return seite(request, "planung_form.html", a=a, w=werte, fehler=fehler, flags=FLAGS, teile=teile,
                     anlagen=hallen_reihenfolge(stamm.anlagen(nur_aktiv=True)))

    @r.get("/planung/neu")
    def neu(request: Request):
        return formular(request, None)

    @r.get("/planung/{fa}")
    def bearbeiten(request: Request, fa: str):
        return formular(request, fa)

    @r.post("/planung/{fa}")
    async def speichern(request: Request, fa: str):
        f = await request.form()
        w: dict[str, Any] = {k: str(f.get(k, "")) for k in FELDER} | {k.lower(): bool(f.get(k.lower())) for k in FLAGS}
        aktion = str(f.get("aktion", "speichern"))
        try:
            if aktion == "loeschen" and fa != "neu":
                planung.loeschen(fa)
                return zurueck(f"FA {fa} aus der Planung entfernt.")
            if aktion in ("erledigt", "wieder_offen") and fa != "neu":
                planung.erledigen(fa, aktion == "erledigt", benutzer(request))
                return zurueck(f"FA {fa} {'erledigt' if aktion == 'erledigt' else 'wieder offen'}.")
            neu_fa = planung.speichern(w["fa"] or fa, {k: v for k, v in w.items() if k != "fa"}, neu=fa == "neu",
                                       benutzer=benutzer(request), alt_fa=None if fa == "neu" else fa)
            if aktion == "folge" and belegung is not None:
                a = planung.auftrag(neu_fa, stamm=stamm, belegung=belegung)
                if not a or not a.extruder:
                    raise PlanungFehler("Erst einen Extruder oder Arbeitsplatz eintragen")
                belegung.speichern(a.extruder, {"folge_fa": neu_fa}, benutzer=benutzer(request))
                return zurueck(f"FA {neu_fa} ist jetzt Folge-FA auf {a.extruder}.")
        except PlanungFehler as e:
            return formular(request, None if fa == "neu" else fa, fehler=str(e), werte=w)
        return zurueck(f"FA {neu_fa} gespeichert.")

    @r.post("/planung/{fa}/verschieben")
    async def verschieben(request: Request, fa: str):
        f = await request.form()
        try:
            planung.verschieben(fa, -1 if f.get("richtung") == "hoch" else 1)
        except PlanungFehler as e:
            raise HTTPException(404, str(e))
        return RedirectResponse(f"/planung?ansicht={quote(str(f.get('ansicht', 'prio')))}#fa-{quote(fa)}", status_code=303)

    return r
