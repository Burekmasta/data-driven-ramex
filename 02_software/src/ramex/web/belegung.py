"""Extruderbelegung im Browser (/belegung): Übersicht wie das Excel-Blatt, je Extruder bearbeiten."""
from __future__ import annotations

from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import RedirectResponse

from ..belegung import BELEGUNG_FELDER, STATUS_STANDARD, BelegungFehler, BelegungRepo
from ..config import Konfig
from ..stammdaten import StammdatenRepo


def hallen_reihenfolge(anlagen: list[Any]) -> list[Any]:
    """Wie im Hallenplan: von oben nach unten (Reihen à ~100 px), in der Reihe von links nach rechts."""
    return sorted(anlagen, key=lambda a: (a.pos_y is None, round((a.pos_y or 0) / 100), a.pos_x or 0, a.key))


def belegung_router(cfg: Konfig, belegung: BelegungRepo, stamm: StammdatenRepo,
                    seite: Callable[..., Any], planung: Any = None) -> APIRouter:
    r = APIRouter()
    status_liste = cfg.belegung_status or STATUS_STANDARD

    @r.get("/belegung")
    def uebersicht(request: Request, bereich: int | None = None):
        anlagen = [a for a in stamm.anlagen(nur_aktiv=True) if bereich is None or a.bereich_id == bereich]
        bel = belegung.alle()
        geplant: dict[str, list[Any]] = {}
        if planung is not None:
            for x in planung.auftraege(stamm=stamm, belegung=belegung):
                if x.extruder and not x.laeuft_auf:
                    geplant.setdefault(x.extruder, []).append(x)
        return seite(request, "belegung.html", anlagen=hallen_reihenfolge(anlagen), bel=bel, geplant=geplant,
                     planung_aktiv=planung is not None,
                     bereiche=stamm.bereiche(nur_aktiv=True), bereich=bereich)

    def formular(request: Request, key: str, fehler: str | None = None, werte: dict[str, Any] | None = None):
        a = stamm.anlage(key)
        if a is None:
            raise HTTPException(404, "Anlage nicht gefunden")
        b = belegung.fuer(a.key)
        w = werte or {f: getattr(b, f) for f in BELEGUNG_FELDER}
        teile = [{"nr": t["TEILENUMMER"], "rohstoff": t.get("MATERIAL") or "", "rohre": t.get("ROHRE") or "",
                  "werkzeug": t.get("WERKZEUG") or "", "extruder": t.get("EXTRUDER") or "", "kunde": t.get("KUNDE") or ""}
                 for t in stamm.teile(nur_aktiv=True, limit=5000)]
        return seite(request, "belegung_form.html", a=a, b=b, w=w, fehler=fehler, status_liste=status_liste, teile=teile,
                     verlauf=belegung.verlauf(a.key), zurueck=request.query_params.get("zurueck", "/belegung"))

    @r.get("/belegung/{key}")
    def bearbeiten(request: Request, key: str):
        return formular(request, key)

    @r.post("/belegung/{key}")
    async def speichern(request: Request, key: str):
        f = await request.form()
        w = {k: str(f.get(k, "")) for k in BELEGUNG_FELDER}
        ziel = str(f.get("zurueck", "")) or "/belegung"
        if not ziel.startswith("/"):
            ziel = "/belegung"
        if stamm.anlage(key) is None:
            raise HTTPException(404, "Anlage nicht gefunden")
        try:
            geaendert = belegung.speichern(key, w, benutzer=request.cookies.get("ramex_bediener", ""))
        except BelegungFehler as e:
            return formular(request, key, fehler=str(e), werte=w)
        text = f"{key}: Belegung gespeichert." if geaendert else f"{key}: keine Änderung."
        return RedirectResponse(ziel + ("&" if "?" in ziel else "?") + f"m=beleg_ok&t={quote(text)}", status_code=303)

    return r
