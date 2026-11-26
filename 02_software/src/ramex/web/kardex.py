"""Kardex im Browser (/rohre/kardex): alle Tablare auf einen Blick, Tablar antippen, Fach antippen, fertig.

Für das iPad am Kardex gebaut: große Tippflächen, je Fach ein Dialog mit genau den Aktionen, die dort passen.
"""
from __future__ import annotations

from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, Depends, HTTPException, Request
from fastapi.responses import RedirectResponse

from ..config import Konfig
from ..kardex import KardexRepo
from ..rohre import ZUSTAENDE, RohrFehler, RohrRepo
from ..stammdaten import StammdatenRepo
from .admin import admin_abhaengigkeit
from .rohre import aktionen_fuer


def kardex_router(cfg: Konfig, rohre: RohrRepo, stamm: StammdatenRepo, seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter()
    kardex = KardexRepo(rohre)
    admin = admin_abhaengigkeit(cfg)

    def zurueck(ziel: str, text: str, ok: bool = True, **extra: Any) -> RedirectResponse:
        q = "".join(f"&{k}={quote(str(v))}" for k, v in extra.items() if v not in (None, ""))
        return RedirectResponse(f"{ziel}?m={'rohr_ok' if ok else 'rohr_err'}&t={quote(text)}{q}", status_code=303)

    @r.get("/rohre/kardex")
    def uebersicht(request: Request):
        tablare = kardex.tablare()
        return seite(request, "kardex.html", tablare=tablare, k=kardex.kennzahlen(tablare),
                     einlagern=kardex.zum_einlagern(tablare), ohne_tablar=kardex.ohne_tablar(), zustaende=ZUSTAENDE)

    @r.post("/rohre/kardex/einlagern")
    async def einlagern_vorschlag(request: Request):
        """Ein Tipp in „Zum Einlagern“: Satz in das vorgeschlagene Fach legen."""
        f = await request.form()
        try:
            tid, fach = int(f["tablar_id"]), f.get("fach")
            text = kardex.einlagern(int(f["satz_id"]), tid, fach, benutzer=request.cookies.get("ramex_bediener", ""))
        except (RohrFehler, KeyError, ValueError) as e:
            return zurueck("/rohre/kardex", str(e) or "Eingabe unvollständig", ok=False)
        return zurueck(f"/rohre/kardex/{tid}", text, neu=fach)

    @r.post("/rohre/kardex/aus-bestand", dependencies=[Depends(admin)])
    def aus_bestand():
        b = kardex.aus_bestand_anlegen()
        return zurueck("/rohre/kardex", f"{b['tablare']} Tablare angelegt, {b['zugeordnet']} Sätze zugeordnet "
                                        "(Fach bitte beim nächsten Griff ins Tablar bestätigen).")

    @r.get("/rohre/kardex/neu", dependencies=[Depends(admin)])
    def neu(request: Request):
        return seite(request, "kardex_form.html", t={"FAECHER": 8}, typen=rohre.typen(nur_aktiv=True))

    @r.get("/rohre/kardex/{tablar_id}/bearbeiten", dependencies=[Depends(admin)])
    def bearbeiten(request: Request, tablar_id: int):
        t = kardex.tablar(tablar_id)
        if t is None:
            raise HTTPException(404, "Tablar nicht gefunden")
        return seite(request, "kardex_form.html", t=t, typen=rohre.typen(nur_aktiv=True))

    @r.post("/rohre/kardex/speichern", dependencies=[Depends(admin)])
    async def speichern(request: Request):
        f = await request.form()
        tid = int(f["id"]) if str(f.get("id", "")).strip() else None
        try:
            tid = kardex.speichere_tablar(tid, nummer=str(f.get("nummer", "")), geraet=str(f.get("geraet", "")),
                                          faecher=f.get("faecher"), typ_id=f.get("typ_id"),
                                          bemerkung=str(f.get("bemerkung", "")))
        except RohrFehler as e:
            return seite(request, "kardex_form.html", t={**dict(f), "ID": tid, "NUMMER": f.get("nummer"),
                                                         "GERAET": f.get("geraet"), "FAECHER": f.get("faecher"),
                                                         "TYP_ID": f.get("typ_id"), "BEMERKUNG": f.get("bemerkung")},
                         typen=rohre.typen(nur_aktiv=True), meldung=("err", str(e)))
        return zurueck(f"/rohre/kardex/{tid}", "Tablar gespeichert.")

    @r.get("/rohre/kardex/{tablar_id}")
    def tablar(request: Request, tablar_id: int, neu: str = ""):
        tablare = kardex.tablare()
        t = next((x for x in tablare if x["ID"] == tablar_id), None)
        if t is None:
            raise HTTPException(404, "Tablar nicht gefunden")
        kandidaten = kardex.zum_einlagern(tablare)
        passend = [s for s in kandidaten if t.get("TYP_ID") and s["TYP_ID"] == t["TYP_ID"]]
        andere = [s for s in kandidaten if s not in passend]
        ziele = [(x, [f["nr"] for f in x["faecher"] if not f["satz"]]) for x in tablare]
        idx = tablare.index(t)
        return seite(request, "kardex_tablar.html", t=t, passend=passend, andere=andere, ziele=ziele,
                     anlagen=stamm.anlagen(nur_aktiv=True), aktionen_fuer=aktionen_fuer, zustaende=ZUSTAENDE,
                     neu=neu.lstrip("S"), vorher=tablare[idx - 1] if idx > 0 else None,
                     nachher=tablare[idx + 1] if idx + 1 < len(tablare) else None)

    @r.post("/rohre/kardex/{tablar_id}/fach/{fach}")
    async def fach_aktion(request: Request, tablar_id: int, fach: int):
        f = await request.form()
        was = f.get("was", "")
        benutzer = request.cookies.get("ramex_bediener", "")
        ziel = f"/rohre/kardex/{tablar_id}"
        try:
            satz_id = int(f.get("satz_id", 0))
            if was == "einlagern":
                text = kardex.einlagern(satz_id, tablar_id, fach, benutzer=benutzer)
            elif was == "zuordnen":
                text = kardex.umlagern(satz_id, tablar_id, fach, benutzer=benutzer)
            elif was == "entnehmen":
                text = kardex.entnehmen(satz_id, benutzer=benutzer)
            elif was == "umlagern":
                ziel_tid, _, ziel_fach = str(f.get("ziel", "")).partition(":")
                text = kardex.umlagern(satz_id, int(ziel_tid), ziel_fach, benutzer=benutzer)
                return zurueck(f"/rohre/kardex/{int(ziel_tid)}", text, neu=ziel_fach)
            elif was in ("einbauen", "strahlen_einbauen"):
                text = rohre.aktion(satz_id, was, anlage=str(f.get("anlage", "")), auftrag=str(f.get("auftrag", "")),
                                    material=str(f.get("material", "")), benutzer=benutzer)
            else:
                raise RohrFehler("Unbekannte Aktion")
        except (RohrFehler, ValueError) as e:
            return zurueck(ziel, str(e), ok=False)
        return zurueck(ziel, text, neu=fach)

    return r
