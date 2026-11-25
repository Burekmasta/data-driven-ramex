"""Hallenplan (/halle): Extruder an ihrer Position, Farbe = Messintervall-Status wie in MAIN_RAM,
dazu offene Laborprüfungen. Klick auf eine Anlage öffnet die Details mit Aktionen."""
from __future__ import annotations

import datetime as dt
import logging
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, Form, HTTPException, Request
from fastapi.responses import RedirectResponse

from ..config import Konfig
from ..db import Repository
from ..hallenplan import LeistungskennwerteRepo, Zustand, hallenstatus
from ..stammdaten import AnlageInfo, StammdatenRepo

log = logging.getLogger(__name__)

KACHEL_B, KACHEL_H = 143, 62        # Größe der Maschinen-Formen im Excel (Pixel)
RAND = 24


def offene_gruppiert(zeilen: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Offene Prüfaufträge je Probe zusammenfassen (eine Zeile je Proben-ID)."""
    gruppen: dict[str, dict[str, Any]] = {}
    for z in zeilen:
        g = gruppen.setdefault(z["PROBEID"], {**z, "pruefungen": []})
        g["pruefungen"].append((z["PRUEFMETHODE"], z["STATUS"]))
    return list(gruppen.values())


def halle_router(cfg: Konfig, repo: Repository, stamm: StammdatenRepo, lk: LeistungskennwerteRepo | None,
                 seite: Callable[..., Any], messung_aktiv: bool = False, rohre: Any = None) -> APIRouter:
    r = APIRouter()

    def plan_bereiche() -> list[dict[str, Any]]:
        anlagen = [a for a in stamm.anlagen(nur_aktiv=True) if a.pos_x is not None]
        out: dict[int, dict[str, Any]] = {}
        for a in anlagen:
            out.setdefault(a.bereich_id, {"id": a.bereich_id, "name": a.bereich, "abteilung": a.abteilung,
                                          "lk_abteilung": a.lk_abteilung, "anlagen": []})["anlagen"].append(a)
        return list(out.values())

    def daten(bereich: dict[str, Any]) -> dict[str, Any]:
        anlagen: list[AnlageInfo] = bereich["anlagen"]
        hs = hallenstatus(lk, bereich["lk_abteilung"], [a.maschinennr for a in anlagen], stamm.intervalle())
        eingebaut = {s["ANLAGE"]: s for s in rohre.saetze(zustand="aktiv")} if rohre else {}
        offen: dict[str, list[dict[str, Any]]] = {}
        for p in repo.offene_pruefauftraege():
            offen.setdefault(p["ANLAGE"] or "", []).append(p)
        x0 = min(a.pos_x for a in anlagen) - RAND
        y0 = min(a.pos_y for a in anlagen) - RAND
        breite = max(a.pos_x for a in anlagen) + KACHEL_B + RAND - x0
        hoehe = max(a.pos_y for a in anlagen) + KACHEL_H + RAND - y0
        kacheln = []
        for a in anlagen:
            st = hs.status.get(a.maschinennr)
            kacheln.append({
                "anlage": a, "status": st,
                "zustand": st.zustand.value if st else ("unbekannt" if hs.fehler else Zustand.KEINE_DATEN.value),
                "offen": len(offen.get(a.key, [])), "rohr": eingebaut.get(a.key),
                "links": (a.pos_x - x0) / breite * 100, "oben": (a.pos_y - y0) / hoehe * 100,
                "breite": KACHEL_B / breite * 100, "hoehe": KACHEL_H / hoehe * 100,
            })
        # "Was muss ich wann machen": nach Restzeit sortiert, Stillstand ans Ende
        def dringlichkeit(k: dict[str, Any]) -> tuple[int, float]:
            st = k["status"]
            if st is None or st.zustand is Zustand.STILLSTAND:
                return (3, 0)
            if st.zustand is Zustand.KEINE_DATEN:
                return (0, 0)          # neuer FA: sofort messen
            if st.zustand is Zustand.NIO:
                return (1, st.rest_h or 0)
            if st.zustand is Zustand.FAELLIG:
                return (1, st.rest_h or 0)
            return (2, st.rest_h if st.rest_h is not None else 0)
        aufgaben = sorted(kacheln, key=dringlichkeit)
        keys = {a.key for a in anlagen}
        alle_offen = [p for p in repo.offene_pruefauftraege() if not p["ANLAGE"] or p["ANLAGE"] in keys]
        return {"offene": offene_gruppiert(alle_offen), "bereich": bereich, "kacheln": kacheln, "aufgaben": aufgaben, "fehler": hs.fehler,
                "stand": hs.stand, "verhaeltnis": hoehe / breite * 100, "offen": offen}

    @r.get("/halle")
    def halle_start(request: Request):
        bereiche = plan_bereiche()
        if len(bereiche) == 1:
            return RedirectResponse(f"/halle/{bereiche[0]['id']}", status_code=303)
        return seite(request, "halle_liste.html", bereiche=bereiche,
                     offene=offene_gruppiert(repo.offene_pruefauftraege()))

    @r.get("/halle/{bereich_id}")
    def halle(request: Request, bereich_id: int, anlage: str = ""):
        bereich = next((b for b in plan_bereiche() if b["id"] == bereich_id), None)
        if bereich is None:
            raise HTTPException(404, "Für diesen Bereich ist kein Hallenplan angelegt (Anlagen ohne Position)")
        d = daten(bereich)
        detail = None
        if anlage:
            k = next((k for k in d["kacheln"] if k["anlage"].key == anlage), None)
            if k is not None:
                a: AnlageInfo = k["anlage"]
                verlauf = []
                if lk is not None and a.lk_abteilung and a.maschinennr:
                    try:
                        verlauf = lk.verlauf(a.lk_abteilung, a.maschinennr)
                    except Exception as e:
                        log.warning("Verlauf %s: %s", a.maschinennr, e)
                pfad = cfg.messwerterfassung_pfad.format(lk_abteilung=a.lk_abteilung, maschinennr=a.maschinennr,
                                                         key=a.key)
                detail = {**k, "verlauf": verlauf, "rohrsatz": rohre.eingebaut_in(a.key) if rohre else None,
                          "rohre_aktiv": rohre is not None, "pruefauftraege": d["offen"].get(a.key, []),
                          "proben": repo.suche_proben(anlage=a.key, limit=5), "messwerterfassung": pfad}
        return seite(request, "halle.html", **d, detail=detail, intervall_s=cfg.hallenplan_aktualisierung_s,
                     lk_aktiv=lk is not None, messung_aktiv=messung_aktiv)

    @r.post("/halle/{bereich_id}/stillstand")
    def stillstand(request: Request, bereich_id: int, anlage: str = Form(...), wert: str = Form(...)):
        a = stamm.anlage(anlage)
        if a is None or lk is None or not a.maschinennr:
            raise HTTPException(404, "Anlage oder Leistungskennwerte-Verbindung nicht gefunden")
        neu = wert == "1"
        n = lk.setze_stillstand(a.maschinennr, neu)
        log.info("Stillstand %s (%s) = %s durch %s (%d Zeilen)", a.key, a.maschinennr, neu,
                 request.cookies.get("ramex_bediener", "?"), n)
        code = "stillstand_an" if neu else "stillstand_aus"
        if n == 0:
            code = "stillstand_fehlt"
        return RedirectResponse(f"/halle/{bereich_id}?anlage={quote(anlage)}&m={code}", status_code=303)

    @r.get("/api/halle/{bereich_id}")
    def api_halle(bereich_id: int):
        bereich = next((b for b in plan_bereiche() if b["id"] == bereich_id), None)
        if bereich is None:
            raise HTTPException(404, "nicht gefunden")
        d = daten(bereich)
        return {"bereich": bereich["name"], "stand": d["stand"], "fehler": d["fehler"], "anlagen": [
            {"key": k["anlage"].key, "maschinennr": k["anlage"].maschinennr, "zustand": k["zustand"],
             "rest_h": k["status"].rest_h if k["status"] else None,
             "teilenummer": k["status"].messung.teilenummer if k["status"] and k["status"].messung else None,
             "offene_pruefungen": k["offen"]} for k in d["kacheln"]]}

    return r


def zeit_bis(ziel: dt.datetime | None, jetzt: dt.datetime | None = None) -> str:
    if ziel is None:
        return ""
    jetzt = jetzt or dt.datetime.now()
    minuten = int((ziel - jetzt).total_seconds() // 60)
    h, m = divmod(abs(minuten), 60)
    t = f"{h} h {m:02d} min" if h else f"{m} min"
    return f"in {t}" if minuten >= 0 else f"seit {t} überfällig"
