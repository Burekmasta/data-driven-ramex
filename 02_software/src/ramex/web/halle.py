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
from markupsafe import Markup

from ..hallenplan import LeistungskennwerteRepo, MaschinenStatus, Zustand, hallenstatus
from ..kurven import Marker, diagramm, tooltip_daten
from ..prozessdaten import (KANAL_INFO, KANAELE, Betrieb, Prozessdatenquelle, aktuelle_werte, betrieb,
                           verdichten)
from ..stammdaten import AnlageInfo, StammdatenRepo

log = logging.getLogger(__name__)

KACHEL_B, KACHEL_H = 143, 62        # Größe der Maschinen-Formen im Excel (Pixel)
RAND = 12
LUECKE = 14                          # Abstand zwischen vergrößerten Kacheln (Excel-Pixel)
UEBERSICHT_H = 8                     # Kurven im Hallenplan: letzte 8 h …
UEBERSICHT_ZUKUNFT_H = 2             # … plus 2 h Vorschau auf fällige Messungen
ZEITRAEUME = {"2h": (2, 30), "8h": (8, 30), "24h": (24, 60), "7d": (168, 120)}   # Stunden, Abtastung in s
ZEITRAUM_TEXT = {"2h": "2 h", "8h": "8 h", "24h": "24 h", "7d": "7 Tage"}


def kachel_geometrie(positionen: dict[str, tuple[int, int]]) -> dict[str, Any]:
    """Kacheln so groß wie möglich machen, ohne dass sich Nachbarn überlappen – die Anordnung bleibt wie im
    Excel (Mittelpunkt der Excel-Form). Breite aus dem kleinsten Abstand in einer Reihe, Höhe aus dem
    kleinsten Abstand übereinander. Ergebnis in Prozent der Planfläche plus Seitenverhältnis."""
    mitte = {k: (x + KACHEL_B / 2, y + KACHEL_H / 2) for k, (x, y) in positionen.items()}
    pkte = list(mitte.values())
    paare = [(a, b) for i, a in enumerate(pkte) for b in pkte[i + 1:]]
    dx = [abs(a[0] - b[0]) for a, b in paare if abs(a[1] - b[1]) < KACHEL_H]
    w = max(KACHEL_B, min(dx, default=KACHEL_B * 2) - LUECKE)
    dy = [abs(a[1] - b[1]) for a, b in paare if abs(a[0] - b[0]) < w]
    h = max(KACHEL_H, min(dy, default=KACHEL_H * 2) - LUECKE)
    w, h = min(w, h * 1.8), min(h, w)          # nicht absurd lang oder hoch bei nur einer Reihe/Spalte
    x0 = min(x for x, _ in pkte) - w / 2 - RAND
    y0 = min(y for _, y in pkte) - h / 2 - RAND
    breite = max(x for x, _ in pkte) + w / 2 + RAND - x0
    hoehe = max(y for _, y in pkte) + h / 2 + RAND - y0
    return {"verhaeltnis": breite / hoehe, "kacheln": {
        k: {"links": (cx - w / 2 - x0) / breite * 100, "oben": (cy - h / 2 - y0) / hoehe * 100,
            "breite": w / breite * 100, "hoehe": h / hoehe * 100} for k, (cx, cy) in mitte.items()}}


def offene_gruppiert(zeilen: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Offene Prüfaufträge je Probe zusammenfassen (eine Zeile je Proben-ID)."""
    gruppen: dict[str, dict[str, Any]] = {}
    for z in zeilen:
        g = gruppen.setdefault(z["PROBEID"], {**z, "pruefungen": []})
        g["pruefungen"].append((z["PRUEFMETHODE"], z["STATUS"]))
    return list(gruppen.values())


def halle_router(cfg: Konfig, repo: Repository, stamm: StammdatenRepo, lk: LeistungskennwerteRepo | None,
                 seite: Callable[..., Any], messung_aktiv: bool = False, rohre: Any = None,
                 prozess: Prozessdatenquelle | None = None) -> APIRouter:
    r = APIRouter()

    def messungen(a: AnlageInfo, anzahl: int) -> list[Any]:
        if lk is None or not a.lk_abteilung or not a.maschinennr:
            return []
        try:
            return lk.verlauf(a.lk_abteilung, a.maschinennr, anzahl=anzahl)
        except Exception as e:
            log.warning("Verlauf %s: %s", a.maschinennr, e)
            return []

    def marker(a: AnlageInfo, st: MaschinenStatus | None, verlauf: list[Any], proben: list[dict[str, Any]],
               jetzt: dt.datetime) -> list[Marker]:
        out = [Marker(m.datum, "messung_nio" if (m.nio or "").upper() == "NIO" else "messung_io",
                      f"Messung {m.datum:%d.%m. %H:%M} · {m.teilenummer} · "
                      f"{'n.i.O.' if (m.nio or '').upper() == 'NIO' else 'i.O.'}")
               for m in verlauf if m.datum]
        out += [Marker(p["ERSTELLT_AM"], "probe", f"Probe {p['PROBEID']} · {p['ERSTELLT_AM']:%d.%m. %H:%M}")
                for p in proben if p.get("ERSTELLT_AM")]
        if st and st.faellig_um and st.zustand is not Zustand.STILLSTAND:
            out.append(Marker(st.faellig_um, "faellig", f"Nächste Messung fällig {st.faellig_um:%d.%m. %H:%M} "
                                                        f"({zeit_bis(st.faellig_um, jetzt)})"))
        elif st and st.zustand is Zustand.KEINE_DATEN:
            out.append(Marker(jetzt, "faellig", "Neuer Auftrag: Messung jetzt fällig"))
        return out

    def prozess_kurz(a: AnlageInfo, st: MaschinenStatus | None, jetzt: dt.datetime) -> dict[str, Any] | None:
        """Kompakte Kurve für die Übersicht im Hallenplan."""
        if prozess is None or not a.maschinennr:
            return None
        von, bis = jetzt - dt.timedelta(hours=UEBERSICHT_H), jetzt + dt.timedelta(hours=UEBERSICHT_ZUKUNFT_H)
        try:
            v = prozess.verlauf(a.maschinennr, von, jetzt, schritt_s=60)
        except Exception as e:
            log.warning("Prozessdaten %s: %s", a.maschinennr, e)
            return {"betrieb": Betrieb.UNBEKANNT, "aktuell": {}, "svg": None}
        b = betrieb(v, jetzt)
        mk = marker(a, st, messungen(a, 5), [], jetzt)
        return {"betrieb": b, "aktuell": aktuelle_werte(v),
                "svg": Markup(diagramm(verdichten(v, UEBERSICHT_H * 6), von, bis, jetzt, mk, kompakt=True,
                                       titel=f"{a.key}: Druck und Temperaturen, letzte {UEBERSICHT_H} h"))}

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
        geo = kachel_geometrie({a.key: (a.pos_x, a.pos_y) for a in anlagen})
        kacheln = []
        jetzt = dt.datetime.now()
        for a in anlagen:
            st = hs.status.get(a.maschinennr)
            kacheln.append({
                "anlage": a, "status": st, "prozess": prozess_kurz(a, st, jetzt),
                "zustand": st.zustand.value if st else ("unbekannt" if hs.fehler else Zustand.KEINE_DATEN.value),
                "offen": len(offen.get(a.key, [])), "rohr": eingebaut.get(a.key),
                **geo["kacheln"][a.key],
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
        aufgaben = [k for k in sorted(kacheln, key=dringlichkeit) if dringlichkeit(k)[0] < 3]
        keys = {a.key for a in anlagen}
        alle_offen = [p for p in repo.offene_pruefauftraege() if not p["ANLAGE"] or p["ANLAGE"] in keys]
        return {"offene": offene_gruppiert(alle_offen), "bereich": bereich, "kacheln": kacheln, "aufgaben": aufgaben, "fehler": hs.fehler,
                "stand": hs.stand, "verhaeltnis": geo["verhaeltnis"], "offen": offen,
                "jetzt": jetzt}

    @r.get("/halle")
    def halle_start(request: Request):
        bereiche = plan_bereiche()
        if len(bereiche) == 1:
            return RedirectResponse(f"/halle/{bereiche[0]['id']}", status_code=303)
        return seite(request, "halle_liste.html", bereiche=bereiche,
                     offene=offene_gruppiert(repo.offene_pruefauftraege()))

    @r.get("/halle/{bereich_id}")
    def halle(request: Request, bereich_id: int, anlage: str = "", zeitraum: str = "8h"):
        bereich = next((b for b in plan_bereiche() if b["id"] == bereich_id), None)
        if bereich is None:
            raise HTTPException(404, "Für diesen Bereich ist kein Hallenplan angelegt (Anlagen ohne Position)")
        d = daten(bereich)
        k = next((k for k in d["kacheln"] if k["anlage"].key == anlage), None) if anlage else None
        if k is None:
            return seite(request, "halle.html", **d, intervall_s=cfg.hallenplan_aktualisierung_s,
                         prozess_aktiv=prozess is not None)
        a: AnlageInfo = k["anlage"]
        zeitraum = zeitraum if zeitraum in ZEITRAEUME else "8h"
        jetzt = dt.datetime.now()
        verlauf = messungen(a, 50)
        proben = repo.suche_proben(anlage=a.key, limit=50)
        detail = {**k, "verlauf": verlauf[:10], "rohrsatz": rohre.eingebaut_in(a.key) if rohre else None,
                  "rohre_aktiv": rohre is not None, "pruefauftraege": d["offen"].get(a.key, []),
                  "proben": proben[:5],
                  "messwerterfassung": cfg.messwerterfassung_pfad.format(
                      lk_abteilung=a.lk_abteilung, maschinennr=a.maschinennr, key=a.key)}
        if prozess is not None and a.maschinennr:
            stunden, schritt = ZEITRAEUME[zeitraum]
            von = jetzt - dt.timedelta(hours=stunden)
            bis = jetzt + dt.timedelta(hours=min(stunden / 4, 12))
            try:
                v = verdichten(prozess.verlauf(a.maschinennr, von, jetzt, schritt_s=schritt), 500)
                mk = marker(a, k["status"], verlauf, proben, jetzt)
                detail["kurve"] = {
                    "svg": Markup(diagramm(v, von, bis, jetzt, mk, titel=f"{a.key}: Druck und Temperaturzonen")),
                    "daten": tooltip_daten(v), "marker": [m for m in mk if von <= m.zeit <= bis or m.art == "faellig"]}
            except Exception as e:
                log.warning("Prozessdaten %s: %s", a.maschinennr, e)
                detail["kurve_fehler"] = str(e)
        return seite(request, "extruder.html", bereich=bereich, detail=detail, zeitraum=zeitraum,
                     zeitraeume=ZEITRAUM_TEXT, kanaele=KANAL_INFO, prozess_aktiv=prozess is not None,
                     intervall_s=cfg.hallenplan_aktualisierung_s, lk_aktiv=lk is not None,
                     messung_aktiv=messung_aktiv, quelle=prozess.name if prozess else "")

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
             "offene_pruefungen": k["offen"],
             "betrieb": k["prozess"]["betrieb"].value if k["prozess"] else None,
             "prozess": k["prozess"]["aktuell"] if k["prozess"] else None} for k in d["kacheln"]]}

    @r.get("/api/prozess/{key}")
    def api_prozess(key: str, stunden: float = 8, schritt_s: int = 60):
        """Rohverlauf einer Anlage (z. B. für eigene Auswertungen); maximal 7 Tage."""
        a = stamm.anlage(key)
        if a is None or prozess is None or not a.maschinennr:
            raise HTTPException(404, "Anlage unbekannt oder keine Prozessdatenquelle eingerichtet")
        bis = dt.datetime.now()
        v = prozess.verlauf(a.maschinennr, bis - dt.timedelta(hours=min(max(stunden, 0.1), 168)), bis,
                            schritt_s=max(10, schritt_s))
        return {"anlage": a.key, "maschinennr": a.maschinennr, "quelle": prozess.name,
                "betrieb": betrieb(v, bis).value, "einheiten": {k: KANAL_INFO[k].einheit for k in KANAELE},
                "zeiten": [t.isoformat(timespec="seconds") for t in v.zeiten], "werte": v.werte}

    return r


def _sortierschluessel(key: str) -> tuple[str, int, str]:
    """EX2 vor EX10: Ziffern als Zahl sortieren."""
    kopf = key.rstrip("0123456789")
    rest = key[len(kopf):]
    return (kopf, int(rest) if rest else -1, key)


def faellig_kurz(ziel: dt.datetime | None, jetzt: dt.datetime | None = None) -> str:
    """Kurzform für die Kacheln im Hallenplan: 'Messung in 1 h 29 min' / 'überfällig seit 22 h'."""
    if ziel is None:
        return ""
    minuten = int(((ziel - (jetzt or dt.datetime.now())).total_seconds()) // 60)
    h, m = divmod(abs(minuten), 60)
    if minuten >= 0:
        return f"Messung in {h} h {m:02d} min" if h else f"Messung in {m} min"
    return f"überfällig seit {h} h" if h else f"überfällig seit {m} min"


def zeit_bis(ziel: dt.datetime | None, jetzt: dt.datetime | None = None) -> str:
    if ziel is None:
        return ""
    jetzt = jetzt or dt.datetime.now()
    minuten = int((ziel - jetzt).total_seconds() // 60)
    h, m = divmod(abs(minuten), 60)
    t = f"{h} h {m:02d} min" if h else f"{m} min"
    return f"in {t}" if minuten >= 0 else f"seit {t} überfällig"
