"""Stangenlager im Browser (/lager): Waben, einlagern, umlagern, entnehmen, Ausschuss; API für Kamera und LEDs."""
from __future__ import annotations

import datetime as dt
import logging
import math
import secrets
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, Depends, Header, HTTPException, Request
from fastapi.responses import RedirectResponse
from pydantic import BaseModel

from ..config import Konfig
from ..db import Repository
from ..lager import (ABGAENGE, AUSSCHUSSGRUENDE, SCHICHTEN, STATUS_FARBE, STATUS_TEXT, LagerFehler, LagerRepo,
                     regale_anlegen, schicht_von)
from ..stammdaten import StammdatenRepo
from .admin import admin_abhaengigkeit

log = logging.getLogger(__name__)
WURZEL3 = math.sqrt(3)


class Zaehlung(BaseModel):
    reihe: int
    spalte: int
    stueck: int
    quelle: str = "kamera"


def geometrie(lg: dict[str, Any]) -> dict[str, Any]:
    """Mittelpunkte der Fächer in SVG-Einheiten (Radius 1). Wabe: jede zweite Reihe um einen Radius versetzt."""
    hoehe_reihe = WURZEL3 if lg["VERSATZ"] else 2.0
    punkte = {}
    for r in range(1, lg["REIHEN"] + 1):
        versatz = 1.0 if lg["VERSATZ"] and r % 2 == 0 else 0.0
        for s in range(1, lg["FAECHER"] + 1):
            punkte[(r, s)] = (1.1 + versatz + (s - 1) * 2.0, 1.1 + (r - 1) * hoehe_reihe)
    breite = 2.2 + (lg["FAECHER"] - 1) * 2.0 + (1.0 if lg["VERSATZ"] and lg["REIHEN"] > 1 else 0.0)
    hoehe = 2.2 + (lg["REIHEN"] - 1) * hoehe_reihe
    # Spaltenbeschriftung unter der untersten Reihe wie die Schilder am Regal (Nummern oder z. B. Mo–Sa)
    namen = [x.strip() for x in (lg.get("SPALTEN_NAMEN") or "").split(",") if x.strip()]
    fuss = [{"x": punkte[(lg["REIHEN"], s)][0], "text": namen[s - 1] if s <= len(namen) else str(s)}
            for s in range(1, lg["FAECHER"] + 1)]
    # Fächer mit Ring: drei Felder (links Früh, Mitte Spät, rechts Nacht) zwischen den beiden Stegen
    drittel = {}
    ring = {r for r, x in (lg.get("reihen") or {}).items() if x.get("SCHICHTEN")}
    for (r, s), (cx, cy) in punkte.items():
        if r in ring:
            drittel[(r, s)] = drittel_pfade(cx, cy)
    return {"punkte": punkte, "breite": breite, "hoehe": hoehe + 1.3, "fuss_y": hoehe + 0.75, "fuss": fuss,
            "drittel": drittel, "reihe_y": {r: 1.1 + (r - 1) * hoehe_reihe for r in range(1, lg["REIHEN"] + 1)}}


def drittel_pfade(cx: float, cy: float, r: float = 0.92, d: float = 0.31) -> list[dict[str, Any]]:
    """SVG-Pfade der drei Felder eines Rings: zwei senkrechte Stege bei cx ± d."""
    h = math.sqrt(r * r - d * d)
    a, b, o, u = cx - d, cx + d, cy - h, cy + h
    f = lambda x: f"{x:.3f}"  # noqa: E731
    return [
        {"k": "F", "x": cx - (r + d) / 2, "d": f"M{f(a)} {f(o)} A{r} {r} 0 0 0 {f(a)} {f(u)} Z"},
        {"k": "S", "x": cx, "d": f"M{f(a)} {f(o)} L{f(a)} {f(u)} A{r} {r} 0 0 0 {f(b)} {f(u)} "
                                 f"L{f(b)} {f(o)} A{r} {r} 0 0 0 {f(a)} {f(o)} Z"},
        {"k": "N", "x": cx + (r + d) / 2, "d": f"M{f(b)} {f(o)} A{r} {r} 0 0 1 {f(b)} {f(u)} Z"},
    ]


def _fach_param(wert: str) -> tuple[int, int] | None:
    try:
        r, s = (int(x) for x in wert.split("-"))
        return r, s
    except ValueError:
        return None


def ablieferung_aus_lager(inhalt: list[Any], *, einheit: str, abschliessen: bool, ablieferung: Any, planung: Any,
                          benutzer: str) -> list[str]:
    """Je FA (sonst je Teil/Charge) eine Ablieferung anlegen. Gibt Kurztexte für die Meldung zurück."""
    gruppen: dict[tuple[str, str, str], list[Any]] = {}
    for b in inhalt:
        gruppen.setdefault((b.auftrag, b.teilenummer, b.anlage), []).append(b)
    texte = []
    for (fa, teil, anlage), bs in gruppen.items():
        meter = sum(b.meter for b in bs)
        stueck = sum(b.stueck for b in bs)
        menge = meter if einheit == "meter" else stueck
        ohne_io = [b for b in bs if b.status != "io"]
        faecher = ", ".join(sorted({"Wagen" if b.ort == "wagen" else f"{b.reihe}-{b.spalte}" for b in bs}))
        bem = f"aus Lager: {faecher} · {stueck} Stk / {meter:g} m"
        chargen = sorted({b.charge for b in bs if b.charge})
        if chargen:
            bem += f" · Ch. {', '.join(chargen)}"
        if ohne_io:
            bem += f" · OHNE FREIGABE ({', '.join(sorted({b.status for b in ohne_io}))})"
        if ablieferung is not None:
            ablieferung.speichern(None, {"fa": fa, "teilenummer": teil, "anlage": anlage, "menge": menge,
                                         "ausschuss": 0, "teillieferung": not abschliessen, "bemerkung": bem,
                                         "name": benutzer}, benutzer=benutzer)
        if abschliessen and fa and planung is not None and planung.auftrag(fa) is not None:
            planung.erledigen(fa, True, benutzer)
        texte.append(f"{'FA ' + fa if fa else 'Teil ' + teil}: {stueck} Stk / {meter:g} m")
    return texte


def lager_router(cfg: Konfig, lager: LagerRepo, stamm: StammdatenRepo, repo: Repository,
                 seite: Callable[..., Any], ablieferung: Any = None, planung: Any = None) -> APIRouter:
    r = APIRouter()
    admin = admin_abhaengigkeit(cfg)

    def bediener(request: Request) -> str:
        return request.cookies.get("ramex_bediener", "")

    def start_id(alle: list[dict]) -> int:
        """Startregal: „Regal 2“ (das meistgenutzte), sonst das zweite bzw. einzige Regal."""
        for x in alle:
            if str(x["NAME"]).strip().lower() == "regal 2":
                return x["ID"]
        return alle[1]["ID"] if len(alle) > 1 else alle[0]["ID"]

    @r.get("/lager")
    def start(request: Request):
        alle = lager.lager_liste()
        if alle:
            return RedirectResponse(f"/lager/{start_id(alle)}", status_code=303)
        return seite(request, "lager_liste.html", lager_liste=alle)

    @r.get("/lager/vorlage", dependencies=[Depends(admin)])
    def vorlage_seite(request: Request):
        """Nach der Anmeldung landet der Browser hier (GET) – Liste mit dem Knopf zum Anlegen zeigen."""
        return seite(request, "lager_liste.html", lager_liste=lager.lager_liste(), angemeldet=True)

    @r.post("/lager/vorlage", dependencies=[Depends(admin)])
    def vorlage():
        """Die Regale des RAM-Stangenlagers anlegen (Regal 1–3 mit Ring-Reihen, Musterregal Mo–Sa)."""
        neu = regale_anlegen(lager)
        alle = lager.lager_liste()
        text = ("Angelegt: " + ", ".join(neu)) if neu else "Alle Regale gab es schon."
        ziel = f"/lager/{start_id(alle)}" if alle else "/lager"
        return RedirectResponse(f"{ziel}?m=lager_ok&t={quote(text)}", status_code=303)

    def ansicht(request: Request, lager_id: int, fach: str = "", fehler: str | None = None,
                werte: dict[str, str] | None = None):
        lg = lager.lager(lager_id)
        if lg is None:
            raise HTTPException(404, "Lager nicht gefunden")
        faecher = lager.faecher(lager_id)
        k = lager.kennzahlen(lager_id)
        gewaehlt = "wagen" if fach == "wagen" else _fach_param(fach)
        if gewaehlt not in faecher and gewaehlt != "wagen":
            gewaehlt = None
        inhalt = k["wagen"] if gewaehlt == "wagen" else (faecher[gewaehlt].buchungen if gewaehlt else [])
        # Reihen-Beschriftung wie am Regal: Anlage bzw. häufigste Teilenummer, Stück und Meter
        reihen = []
        for rn in range(1, lg["REIHEN"] + 1):
            b = [x for (rr, _), f in faecher.items() if rr == rn for x in f.buchungen]
            teile: dict[str, int] = {}
            for x in b:
                teile[x.teilenummer] = teile.get(x.teilenummer, 0) + x.stueck
            reihen.append({"nr": rn, "anlage": (lg["reihen"].get(rn) or {}).get("ANLAGE") or "",
                           "teil": max(teile, key=teile.get) if teile else "", "teile": len(teile),
                           "stueck": sum(x.stueck for x in b), "meter": sum(x.meter for x in b)})
        # Vorbelegung des Einlager-Formulars: Anlage der Reihe, deren zuletzt angelegte Probe
        anlage = ""
        if isinstance(gewaehlt, tuple):
            anlage = (lg["reihen"].get(gewaehlt[0]) or {}).get("ANLAGE") or ""
        if werte is None:
            p = repo.letzte_probe(anlage) if anlage else None
            werte = {"anlage": anlage, "teilenummer": (p or {}).get("TEILENUMMER") or "",
                     "auftrag": (p or {}).get("AUFTRAG") or "", "charge": (p or {}).get("CHARGE") or "",
                     "stueck": "", "meter": "", "laenge": "", "probeid": ""}
        from ..stammdaten import stangenlaenge
        teil_laengen = {}
        for t in stamm.teile(nur_aktiv=True, limit=5000):
            l, q = stangenlaenge(t)
            teil_laengen[t["TEILENUMMER"]] = {"laenge": l, "quelle": q}
        ring = isinstance(gewaehlt, tuple) and gewaehlt in faecher and faecher[gewaehlt].schichten
        werte.setdefault("schicht", "")
        # alle Regale klein darüber (das gewählte im Fokus) – Belegung je Fach live, zum Umschalten
        regale = []
        for x in lager.lager_liste():
            if x["ID"] == lager_id:
                lx, fx = lg, faecher
            else:
                lx, fx = lager.lager(x["ID"]), lager.faecher(x["ID"])
                if lx is None:
                    continue
            belegt = [f for f in fx.values() if f.buchungen]
            regale.append({"id": x["ID"], "name": x["NAME"], "geo": geometrie(lx), "faecher": fx,
                           "fokus": x["ID"] == lager_id, "stueck": sum(f.stueck for f in belegt),
                           "meter": sum(f.meter for f in belegt), "belegt": len(belegt), "faecher_n": len(fx),
                           "nio": sum(1 for f in belegt if f.status == "nio"),
                           "offen": sum(1 for f in belegt if f.status in ("ausstehend", "ohne"))})
        # Bühne: alle Regale in fester Reihenfolge (kein Kreis), das gewählte groß; die davor links,
        # die danach rechts – direkte Nachbarn größer, weiter entfernte kleiner
        i = next((n for n, x in enumerate(regale) if x["fokus"]), 0)
        links = [{**x, "abstand": i - n} for n, x in enumerate(regale[:i])]
        rechts = [{**x, "abstand": n + 1} for n, x in enumerate(regale[i + 1:])]
        return seite(request, "lager.html", lg=lg, geo=geometrie(lg), faecher=faecher, k=k, reihen=reihen,
                     ring=ring, schichten=SCHICHTEN, regale=regale, links=links, rechts=rechts, schicht_jetzt=schicht_von(dt.datetime.now()),
                     teil_laengen=teil_laengen,
                     gewaehlt=gewaehlt, inhalt=inhalt, werte=werte, fehler=fehler,
                     anlagen=stamm.anlagen(nur_aktiv=True), status_text=STATUS_TEXT,
                     gruende=AUSSCHUSSGRUENDE, abgaenge=ABGAENGE, lager_liste=lager.lager_liste(),
                     abgang_liste=lager.abgaenge(lager_id, limit=15))

    @r.get("/lager/einrichten", dependencies=[Depends(admin)])
    def einrichten_neu(request: Request):
        return seite(request, "lager_form.html", lg=None, anlagen=stamm.anlagen(nur_aktiv=True), fehler=None,
                     bereiche=stamm.bereiche())

    @r.get("/lager/{lager_id}")
    def detail(request: Request, lager_id: int, fach: str = ""):
        return ansicht(request, lager_id, fach)

    @r.get("/lager/{lager_id}/einrichten", dependencies=[Depends(admin)])
    def einrichten(request: Request, lager_id: int):
        lg = lager.lager(lager_id)
        if lg is None:
            raise HTTPException(404, "Lager nicht gefunden")
        return seite(request, "lager_form.html", lg=lg, anlagen=stamm.anlagen(nur_aktiv=True), fehler=None,
                     bereiche=stamm.bereiche())

    @r.post("/lager/einrichten", dependencies=[Depends(admin)])
    @r.post("/lager/{lager_id}/einrichten", dependencies=[Depends(admin)])
    async def einrichten_speichern(request: Request, lager_id: int | None = None):
        f = await request.form()
        try:
            reihen = int(str(f.get("reihen") or 0))
        except ValueError:
            reihen = 0
        try:
            neu = lager.speichere_lager(
                lager_id, name=str(f.get("name", "")), reihen=f.get("reihen"), faecher=f.get("faecher"),
                versatz=bool(f.get("versatz")), stangenlaenge=f.get("stangenlaenge") or 2,
                bereich_id=int(str(f.get("bereich_id"))) if f.get("bereich_id") else None,
                aktiv=bool(f.get("aktiv", "1")),
                reihen_anlagen={i: str(f.get(f"reihe_{i}", "")) for i in range(1, reihen + 1)},
                reihen_schichten={i for i in range(1, reihen + 1) if f.get(f"ring_{i}")},
                spalten_namen=str(f.get("spalten_namen", "")))
        except LagerFehler as e:
            lg = lager.lager(lager_id) if lager_id else None
            return seite(request, "lager_form.html", lg=lg, anlagen=stamm.anlagen(nur_aktiv=True), fehler=str(e),
                         bereiche=stamm.bereiche())
        return RedirectResponse(f"/lager/{neu}?m=lager_ok&t={quote('Lager gespeichert.')}", status_code=303)

    def _ziel(wert: str) -> tuple[int | None, int | None]:
        if wert == "wagen":
            return None, None
        p = _fach_param(wert)
        if p is None:
            raise LagerFehler("Bitte ein Fach wählen")
        return p

    @r.post("/lager/{lager_id}/einlagern")
    async def einlagern(request: Request, lager_id: int):
        f = await request.form()
        w = {k: str(f.get(k, "")).strip() for k in ("fach", "anlage", "teilenummer", "auftrag", "charge", "stueck",
                                                     "meter", "laenge", "probeid", "bemerkung", "schicht")}
        try:
            reihe, spalte = _ziel(w["fach"])
            bid = lager.einlagern(lager_id, reihe=reihe, spalte=spalte, anlage=w["anlage"], auftrag=w["auftrag"],
                                  teilenummer=w["teilenummer"], charge=w["charge"], stueck=w["stueck"],
                                  meter=w["meter"], laenge_m=w["laenge"], probeid=w["probeid"],
                                  benutzer=bediener(request), bemerkung=w["bemerkung"], schicht=w["schicht"])
        except LagerFehler as e:
            return ansicht(request, lager_id, w["fach"], fehler=str(e), werte=w)
        b = lager.buchung(bid)
        text = (f"{b.stueck} Stk · {b.meter:.0f} m eingelagert"
                + (f" ({SCHICHTEN[b.schicht]}schicht)" if b.schicht in SCHICHTEN else "")
                + (f", Probe {b.probeid}" if b.probeid
                                                                     else ", keine Probe gefunden")) if b else "Gespeichert."
        return RedirectResponse(f"/lager/{lager_id}?fach={quote(w['fach'])}&m=lager_ok&t={quote(text)}#fach",
                                status_code=303)

    @r.post("/lager/{lager_id}/buchung/{buchung_id}")
    async def buchung(request: Request, lager_id: int, buchung_id: int):
        f = await request.form()
        w = {k: str(f.get(k, "")).strip() for k in ("aktion", "ziel", "stueck", "grund_ab", "grund_aus", "fach",
                                                     "schicht")}
        try:
            if w["aktion"] == "umlagern":
                reihe, spalte = _ziel(w["ziel"])
                lager.umlagern(buchung_id, reihe=reihe, spalte=spalte, stueck=w["stueck"], schicht=w["schicht"])
                text, w["fach"] = "Umgelagert.", w["ziel"]
            elif w["aktion"] == "entnehmen":
                n = lager.abgang(buchung_id, art="entnommen", grund=ABGAENGE.get(w["grund_ab"], w["grund_ab"]),
                                 stueck=w["stueck"], benutzer=bediener(request))
                text = f"{n} Stk entnommen."
            elif w["aktion"] == "ausschuss":
                n = lager.abgang(buchung_id, art="ausschuss", grund=w["grund_aus"], stueck=w["stueck"],
                                 benutzer=bediener(request))
                text = f"{n} Stk als Ausschuss gebucht."
            else:
                raise LagerFehler("Unbekannte Aktion")
        except LagerFehler as e:
            return ansicht(request, lager_id, w["fach"], fehler=str(e))
        return RedirectResponse(f"/lager/{lager_id}?fach={quote(w['fach'])}&m=lager_ok&t={quote(text)}#fach",
                                status_code=303)

    @r.post("/lager/{lager_id}/abliefern")
    async def abliefern(request: Request, lager_id: int):
        """Mehrere Fächer auf einmal abliefern. Ist nicht alles geprüft und i.O., erst nachfragen."""
        f = await request.form()
        ziele = [z for z in str(f.get("faecher", "")).split(",") if z.strip()]
        abschliessen = bool(f.get("abschliessen"))
        lg = lager.lager(lager_id)
        if lg is None:
            raise HTTPException(404, "Lager nicht gefunden")
        inhalt = lager.inhalt(lager_id, ziele)
        if not inhalt:
            return ansicht(request, lager_id, fehler="Bitte Fächer mit Inhalt auswählen")
        nicht_frei = [b for b in inhalt if b.status != "io"]
        if nicht_frei and not f.get("bestaetigt"):
            def ziel(b: Any) -> str:
                return "wagen" if b.ort == "wagen" else f"{b.reihe}-{b.spalte}"
            gesperrt = {ziel(b) for b in nicht_frei}
            nur_frei = sorted({ziel(b) for b in inhalt} - gesperrt)     # Fächer, in denen alles freigegeben ist
            return seite(request, "lager_abliefern.html", lg=lg, inhalt=inhalt, nicht_frei=nicht_frei,
                         ziele=",".join(ziele), nur_frei=",".join(nur_frei), abschliessen=abschliessen,
                         status_text=STATUS_TEXT, einheit=cfg.lager_ablieferung_einheit)
        try:
            lager.abliefern(lager_id, ziele, benutzer=bediener(request))
        except LagerFehler as e:
            return ansicht(request, lager_id, fehler=str(e))
        texte = ablieferung_aus_lager(inhalt, einheit=cfg.lager_ablieferung_einheit, abschliessen=abschliessen,
                                      ablieferung=ablieferung, planung=planung, benutzer=bediener(request))
        text = "Abgeliefert: " + "; ".join(texte) + (" – ohne Freigabe!" if nicht_frei else "")
        return RedirectResponse(f"/lager/{lager_id}?m=lager_ok&t={quote(text)}", status_code=303)

    # -------------------------------------------------------------- API (Kamera, LED-Steuerung)
    def api_schluessel(x_api_key: str | None = Header(default=None)) -> None:
        if cfg.api_schluessel and not (x_api_key and secrets.compare_digest(x_api_key, cfg.api_schluessel)):
            raise HTTPException(401, "API-Schlüssel fehlt oder ist falsch")

    @r.get("/api/lager/{lager_id}", dependencies=[Depends(api_schluessel)])
    def api_lager(lager_id: int):
        """Je Fach Status, Farbe und LED-Adresse – eine LED-Steuerung fragt das regelmäßig ab."""
        if lager.lager(lager_id) is None:
            raise HTTPException(404, "Lager nicht gefunden")
        return [{"reihe": f.reihe, "spalte": f.spalte, "status": f.status, "farbe": STATUS_FARBE[f.status],
                 "led": f.led or None, "stueck": f.stueck, "meter": f.meter,
                 "schichten": {SCHICHTEN[k]: {**v, "farbe": STATUS_FARBE[v["status"]]}
                               for k, v in f.je_schicht.items()} if f.schichten else None,
                 "teilenummern": sorted({b.teilenummer for b in f.buchungen})}
                for f in lager.faecher(lager_id).values()]

    @r.post("/api/lager/{lager_id}/zaehlung", dependencies=[Depends(api_schluessel)])
    def api_zaehlung(lager_id: int, z: Zaehlung):
        """Gezählte Stangen eines Fachs (künftig Kamera/KI) übernehmen."""
        try:
            return {"meldung": lager.zaehlung(lager_id, z.reihe, z.spalte, z.stueck, quelle=z.quelle)}
        except LagerFehler as e:
            raise HTTPException(422, str(e))

    return r
