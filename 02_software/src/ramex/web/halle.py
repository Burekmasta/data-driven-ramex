"""Hallenplan (/halle): Extruder an ihrer Position. Rahmenfarbe = Betriebszustand (läuft / heizt auf / steht …,
automatisch aus den Prozessdaten), in der Kachel: seit wann, Anlauf, Stabilität, Rohr-Standzeit, nächste Messung.
Klick auf eine Anlage öffnet die Detailansicht mit Kurve (frei wählbarer Zeitraum, Auftragssuche, Zoom)."""
from __future__ import annotations

import datetime as dt
import re
import logging
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import RedirectResponse
from markupsafe import Markup

from ..auftrag import auftrag_uebersicht
from ..betrieb import Signale, StillstandRepo, anteile, gruende_zuordnen, abschnitte, signale
from ..config import Konfig
from ..db import Repository
from ..hallenplan import LeistungskennwerteRepo, MaschinenStatus, Zustand, _datum, hallenstatus
from ..kurven import Marker, diagramm, laufanteil, tooltip_daten, zeitstrahl
from ..prozessdaten import (KANAL_INFO, KANAELE, Betrieb, Prozessdatenquelle, Verlauf, aktuelle_werte, betrieb,
                           verdichten)
from ..stammdaten import AnlageInfo, StammdatenRepo

log = logging.getLogger(__name__)

KACHEL_B, KACHEL_H = 143, 62        # Größe der Maschinen-Formen im Excel (Pixel)
RAND = 12
LUECKE = 14                          # Abstand zwischen vergrößerten Kacheln (Excel-Pixel)
UEBERSICHT_H = 8                     # Kachelbild im Hallenplan: letzte 8 h …
UEBERSICHT_ZUKUNFT_H = 2             # … plus 2 h Vorschau auf die fällige Messung
HISTORIE_H = 24                      # „läuft/steht seit …“ wird über 24 h gesucht
ZEITRAEUME = {"2h": 2, "8h": 8, "24h": 24, "7d": 168, "30d": 720}
ZEITRAUM_TEXT = {"2h": "2 h", "8h": "8 h", "24h": "24 h", "7d": "7 Tage", "30d": "30 Tage"}
MAX_SPANNE = dt.timedelta(days=62)


def abtastung_s(spanne: dt.timedelta) -> int:
    """Abtastung so wählen, dass die Kurve fein genug ist (Kolbenhub sichtbar) und nicht zu viele Punkte entstehen."""
    h = spanne.total_seconds() / 3600
    for grenze, schritt in ((1.5, 5), (4, 15), (12, 30), (48, 60), (200, 120), (800, 600)):
        if h <= grenze:
            return schritt
    return 1800


def _zeit(text: str) -> dt.datetime | None:
    try:
        return dt.datetime.fromisoformat(text.strip()) if text and text.strip() else None
    except ValueError:
        return None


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


BELEGUNG_RAHMEN = {"laeuft": "laeuft", "anlauf": "aufheizen", "pruefung": "bereit", "nio": "nio", "steht": "steht"}


def halle_router(cfg: Konfig, repo: Repository, stamm: StammdatenRepo, lk: LeistungskennwerteRepo | None,
                 seite: Callable[..., Any], messung_aktiv: bool = False, rohre: Any = None,
                 prozess: Prozessdatenquelle | None = None, still: StillstandRepo | None = None,
                 mw: Any = None, spc: Any = None, belegung: Any = None, lager: Any = None,
                 planung: Any = None) -> APIRouter:
    r = APIRouter()
    gruende_liste = tuple(cfg.stillstandsgruende)

    def messungen(a: AnlageInfo, anzahl: int) -> list[Any]:
        if lk is None or not a.lk_abteilung or not a.maschinennr:
            return []
        try:
            return lk.verlauf(a.lk_abteilung, a.maschinennr, anzahl=anzahl)
        except Exception as e:
            log.warning("Verlauf %s: %s", a.maschinennr, e)
            return []

    def stillstandsgruende(a: AnlageInfo, von: dt.datetime, bis: dt.datetime) -> list[dict[str, Any]]:
        if still is None:
            return []
        try:
            return still.gruende(a.key, von, bis)
        except Exception as e:
            log.warning("Stillstandsgründe %s: %s", a.key, e)
            return []

    def marker(a: AnlageInfo, st: MaschinenStatus | None, verlauf: list[Any], proben: list[dict[str, Any]],
               jetzt: dt.datetime) -> list[Marker]:
        out = [Marker(m.datum, "messung_nio" if (m.nio or "").upper() == "NIO" else "messung_io",
                      f"Messung {m.datum:%d.%m. %H:%M} · {m.teilenummer} · "
                      f"{'n.i.O.' if (m.nio or '').upper() == 'NIO' else 'i.O.'}", m.auftrag or "")
               for m in verlauf if m.datum]
        out += [Marker(p["ERSTELLT_AM"], "probe", f"Probe {p['PROBEID']} · {p['ERSTELLT_AM']:%d.%m. %H:%M}"
                       + (f" · {p['STATUS']}" if p.get("STATUS") else ""), p["PROBEID"])
                for p in proben if p.get("ERSTELLT_AM")]
        if st and st.faellig_um and st.zustand is not Zustand.STILLSTAND:
            out.append(Marker(st.faellig_um, "faellig", f"Nächste Messung fällig {st.faellig_um:%d.%m. %H:%M} "
                                                        f"({zeit_bis(st.faellig_um, jetzt)})"))
        elif st and st.zustand is Zustand.KEINE_DATEN:
            out.append(Marker(jetzt, "faellig", "Neuer Auftrag: Messung jetzt fällig"))
        return out

    def gruende_alle(von: dt.datetime, bis: dt.datetime) -> dict[str, list[dict[str, Any]]]:
        """Stillstandsgründe aller Anlagen in einer Abfrage (statt einer je Anlage)."""
        out: dict[str, list[dict[str, Any]]] = {}
        if still is None:
            return out
        try:
            for g in still.gruende(None, von, bis):
                out.setdefault(g["ANLAGE"], []).append(g)
        except Exception as e:
            log.warning("Stillstandsgründe: %s", e)
        return out

    def signale_fuer(a: AnlageInfo, jetzt: dt.datetime, gruende: list[dict[str, Any]] | None = None
                     ) -> tuple[Signale, Verlauf, dict[str, Any]] | None:
        """Betriebszustand, seit wann, Anlauf, Stabilität – aus 24 h grob und der letzten Stunde fein."""
        if prozess is None or not a.maschinennr:
            return None
        try:
            grob = prozess.verlauf(a.maschinennr, jetzt - dt.timedelta(hours=HISTORIE_H), jetzt, schritt_s=120)
            fein = prozess.verlauf(a.maschinennr, jetzt - dt.timedelta(minutes=60), jetzt, schritt_s=10)
        except Exception as e:
            log.warning("Prozessdaten %s: %s", a.maschinennr, e)
            return Signale(), Verlauf(), {}
        if gruende is None:
            gruende = stillstandsgruende(a, jetzt - dt.timedelta(hours=HISTORIE_H), jetzt)
        sig = signale(grob, fein, jetzt, gruende)
        return sig, grob, aktuelle_werte(fein)

    def kachelbild(sig: Signale, jetzt: dt.datetime) -> tuple[Markup, float | None]:
        """Zeitstrahl der letzten 8 h und Laufanteil – das, was man auf dem Hallenmonitor auf einen Blick braucht."""
        von = jetzt - dt.timedelta(hours=UEBERSICHT_H)
        band = anteile(sig.abschnitte, von, jetzt)
        return Markup(zeitstrahl(band, von, jetzt)), laufanteil(band)

    def plan_bereiche() -> list[dict[str, Any]]:
        anlagen = [a for a in stamm.anlagen(nur_aktiv=True) if a.pos_x is not None]
        out: dict[int, dict[str, Any]] = {}
        for a in anlagen:
            out.setdefault(a.bereich_id, {"id": a.bereich_id, "name": a.bereich, "abteilung": a.abteilung,
                                          "lk_abteilung": a.lk_abteilung, "anlagen": []})["anlagen"].append(a)
        return list(out.values())

    def daten(bereich: dict[str, Any]) -> dict[str, Any]:
        anlagen: list[AnlageInfo] = bereich["anlagen"]
        jetzt = dt.datetime.now()
        gr = gruende_alle(jetzt - dt.timedelta(hours=HISTORIE_H), jetzt)
        proz = {a.key: signale_fuer(a, jetzt, gr.get(a.key, [])) for a in anlagen}
        auto = {a.maschinennr: p[0].stillstand for a in anlagen if (p := proz[a.key]) and a.maschinennr
                and p[0].betrieb is not Betrieb.UNBEKANNT} if prozess is not None else None
        hs = hallenstatus(lk, bereich["lk_abteilung"], [a.maschinennr for a in anlagen], stamm.intervalle(),
                          jetzt, stillstand_auto=auto)
        eingebaut = {s["ANLAGE"]: s for s in rohre.saetze(zustand="aktiv")} if rohre else {}
        offen: dict[str, list[dict[str, Any]]] = {}
        for p in repo.offene_pruefauftraege():
            offen.setdefault(p["ANLAGE"] or "", []).append(p)
        geo = kachel_geometrie({a.key: (a.pos_x, a.pos_y) for a in anlagen})
        bel = belegung.alle() if belegung is not None else {}
        # Ohne Prozessdaten: Zeitstrahl aus dem Status der Belegung (jede Statusänderung = ein Abschnitt)
        bel_von = jetzt - dt.timedelta(hours=UEBERSICHT_H)
        bel_abschn = belegung.status_abschnitte([a.key for a in anlagen if not (proz[a.key] and proz[a.key][0].abschnitte)],
                                                bel_von, jetzt) if belegung is not None else {}
        kacheln = []
        for a in anlagen:
            st = hs.status.get(a.maschinennr)
            p = proz[a.key]
            sig = p[0] if p else None
            bild, lauf, bel_seit = None, None, None
            if sig and sig.abschnitte:
                bild, lauf = kachelbild(sig, jetzt)
            elif bel_abschn.get(a.key):
                ab = bel_abschn[a.key]
                band = anteile(ab, bel_von, jetzt)
                bild, lauf, bel_seit = Markup(zeitstrahl(band, bel_von, jetzt)), laufanteil(band), ab[-1].beginn
            kacheln.append({
                "anlage": a, "status": st, "sig": sig,
                "betrieb": sig.betrieb.value if sig else "unbekannt",
                "bild": bild, "lauf": lauf, "belegung": bel.get(a.key), "bel_seit": bel_seit,
                # Rahmenfarbe = Betrieb: aus Prozessdaten, sonst aus dem Status der Belegung
                "rahmen": (sig.betrieb.value if sig else
                           BELEGUNG_RAHMEN.get(bel[a.key].art, "unbekannt") if bel.get(a.key) else "unbekannt"),
                "aktuell": p[2] if p else {},
                "zustand": st.zustand.value if st else ("unbekannt" if hs.fehler else Zustand.KEINE_DATEN.value),
                "offen": len(offen.get(a.key, [])), "rohr": eingebaut.get(a.key),
                **geo["kacheln"][a.key],
            })

        # Handy: Kacheln als Liste, natürlich nach Kürzel sortiert (EX2 vor EX10)
        for i, k in enumerate(sorted(kacheln, key=lambda k: [int(t) if t.isdigit() else t
                                                              for t in re.split(r"(\d+)", k["anlage"].key)])):
            k["reihe"] = i

        def dringlichkeit(k: dict[str, Any]) -> tuple[int, float]:
            st = k["status"]
            if st is None or st.zustand is Zustand.STILLSTAND:
                return (3, 0)
            if st.zustand is Zustand.KEINE_DATEN:
                return (0, 0)          # neuer FA: sofort messen
            if st.zustand in (Zustand.NIO, Zustand.FAELLIG):
                return (1, st.rest_h or 0)
            return (2, st.rest_h if st.rest_h is not None else 0)
        aufgaben = [k for k in sorted(kacheln, key=dringlichkeit) if dringlichkeit(k)[0] < 3]
        ohne_grund = [k for k in kacheln if k["sig"] and k["sig"].stillstand and not k["sig"].grund]
        keys = {a.key for a in anlagen}
        alle_offen = [p for p in repo.offene_pruefauftraege() if not p["ANLAGE"] or p["ANLAGE"] in keys]
        return {"offene": offene_gruppiert(alle_offen), "bereich": bereich, "kacheln": kacheln, "aufgaben": aufgaben,
                "ohne_grund": ohne_grund, "fehler": hs.fehler, "stand": hs.stand,
                "verhaeltnis": geo["verhaeltnis"], "offen": offen, "jetzt": jetzt,
                "laufen": sum(1 for k in kacheln if k["betrieb"] == "laeuft"
                              or (not k["sig"] and k["belegung"] and k["belegung"].art == "laeuft")),
                "stehen": sum(1 for k in kacheln if (k["sig"] and k["sig"].stillstand)
                              or (not k["sig"] and k["belegung"] and k["belegung"].art in ("steht", "nio"))),
                "status_aus_belegung": prozess is None and any(k["belegung"] and k["belegung"].status for k in kacheln)}

    # ------------------------------------------------------------------ Schicht: jetzt zu tun, Messplan 8 h
    SCHICHT_H = 8

    def aufgaben_der_schicht(d: dict[str, Any], bereich: dict[str, Any]) -> list[dict[str, Any]]:
        """Alles, was die Schicht jetzt tun muss – aus Messstatus, Stillständen, Rohren, Labor, Lager, Planung."""
        jetzt = d["jetzt"]
        out: list[dict[str, Any]] = []

        def neu(prio: int, art: str, anlage: str, text: str, link: str, kennung: str, zeit: Any = None) -> None:
            out.append({"prio": prio, "art": art, "anlage": anlage, "text": text, "link": link, "id": kennung,
                        "zeit": zeit, "typ": kennung.split("-")[0]})
        for k in d["kacheln"]:
            a, st, sig = k["anlage"], k["status"], k["sig"]
            link = f"/halle/{bereich['id']}?anlage={quote(a.key)}"
            if st is not None:
                if st.zustand is Zustand.NIO:
                    neu(0, "err", a.key, "Messwerte n.i.O. – nachmessen", f"/messung/{quote(a.key)}", f"nio-{a.key}")
                elif st.zustand is Zustand.FAELLIG:
                    neu(0, "err", a.key, f"Messung überfällig seit {dauer_text(jetzt - st.faellig_um)}",
                        f"/messung/{quote(a.key)}", f"mess-{a.key}-{st.faellig_um:%d%H%M}", st.faellig_um)
                elif st.zustand is Zustand.KEINE_DATEN:
                    neu(1, "info", a.key, "Neuer Auftrag – Messung jetzt fällig", f"/messung/{quote(a.key)}", f"fa-{a.key}")
                elif st.faellig_um and st.faellig_um <= jetzt + dt.timedelta(hours=1) and st.zustand is not Zustand.STILLSTAND:
                    neu(2, "warn", a.key, f"Messung fällig um {st.faellig_um:%H:%M}", f"/messung/{quote(a.key)}",
                        f"mess-{a.key}-{st.faellig_um:%d%H%M}", st.faellig_um)
            if sig and sig.stillstand and not sig.grund:          # nur zur Info – kein Muss für die Schicht
                neu(3, "info", a.key, f"{sig.betrieb.text} seit {dauer_text(jetzt - sig.seit) if sig.seit else '?'} – Grund fehlt",
                    link + "#stillstand", f"still-{a.key}-{sig.seit:%d%H%M}" if sig.seit else f"still-{a.key}")
            if k["rohr"]:
                sz = k["rohr"]["standzeit"]
                if sz.stufe == "err":
                    neu(1, "err", a.key, f"Rohrsatz über Standzeit ({sz.prozent:.0f} %) – wechseln oder strahlen",
                        f"/rohre/{k['rohr']['ID']}", f"rohr-{k['rohr']['ID']}")
                elif sz.stufe == "warn":
                    neu(3, "info", a.key, f"Rohrsatz bald am Standzeitende ({sz.prozent:.0f} %)",
                        f"/rohre/{k['rohr']['ID']}", f"rohrw-{k['rohr']['ID']}")
        keys = {k["anlage"].key for k in d["kacheln"]}
        for p in d["offene"]:
            if p.get("ANLAGE") and p["ANLAGE"] not in keys:
                continue
            seit = p.get("ANGELEGT_AM")
            alt = bool(seit and jetzt - seit > dt.timedelta(hours=4))
            methoden = ", ".join(m for m, _ in p["pruefungen"])
            neu(2 if alt else 3, "warn" if alt else "info", p.get("ANLAGE") or "",
                f"Laborprüfung offen{(' seit ' + dauer_text(jetzt - seit)) if seit else ''}: {p['PROBEID']} ({methoden})",
                f"/probe/{quote(p['PROBEID'])}", f"labor-{p['PROBEID']}", seit)
        if lager is not None:
            for lg in lager.lager_liste():
                if lg.get("BEREICH_ID") not in (None, bereich["id"]):
                    continue
                gesperrt = [(rs, f) for rs, f in lager.faecher(lg["ID"]).items() if f.status == "nio"]
                if gesperrt:
                    (rr, ss), _ = gesperrt[0]
                    stk = sum(f.stueck for _, f in gesperrt)
                    teile = sorted({b.teilenummer for _, f in gesperrt for b in f.buchungen})
                    neu(2, "warn", "", f"{lg['NAME']}: {len(gesperrt)} {'Fach' if len(gesperrt) == 1 else 'Fächer'} "
                        f"n.i.O. ({stk} Stk, {', '.join(teile)}) – verschrotten oder freigeben",
                        f"/lager/{lg['ID']}?fach={rr}-{ss}#fach", f"lager-{lg['ID']}-{len(gesperrt)}-{stk}")
        if planung is not None:
            for x in planung.auftraege(stamm=stamm, belegung=belegung):
                bald = x.folge_von or (x.termin and (x.termin - jetzt.date()).days <= 3)
                if not bald or x.laeuft_auf:
                    continue
                if x.flags.get("DRUCK_OFFEN"):
                    neu(2, "info", x.extruder, f"FA {x.fa} muss noch gedruckt werden", f"/planung/{quote(x.fa)}", f"druck-{x.fa}")
                if x.flags.get("AP_ANPASSEN"):
                    neu(2, "info", x.extruder, f"FA {x.fa}: Arbeitsplatz anpassen", f"/planung/{quote(x.fa)}", f"ap-{x.fa}")
        out.sort(key=lambda x: (x["prio"], x["zeit"] or jetzt, x["anlage"]))
        return out

    def messplan(d: dict[str, Any]) -> list[dict[str, Any]]:
        """Je Extruder die Messungen der nächsten Stunden (fällig, dann im Messintervall)."""
        jetzt = d["jetzt"]
        spanne = dt.timedelta(hours=SCHICHT_H)
        zeilen = []
        for k in sorted(d["kacheln"], key=lambda k: k["reihe"]):
            st = k["status"]
            marken = []
            if st is not None and st.zustand is not Zustand.STILLSTAND:
                if st.zustand is Zustand.KEINE_DATEN:
                    marken.append({"links": 0.0, "art": "neu", "zeit": jetzt, "text": "Neuer FA – jetzt"})
                elif st.faellig_um:
                    t = st.faellig_um
                    if t < jetzt:
                        marken.append({"links": 0.0, "art": "ueber", "zeit": t, "text": f"überfällig seit {t:%H:%M}"})
                        t = jetzt + dt.timedelta(hours=st.intervall_h or 24)
                    while t <= jetzt + spanne and len(marken) < 30:
                        marken.append({"links": (t - jetzt) / spanne * 100, "art": "plan", "zeit": t,
                                       "text": f"{t:%H:%M}"})
                        if not st.intervall_h:
                            break
                        t += dt.timedelta(hours=st.intervall_h)
            zeilen.append({"anlage": k["anlage"], "zustand": k["zustand"], "marken": marken,
                           "intervall": st.intervall_h if st else None})
        return zeilen

    @r.get("/schicht")
    def schicht_start():
        bereiche = plan_bereiche()
        if not bereiche:
            raise HTTPException(404, "Kein Hallenplan angelegt")
        return RedirectResponse(f"/halle/{bereiche[0]['id']}/schicht", status_code=303)

    @r.get("/halle/{bereich_id}/schicht")
    def schicht(request: Request, bereich_id: int):
        bereich = next((b for b in plan_bereiche() if b["id"] == bereich_id), None)
        if bereich is None:
            raise HTTPException(404, "Bereich nicht gefunden")
        d = daten(bereich)
        jetzt = d["jetzt"]
        h = jetzt.hour
        schicht_name, beginn = (("Frühschicht", 6) if 6 <= h < 14 else ("Spätschicht", 14) if 14 <= h < 22
                                 else ("Nachtschicht", 22))
        tag = jetzt.date() if h >= 6 or beginn != 22 else jetzt.date() - dt.timedelta(days=1)
        skala = [{"links": i / SCHICHT_H * 100, "zeit": jetzt + dt.timedelta(hours=i)} for i in range(SCHICHT_H + 1)]
        return seite(request, "schicht.html", bereich=bereich, aufgaben=aufgaben_der_schicht(d, bereich),
                     plan=messplan(d), skala=skala, jetzt=jetzt, schicht_name=schicht_name,
                     schicht_schluessel=f"{tag:%Y%m%d}-{beginn}", intervall_s=60, stunden=SCHICHT_H)

    @r.get("/halle")
    def halle_start(request: Request):
        bereiche = plan_bereiche()
        if len(bereiche) == 1:
            return RedirectResponse(f"/halle/{bereiche[0]['id']}", status_code=303)
        return seite(request, "halle_liste.html", bereiche=bereiche,
                     offene=offene_gruppiert(repo.offene_pruefauftraege()))

    @r.get("/halle/{bereich_id}")
    def halle(request: Request, bereich_id: int, anlage: str = "", zeitraum: str = "", von: str = "",
              bis: str = "", auftrag: str = ""):
        bereich = next((b for b in plan_bereiche() if b["id"] == bereich_id), None)
        if bereich is None:
            raise HTTPException(404, "Für diesen Bereich ist kein Hallenplan angelegt (Anlagen ohne Position)")
        d = daten(bereich)
        k = next((k for k in d["kacheln"] if k["anlage"].key == anlage), None) if anlage else None
        if k is None:
            todo = aufgaben_der_schicht(d, bereich)
            return seite(request, "halle.html", **d, intervall_s=cfg.hallenplan_aktualisierung_s,
                         prozess_aktiv=prozess is not None, gruende=gruende_liste, todo=todo,
                         todo_dringend=sum(1 for x in todo if x["prio"] <= 1))
        a: AnlageInfo = k["anlage"]
        jetzt = d["jetzt"]

        # ---- Zeitfenster: Auftrag > eigener Zeitraum > Vorauswahl
        auftrag = auftrag.strip()
        info = auftrag_uebersicht(auftrag, repo=repo, stamm=stamm, lk=lk, rohre=rohre, mw=mw, spc=spc,
                                  jetzt=jetzt) \
            if auftrag else None
        f_von, f_bis = _zeit(von), _zeit(bis)
        hinweis = None
        if info:
            f_von, f_bis, zeitraum = info["von"], info["bis"], ""
        elif auftrag:
            hinweis = f"Zu Auftrag {auftrag} wurden keine Daten gefunden."
        if f_von and f_bis and f_bis > f_von:
            zeitraum = "" if not info else zeitraum
            f_bis = min(f_bis, f_von + MAX_SPANNE)
            anzeige_bis = f_bis
        else:
            zeitraum = zeitraum if zeitraum in ZEITRAEUME else "8h"
            stunden = ZEITRAEUME[zeitraum]
            f_von, f_bis = jetzt - dt.timedelta(hours=stunden), jetzt
            anzeige_bis = jetzt + dt.timedelta(hours=min(stunden / 4, 12))
        daten_bis = min(f_bis, jetzt)

        verlauf = messungen(a, 200)
        proben = repo.suche_proben(anlage=a.key, limit=200)
        detail = {**k, "verlauf": [m for m in verlauf[:10]], "rohrsatz": rohre.eingebaut_in(a.key) if rohre else None,
                  "rohre_aktiv": rohre is not None, "pruefauftraege": d["offen"].get(a.key, []),
                  "proben": proben[:5],
                  "messwerterfassung": cfg.messwerterfassung_pfad.format(
                      lk_abteilung=a.lk_abteilung, maschinennr=a.maschinennr, key=a.key)}
        if prozess is not None and a.maschinennr and daten_bis > f_von:
            try:
                schritt = abtastung_s(daten_bis - f_von)
                # Rohwerte vorhanden (PM-QUALITY, jede Sekunde): alle holen und als Hüllkurve verdichten
                if hasattr(prozess, "roh_seit") and f_von.timestamp() >= prozess.roh_seit() \
                        and daten_bis - f_von <= dt.timedelta(hours=26):
                    schritt = 1
                roh = prozess.verlauf(a.maschinennr, f_von, daten_bis, schritt_s=schritt)
                abschn = gruende_zuordnen(abschnitte(roh, daten_bis), stillstandsgruende(a, f_von, daten_bis))
                v = verdichten(roh, 3000)      # genug Punkte, um im Ausschnitt-Fenster hineinzuzoomen
                mk = marker(a, k["status"], verlauf, proben, jetzt)
                band = anteile(abschn, f_von, anzeige_bis)
                detail["kurve"] = {
                    "svg": Markup(diagramm(v, f_von, anzeige_bis, jetzt, mk, band=band, kombi=True,
                                           titel=f"{a.key}: Prozessverlauf")),
                    "daten": tooltip_daten(v),
                    "marker": [m for m in mk if f_von <= m.zeit <= anzeige_bis or m.art == "faellig"]}
                from ..prozessdaten import ZUSATZ_INFO
                # Zusatzkanäle mit Werten: im gemeinsamen Diagramm zuschaltbar
                detail["nebenkurven"] = [
                    {"kanal": k, "name": ZUSATZ_INFO[k].name, "einheit": ZUSATZ_INFO[k].einheit,
                     "aktuell": next((w for w in reversed(v.werte[k]) if w is not None), None)}
                    for k in ZUSATZ_INFO if any(w is not None for w in v.werte.get(k) or [])]
                if hasattr(prozess, "stand"):
                    detail["prozess_stand"] = prozess.stand(a.maschinennr)
                detail["abschnitte"] = abschn
                detail["produktion"] = produktion(abschn)
            except Exception as e:
                log.warning("Prozessdaten %s: %s", a.maschinennr, e)
                detail["kurve_fehler"] = str(e)
        return seite(request, "extruder.html", bereich=bereich, detail=detail, zeitraum=zeitraum,
                     zeitraeume=ZEITRAUM_TEXT, kanaele=KANAL_INFO, prozess_aktiv=prozess is not None,
                     intervall_s=cfg.hallenplan_aktualisierung_s, lk_aktiv=lk is not None,
                     messung_aktiv=messung_aktiv, quelle=prozess.name if prozess else "", gruende=gruende_liste,
                     live_takt_ms=int(getattr(getattr(prozess, "e", None), "live_takt_s", 0) * 1000)
                     if hasattr(prozess, "interesse") else 0,
                     f_von=f_von, f_bis=f_bis, auftrag=auftrag, auftrag_info=info, hinweis=hinweis,
                     live=not (von or bis or auftrag), still_aktiv=still is not None, detail_jetzt=jetzt,
                     request_pfad=str(request.url.path) + ("?" + request.url.query if request.url.query else ""))

    @r.post("/halle/{bereich_id}/stillstand")
    async def stillstand_grund(request: Request, bereich_id: int):
        """Grund für einen (automatisch erkannten) Stillstand erfassen."""
        f = await request.form()
        a = stamm.anlage(str(f.get("anlage", "")))
        if a is None or still is None:
            raise HTTPException(404, "Anlage nicht gefunden oder Stillstandsgründe nicht eingerichtet")
        zeit = _zeit(str(f.get("zeit", ""))) or dt.datetime.now()
        ziel = str(f.get("zurueck", "")) or f"/halle/{bereich_id}?anlage={quote(a.key)}"
        if not ziel.startswith("/"):
            ziel = "/"
        try:
            still.setze(a.key, str(f.get("grund", "")), zeit=zeit, bemerkung=str(f.get("bemerkung", "")),
                        benutzer=request.cookies.get("ramex_bediener", ""), erlaubt=gruende_liste)
        except ValueError as e:
            return RedirectResponse(_mit_meldung(ziel, "rohr_err", str(e)), status_code=303)
        return RedirectResponse(_mit_meldung(ziel, "rohr_ok", f"{a.key}: Stillstandsgrund „{f.get('grund')}“ gespeichert."),
                                status_code=303)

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
             "offene_pruefungen": k["offen"], "betrieb": k["betrieb"],
             "seit": k["sig"].seit if k["sig"] else None, "stillstandsgrund": k["sig"].grund if k["sig"] else None,
             "stabilitaet": k["sig"].stabil if k["sig"] else None, "anlauf": k["sig"].anlauf if k["sig"] else None,
             "prozess": k["aktuell"] or None} for k in d["kacheln"]]}

    # für die MCP-Schnittstelle: dieselben Berechnungen wie der Hallenplan
    r.dienste = {"plan_bereiche": plan_bereiche, "daten": daten, "aufgaben": aufgaben_der_schicht,  # type: ignore[attr-defined]
                 "messplan": messplan, "messungen": messungen}

    @r.get("/halle/ereignis/{key}")
    def ereignis(request: Request, key: str, art: str, zeit: int, ref: str = ""):
        """Details zu einem Marker im Prozessverlauf (als Ausschnitt für das Fenster nach dem Anklicken):
        Messung -> Messwerte der Zwischenprüfung zu diesem Zeitpunkt; Probe -> Prüfungen und Messwerte."""
        a = stamm.anlage(key)
        if a is None:
            raise HTTPException(404, "Anlage unbekannt")
        t = dt.datetime.fromtimestamp(zeit / 1000)
        if art == "probe":
            p = repo.probe(ref)
            if p is None:
                raise HTTPException(404, "Probe nicht gefunden")
            from ..messwerte import messwerte_probe
            try:
                bloecke = messwerte_probe(repo.engine, ref,
                                          material_spec=repo.material_spec(p.get("MATERIAL") or "",
                                                                           p.get("VERFAHREN") or cfg.verfahren),
                                          teil_spec=repo.teil_stamm(p.get("TEILENUMMER") or ""))
            except Exception as e:
                log.warning("Messwerte %s nicht lesbar: %s", ref, e)
                bloecke = []
            return seite(request, "_ereignis.html", art=art, a=a, zeit=t, probe=p,
                         pruefungen=repo.pruefauftraege(ref), bloecke=bloecke)
        # Messung: Messwerte dieses Auftrags an dieser Maschine rund um den Zeitpunkt (eine Messreihe)
        zeilen: list[dict[str, Any]] = []
        if mw is not None and ref:
            try:
                alle = [m for m in mw.nach_auftrag(ref)
                        if str(m.get("Maschine") or "").strip() == a.maschinennr and _datum(m.get("Datum"))]
            except Exception as e:
                log.warning("Messwerte %s nicht lesbar: %s", ref, e)
                alle = []
            nah = [m for m in alle if abs((_datum(m["Datum"]) - t).total_seconds()) <= 20 * 60]
            if nah:      # die Messreihe, die dem Zeitpunkt am nächsten liegt
                bester = min(nah, key=lambda m: abs((_datum(m["Datum"]) - t).total_seconds()))
                reihe = bester.get("Messreihe")
                zeilen = [m for m in nah if reihe is None or m.get("Messreihe") == reihe]
        stamm_m: dict[str, Any] = {}
        teile = sorted({str(m.get("Teilenummer")) for m in zeilen if m.get("Teilenummer")})
        for tn in teile if spc is not None else []:
            try:
                td = spc.teiledaten(tn)
            except Exception:
                td = None
            for m in (td.merkmale if td else []):
                if m.merkmalsnummer:
                    stamm_m.setdefault(str(m.merkmalsnummer), m)
        from ..auftrag import merkmal_statistik
        merkmale = merkmal_statistik(zeilen, stamm_m)
        for mm in merkmale:
            mm["werte"] = [r.get("Messwert") for r in zeilen if str(r.get("SAP_Merkmal") or "–") == mm["nr"]]
        return seite(request, "_ereignis.html", art=art, a=a, zeit=t, auftrag=ref, merkmale=merkmale,
                     teile=teile, nio=art == "messung_nio")

    @r.get("/api/prozess/{key}/live")
    def api_live(key: str, minuten: float = 5):
        """Für die Extruder-Seite im Sekundentakt: aktuelle Werte und die letzten Minuten in voller Auflösung.
        Jeder Aufruf hält die Live-Abfrage bei PM-QUALITY für diesen Extruder am Laufen."""
        a = stamm.anlage(key)
        if a is None or prozess is None or not a.maschinennr:
            raise HTTPException(404, "Anlage unbekannt oder keine Prozessdatenquelle eingerichtet")
        if hasattr(prozess, "interesse"):
            prozess.interesse(a.maschinennr)
        bis = dt.datetime.now()
        von = bis - dt.timedelta(minutes=min(max(minuten, 0.5), 60))
        v = prozess.verlauf(a.maschinennr, von, bis, schritt_s=1)
        aktuell = {k: next((w for w in reversed(ws) if w is not None), None) for k, ws in v.werte.items()}
        aktuell["druck_spitze"] = aktuelle_werte(v, minuten=10)["druck"] if v.zeiten else None
        return {"anlage": a.key, "von": int(von.timestamp() * 1000), "bis": int(bis.timestamp() * 1000),
                "betrieb": betrieb(v, bis).value if v.zeiten else Betrieb.UNBEKANNT.value,
                "stand": {k: (w.isoformat(timespec="seconds") if isinstance(w, dt.datetime) else w)
                          for k, w in (prozess.stand(a.maschinennr) if hasattr(prozess, "stand") else {}).items()},
                "aktuell": aktuell, "t": [int(t.timestamp() * 1000) for t in v.zeiten], "werte": v.werte}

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


def produktion(abschn: list[Any]) -> dict[str, Any]:
    """Kennzahlen eines Zeitraums: Anteil „läuft“, Stillstandszeit gesamt und je Grund."""
    gesamt = sum((a.dauer for a in abschn), dt.timedelta())
    laeuft = sum((a.dauer for a in abschn if a.betrieb is Betrieb.LAEUFT), dt.timedelta())
    je_grund: dict[str, dt.timedelta] = {}
    for a in abschn:
        if a.stillstand:
            je_grund[a.grund or "ohne Grund"] = je_grund.get(a.grund or "ohne Grund", dt.timedelta()) + a.dauer
    return {"gesamt": gesamt, "laeuft": laeuft, "anteil": laeuft / gesamt * 100 if gesamt else None,
            "stillstand": gesamt - laeuft, "je_grund": sorted(je_grund.items(), key=lambda x: -x[1]),
            "anzahl": sum(1 for a in abschn if a.stillstand)}


def _mit_meldung(ziel: str, code: str, text: str) -> str:
    return f"{ziel}{'&' if '?' in ziel else '?'}m={code}&t={quote(text)}"


def _sortierschluessel(key: str) -> tuple[str, int, str]:
    """EX2 vor EX10: Ziffern als Zahl sortieren."""
    kopf = key.rstrip("0123456789")
    rest = key[len(kopf):]
    return (kopf, int(rest) if rest else -1, key)


def faellig_kurz(ziel: dt.datetime | None, jetzt: dt.datetime | None = None) -> str:
    """Kurzform für die Kacheln im Hallenplan: 'Messung in 1:29 h', ab 3 h nur Stunden ('Messung in 21 h'),
    'überfällig seit 22 h'."""
    if ziel is None:
        return ""
    minuten = int(((ziel - (jetzt or dt.datetime.now())).total_seconds()) // 60)
    h, m = divmod(abs(minuten), 60)
    if minuten >= 0:
        if h >= 3:
            return f"Messung in {h} h"
        return f"Messung in {h}:{m:02d} h" if h else f"Messung in {m} min"
    return f"überfällig seit {h} h" if h else f"überfällig seit {m} min"


def dauer_kurz(d: dt.timedelta | None) -> str:
    """Für die Kacheln: ab einer Stunde nur Stunden ("18 h"), sonst Minuten."""
    if d is None:
        return ""
    minuten = int(d.total_seconds() // 60)
    if minuten >= 48 * 60:
        return f"{minuten // (24 * 60)} d"
    return f"{minuten // 60} h" if minuten >= 60 else f"{minuten} min"


def dauer_text(d: dt.timedelta | None) -> str:
    if d is None:
        return ""
    minuten = int(d.total_seconds() // 60)
    tage, rest = divmod(minuten, 24 * 60)
    h, m = divmod(rest, 60)
    if tage:
        return f"{tage} d {h} h"
    return f"{h} h {m:02d} min" if h else f"{m} min"


def zeit_bis(ziel: dt.datetime | None, jetzt: dt.datetime | None = None) -> str:
    if ziel is None:
        return ""
    jetzt = jetzt or dt.datetime.now()
    minuten = int((ziel - jetzt).total_seconds() // 60)
    h, m = divmod(abs(minuten), 60)
    t = f"{h} h {m:02d} min" if h else f"{m} min"
    return f"in {t}" if minuten >= 0 else f"seit {t} überfällig"
