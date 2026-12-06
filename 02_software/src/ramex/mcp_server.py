"""MCP-Server für RAMEX (z. B. für LibreChat): Fragen stellen und Dinge eintragen per Chat.

Läuft im selben Prozess wie die Weboberfläche unter /mcp/ (Streamable HTTP) und benutzt dieselben Funktionen –
dieselben Prüfungen, derselbe Verlauf. Kein freier SQL-Zugang, nur diese Werkzeuge.

Ändern geht immer in zwei Schritten: Das Werkzeug liefert zuerst eine Vorschau und einen Bestätigungscode.
Erst wenn der Benutzer zugestimmt hat, ruft das Modell dasselbe Werkzeug mit denselben Werten und dem Code auf.
Ändern ist nur erlaubt, wenn in ramex.toml [mcp] schreiben = true steht (und nie im Lesemodus).

Wer etwas geändert hat, steht im Verlauf: LibreChat schickt den angemeldeten Benutzer im Header X-Ramex-Benutzer.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import logging
import re
import secrets
import time
from typing import Any

try:                                   # Typ muss auf Modulebene stehen, damit MCP den Kontext einsetzen kann
    from mcp.server.mcpserver import Context
    from mcp.server.mcpserver.exceptions import ToolError as _Basis
except ImportError:                    # Paket 'mcp' nicht installiert -> MCP aus, Rest von RAMEX läuft
    Context = Any  # type: ignore[misc,assignment]
    _Basis = Exception  # type: ignore[misc,assignment]

log = logging.getLogger(__name__)

ANLEITUNG = """RAMEX ist das Fertigungssystem der RAM-Extrusion (Extruder EX1…EX14).
Zum Nachschauen: hallenstatus, extruder, jetzt_zu_tun, messplan, planung, lager, rohre, ablieferungen, probe, teil.
Zum Ändern (belegung_setzen, folge_fa_setzen, auftrag_planen, auftrag_verschieben, auftrag_erledigen, rohrsatz_aktion,
rohrwechsel, stillstandsgrund_setzen, einlagern, ablieferung_erfassen) gilt immer:
1. Werkzeug ohne `bestaetigung` aufrufen -> du bekommst eine Vorschau und einen Code.
2. Die Vorschau dem Benutzer zeigen und ausdrücklich fragen, ob es so gespeichert werden soll.
3. Nur nach einem klaren Ja dasselbe Werkzeug mit denselben Werten und `bestaetigung=<Code>` aufrufen.
Nie selbst bestätigen. Extruder heißen EX1, EX2 … (auch "Extruder 3" = EX3)."""

_CODES: dict[str, tuple[str, float]] = {}       # Code -> (Fingerabdruck der Werte, gültig bis)
GUELTIG_S = 600


class RamexFehler(_Basis):  # type: ignore[misc,valid-type]
    """Fachlicher Fehler – die Meldung geht als verständlicher Text an das Modell zurück."""


def _j(x: Any) -> Any:
    """Für die Ausgabe: Datum/Zeit als Text, Dataclasses als dict."""
    if isinstance(x, dt.datetime):
        return x.isoformat(timespec="minutes")
    if isinstance(x, dt.date):
        return x.isoformat()
    if isinstance(x, dict):
        return {k: _j(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [_j(v) for v in x]
    if isinstance(x, float):
        return round(x, 3)
    return x


def _anlage_key(text: str) -> str:
    """'Extruder 3', 'ex3', '3' -> 'EX3'."""
    t = (text or "").strip().upper().replace(" ", "")
    if re.fullmatch(r"EX\d+", t):
        return f"EX{int(t[2:])}"
    m = re.search(r"(\d+)", t)
    return f"EX{int(m.group(1))}" if m else t


def _fingerabdruck(werkzeug: str, werte: dict[str, Any]) -> str:
    roh = json.dumps({"w": werkzeug, **{k: v for k, v in werte.items() if k not in ("bestaetigung", "ctx")}},
                     sort_keys=True, default=str)
    return hashlib.sha256(roh.encode()).hexdigest()


def _zweistufig(werkzeug: str, werte: dict[str, Any], vorschau: str, ausfuehren: Any, *, darf: bool,
                grund_gesperrt: str) -> dict[str, Any]:
    """Vorschau + Code, oder – mit gültigem Code für genau diese Werte – ausführen."""
    if not darf:
        return {"gespeichert": False, "fehler": grund_gesperrt}
    jetzt = time.time()
    for c, (_, bis) in list(_CODES.items()):
        if bis < jetzt:
            _CODES.pop(c, None)
    fp = _fingerabdruck(werkzeug, werte)
    code = werte.get("bestaetigung") or ""
    if not code:
        neu = secrets.token_hex(3)
        _CODES[neu] = (fp, jetzt + GUELTIG_S)
        return {"gespeichert": False, "vorschau": vorschau, "bestaetigung": neu,
                "hinweis": "Noch nichts gespeichert. Vorschau dem Benutzer zeigen; nur nach seinem Ja dasselbe "
                           f"Werkzeug mit denselben Werten und bestaetigung='{neu}' aufrufen (10 Minuten gültig)."}
    eintrag = _CODES.get(code)
    if eintrag is None or eintrag[0] != fp:
        return {"gespeichert": False, "fehler": "Bestätigungscode ungültig, abgelaufen oder die Werte haben sich "
                                                "geändert – bitte erneut ohne Code aufrufen und neu bestätigen lassen."}
    _CODES.pop(code, None)
    try:
        ergebnis = ausfuehren()
    except Exception as e:                     # fachliche Fehler (z. B. Satz schon eingebaut) zurückgeben
        return {"gespeichert": False, "fehler": str(e)}
    return {"gespeichert": True, "ergebnis": _j(ergebnis)}


def baue_mcp(d: Any) -> Any:
    """d = app.state.ramex (Repos, Konfiguration, Hallenplan-Helfer aus der Weboberfläche)."""
    from mcp.server.mcpserver import MCPServer
    from mcp.types import ToolAnnotations

    cfg = d.cfg
    darf_schreiben = bool(cfg.mcp_schreiben) and not d.repo.nur_lesen
    gesperrt = ("Ändern über den Chat ist ausgeschaltet ([mcp] schreiben = false in ramex.toml)"
                if not cfg.mcp_schreiben else "RAMEX läuft im Lesemodus – Ändern ist gesperrt")
    lesen = ToolAnnotations(readOnlyHint=True, openWorldHint=False)
    schreiben = ToolAnnotations(readOnlyHint=False, destructiveHint=False, openWorldHint=False)
    srv = MCPServer("RAMEX", instructions=ANLEITUNG, version="1")

    def benutzer(ctx: Context | None) -> str:
        try:
            h = ctx.headers if ctx is not None else None
        except Exception:
            h = None
        name = (h or {}).get("x-ramex-benutzer") or (h or {}).get("X-Ramex-Benutzer") or ""
        return (name.strip()[:80] or "chat") + " (Chat)"

    def bereich(name: str = "") -> dict[str, Any]:
        bereiche = d.halle["plan_bereiche"]()
        if not bereiche:
            raise RamexFehler("Kein Hallenplan angelegt")
        if name:
            for b in bereiche:
                if name.lower() in b["name"].lower():
                    return b
        return bereiche[0]

    def anlage(text: str) -> Any:
        a = d.stamm.anlage(_anlage_key(text))
        if a is None:
            raise RamexFehler(f"Extruder „{text}“ unbekannt")
        return a

    def kachel_info(k: dict[str, Any]) -> dict[str, Any]:
        st, sig, b = k["status"], k["sig"], k["belegung"]
        return {
            "extruder": k["anlage"].key, "maschinennr": k["anlage"].maschinennr,
            "betrieb": sig.betrieb.text if sig else (b.status if b and b.status else "unbekannt"),
            "seit": (sig.seit if sig else k.get("bel_seit")),
            "stillstandsgrund": sig.grund if sig else None,
            "laufanteil_8h_prozent": k["lauf"],
            "messstatus": st.zustand.text if st else None,
            "naechste_messung": st.faellig_um if st else None,
            "fa": b.fa if b else None, "teilenummer": (b.teilenummer if b and b.teilenummer else
                                                       (st.messung.teilenummer if st and st.messung else None)),
            "belegung_status": b.status if b else None, "folge_fa": b.folge_fa if b else None,
            "offene_laborpruefungen": k["offen"],
            "rohrsatz": (k["rohr"]["BEZEICHNUNG"] if k["rohr"] else None),
            "rohr_standzeit_prozent": (k["rohr"]["standzeit"].prozent if k["rohr"] else None),
        }

    # ================================================================ Lesen
    @srv.tool(annotations=lesen)
    def hallenstatus(bereich_name: str = "") -> dict[str, Any]:
        """Alle Extruder auf einen Blick: läuft/steht (seit wann, Grund), Laufzeitanteil der letzten 8 h,
        Messstatus und nächste fällige Messung, FA/Teil, offene Laborprüfungen, Rohr-Standzeit."""
        b = bereich(bereich_name)
        dd = d.halle["daten"](b)
        return _j({"bereich": b["name"], "stand": dd["stand"], "laufen": dd["laufen"], "stehen": dd["stehen"],
                   "extruder": [kachel_info(k) for k in sorted(dd["kacheln"], key=lambda k: k["reihe"])]})

    @srv.tool(annotations=lesen)
    def extruder(extruder: str) -> dict[str, Any]:
        """Ein Extruder im Detail: Status, Belegung, Rohrsatz, letzte Messungen, offene Laborprüfungen,
        geplante Aufträge mit Terminprognose."""
        a = anlage(extruder)
        b = next((x for x in d.halle["plan_bereiche"]() if x["id"] == a.bereich_id), None)
        info: dict[str, Any] = {"extruder": a.key, "name": a.name, "maschinennr": a.maschinennr,
                                "arbeitsplatz": a.arbeitsplatz, "werkzeuge": a.werkzeuge}
        if b is not None:
            dd = d.halle["daten"](b)
            k = next((k for k in dd["kacheln"] if k["anlage"].key == a.key), None)
            if k:
                info.update(kachel_info(k))
            info["offene_pruefungen"] = [{"pid": p["PROBEID"], "pruefung": p["PRUEFMETHODE"], "status": p["STATUS"],
                                          "seit": p["ANGELEGT_AM"]} for p in dd["offen"].get(a.key, [])]
        if d.belegung is not None:
            bl = d.belegung.fuer(a.key)
            info["belegung"] = {k: getattr(bl, k) for k in ("status", "fa", "teilenummer", "rohstoff", "rohre",
                                                            "werkzeugmasse", "info", "folge_fa", "folge_fa_manuell",
                                                            "prio", "stundenleistung", "geaendert_am")}
        try:
            info["letzte_messungen"] = [{"datum": m.datum, "teilenummer": m.teilenummer, "nio": m.nio}
                                        for m in d.halle["messungen"](a, 5)]
        except Exception:
            pass
        if d.planung is not None:
            info["geplant"] = [x for x in planung(extruder=a.key)["auftraege"] if x["extruder"] == a.key]
        return _j(info)

    @srv.tool(annotations=lesen)
    def jetzt_zu_tun(bereich_name: str = "") -> dict[str, Any]:
        """Was die Schicht jetzt tun muss, nach Dringlichkeit: fällige/überfällige Messungen, n.i.O. nachmessen,
        Stillstände ohne Grund, Rohre an der Standzeit, offene Laborprüfungen, gesperrte Lagerfächer, Druck offen."""
        b = bereich(bereich_name)
        dd = d.halle["daten"](b)
        return _j({"aufgaben": [{"extruder": x["anlage"], "aufgabe": x["text"],
                                 "dringlichkeit": ["sofort", "hoch", "bald", "info"][min(x["prio"], 3)]}
                                for x in d.halle["aufgaben"](dd, b)]})

    @srv.tool(annotations=lesen)
    def messplan(stunden: int = 8, bereich_name: str = "") -> dict[str, Any]:
        """Wann an welchem Extruder in den nächsten Stunden gemessen werden muss."""
        b = bereich(bereich_name)
        dd = d.halle["daten"](b)
        bis = dd["jetzt"] + dt.timedelta(hours=max(1, min(stunden, 24)))
        out = []
        for z in d.halle["messplan"](dd):
            zeiten = [m["zeit"] for m in z["marken"] if m["zeit"] <= bis]
            ueber = any(m["art"] == "ueber" for m in z["marken"])
            out.append({"extruder": z["anlage"].key, "intervall_h": z["intervall"], "ueberfaellig": ueber,
                        "messungen": zeiten})
        return _j({"bis": bis, "extruder": out})

    @srv.tool(annotations=lesen)
    def planung(extruder: str = "", nur_kritisch: bool = False) -> dict[str, Any]:
        """Offene Fertigungsaufträge in Prio-Reihenfolge mit Termin, Terminprognose (fertig ca.), Hinweisen
        (Termin verfehlt, läuft, als Folge eingeplant …). nur_kritisch=True: nur Aufträge, die ihren Termin verfehlen."""
        if d.planung is None:
            raise RamexFehler("Planung nicht eingerichtet")
        from .prognose import fuer_planung
        auftr = d.planung.auftraege(stamm=d.stamm, belegung=d.belegung)
        frei = fuer_planung(cfg=cfg, stamm=d.stamm, belegung=d.belegung, ablieferung=d.ablieferung, mess=d.mess,
                            auftraege=auftr)
        key = _anlage_key(extruder) if extruder else ""
        out = []
        for a in auftr:
            if key and a.extruder != key:
                continue
            if nur_kritisch and not (a.prognose_verfehlt or a.termin_art == "err"):
                continue
            p = a.prognose
            out.append({"prio": a.prio, "fa": a.fa, "teilenummer": a.teilenummer, "extruder": a.extruder,
                        "termin": a.termin, "menge": a.menge, "fertig_ca": p.ende if p else None,
                        "prognose_fehlt": p.fehlt if p else None, "laeuft_auf": a.laeuft_auf or None,
                        "hinweise": [h.text for h in a.hinweise]})
        return _j({"auftraege": out, "extruder_frei_ab": {k: v for k, v in frei.items() if not key or k == key}})

    @srv.tool(annotations=lesen)
    def lager(lager_name: str = "") -> dict[str, Any]:
        """Stangenlager: Bestand (Stück, Meter), freigegeben / ausstehend / gesperrt, Ausschussquote 30 Tage mit
        Gründen, Bestand je Teil, gesperrte Fächer."""
        if d.lager is None:
            raise RamexFehler("Lager nicht eingerichtet")
        liste = d.lager.lager_liste()
        lg = next((x for x in liste if lager_name.lower() in x["NAME"].lower()), None) if lager_name else (liste[0] if liste else None)
        if lg is None:
            return {"lager": [x["NAME"] for x in liste], "fehler": "Lager nicht gefunden"}
        k = d.lager.kennzahlen(lg["ID"])
        gesperrt = [{"fach": f"{r}-{s}", "stueck": f.stueck, "teile": sorted({b.teilenummer for b in f.buchungen}),
                     "grund": "; ".join({b.pruef_text for b in f.buchungen})}
                    for (r, s), f in d.lager.faecher(lg["ID"]).items() if f.status == "nio"]
        return _j({"lager": lg["NAME"], "meter": k["meter"], "stueck": k["stueck"], "freigegeben_m": k["io"],
                   "ausstehend_m": k["ausstehend"] + k["ohne"], "gesperrt_m": k["nio"],
                   "ausschussquote_30t_prozent": k["quote"], "ausschussgruende": k["gruende"],
                   "je_teil": k["je_teil"], "gesperrte_faecher": gesperrt,
                   "wagen_stueck": sum(b.stueck for b in k["wagen"])})

    @srv.tool(annotations=lesen)
    def rohre(suche: str = "", zustand: str = "") -> dict[str, Any]:
        """Rohrsätze mit Zustand, Ort/Extruder, Metern und Standzeit. zustand: aktiv, neu, gebraucht,
        bereit_sandstrahlen, entsorgt. suche: Bezeichnung, Auftrag, Material."""
        if d.rohre is None:
            raise RamexFehler("Rohrverwaltung nicht eingerichtet")
        saetze = d.rohre.saetze(zustand=zustand, suche=suche, limit=60)
        return _j({"anzahl": len(saetze), "saetze": [
            {"id": s["ID"], "bezeichnung": s["BEZEICHNUNG"], "zustand": s["ZUSTAND"], "ort": s["ORT"],
             "extruder": s["ANLAGE"], "meter_zyklus": s["METER_ZYKLUS"], "sandstrahlungen": s["SANDSTRAHLUNGEN"],
             "standzeit_prozent": s["standzeit"].prozent} for s in saetze]})

    @srv.tool(annotations=lesen)
    def ablieferungen(tage: int = 90, extruder: str = "", fa: str = "") -> dict[str, Any]:
        """Liefermengen, Ausschuss und Rohstoff Ist/Soll – gesamt, je Extruder und je Auftrag."""
        if d.ablieferung is None:
            raise RamexFehler("Ablieferungen nicht eingerichtet")
        a = d.ablieferung.auswertung(von=dt.date.today() - dt.timedelta(days=max(1, tage)),
                                     anlage=_anlage_key(extruder) if extruder else "", suche=fa)
        g = a["gesamt"]

        def s(x: Any) -> dict[str, Any]:
            return {"geliefert": x.menge, "ausschuss": x.ausschuss, "quote_prozent": x.quote,
                    "rohstoff_abweichung_prozent": x.roh_abweichung}
        return _j({"gesamt": s(g), "je_extruder": {k: s(v) for k, v in a["extruder"]},
                   "je_auftrag": [{"fa": f, "teil": x["teil"], "extruder": x["anlage"], "soll": x["soll"],
                                   "letzte_lieferung": x["datum"], "nur_teillieferungen": x["offen"], **s(x["summe"])}
                                  for f, x in a["auftraege"][:25]]})

    @srv.tool(annotations=lesen)
    def probe(pid_oder_suche: str) -> dict[str, Any]:
        """Probe (PID) mit Prüfaufträgen und Status – oder Suche nach Charge, Teil, Auftrag."""
        p = d.repo.probe(pid_oder_suche.strip())
        if p:
            return _j({"probe": p, "pruefauftraege": d.repo.pruefauftraege(p["PROBEID"])})
        return _j({"treffer": d.repo.suche_proben(pid_oder_suche, limit=15)})

    @srv.tool(annotations=lesen)
    def teil(teilenummer: str) -> dict[str, Any]:
        """Stammdaten eines Teils: Material, mögliche Extruder, Werkzeug, Rohre, Stundenleistung, Messintervall."""
        from .stammdaten import RX_TEIL
        t = d.stamm.zeile(RX_TEIL, teilenummer.strip())
        return _j(t or {"fehler": "Teil nicht gefunden",
                        "aehnlich": [x["TEILENUMMER"] for x in d.stamm.teile(teilenummer, limit=10)]})

    # ================================================================ Ändern (zweistufig)
    def zweistufig(name: str, werte: dict[str, Any], vorschau: str, ausfuehren: Any) -> dict[str, Any]:
        return _zweistufig(name, werte, vorschau, ausfuehren, darf=darf_schreiben, grund_gesperrt=gesperrt)

    @srv.tool(annotations=schreiben)
    def belegung_setzen(extruder: str, status: str = "", fa: str = "", teilenummer: str = "", folge_fa: str = "",
                        stundenleistung: str = "", info: str = "", bestaetigung: str = "",
                        ctx: Context | None = None) -> dict[str, Any]:
        """Belegung eines Extruders ändern (nur die angegebenen Felder). status z. B. Läuft, Werkzeugwechsel,
        Störung, Fehlender Rohstoff, Anlauf neuer FA, Materialprüfung, Steht. Zweistufig mit Bestätigung."""
        a = anlage(extruder)
        if d.belegung is None:
            raise RamexFehler("Belegung nicht eingerichtet")
        felder = {k: v for k, v in {"status": status, "fa": fa, "teilenummer": teilenummer, "folge_fa": folge_fa,
                                    "stundenleistung": stundenleistung, "info": info}.items() if v != ""}
        if not felder:
            raise RamexFehler("Nichts zu ändern angegeben")
        if status:
            liste = cfg.belegung_status or __import__("ramex.belegung", fromlist=["STATUS_STANDARD"]).STATUS_STANDARD
            treffer = next((s for s in liste if s.lower() == status.lower()), None)
            if treffer is None:
                raise RamexFehler(f"Unbekannter Status „{status}“. Möglich: {', '.join(liste)}")
            felder["status"] = treffer
        alt = d.belegung.fuer(a.key)
        vorschau = f"Belegung {a.key}: " + ", ".join(f"{k} {getattr(alt, k) or '–'} → {v}" for k, v in felder.items())
        werte = {"extruder": a.key, **felder, "bestaetigung": bestaetigung}
        return zweistufig("belegung_setzen", werte, vorschau,
                          lambda: (d.belegung.speichern(a.key, felder, benutzer=benutzer(ctx), quelle="chat")
                                   and f"{a.key} gespeichert") or "keine Änderung")

    @srv.tool(annotations=schreiben)
    def folge_fa_setzen(fa: str, extruder: str = "", bestaetigung: str = "", ctx: Context | None = None) -> dict[str, Any]:
        """Einen Auftrag als Folge-FA eines Extruders eintragen (Belegung). Ohne extruder: der in der Planung
        eingeplante Extruder. Zweistufig mit Bestätigung."""
        if d.belegung is None:
            raise RamexFehler("Belegung nicht eingerichtet")
        ziel = _anlage_key(extruder) if extruder else ""
        if not ziel and d.planung is not None:
            a = d.planung.auftrag(fa.strip(), stamm=d.stamm)
            ziel = a.extruder if a else ""
        if not ziel:
            raise RamexFehler("Extruder angeben (FA ist in der Planung keinem Extruder zugeordnet)")
        anlage(ziel)
        alt = d.belegung.fuer(ziel).folge_fa or "–"
        return zweistufig("folge_fa_setzen", {"fa": fa.strip(), "extruder": ziel, "bestaetigung": bestaetigung},
                          f"Folge-FA {ziel}: {alt} → {fa.strip()}",
                          lambda: (d.belegung.speichern(ziel, {"folge_fa": fa.strip()}, benutzer=benutzer(ctx),
                                                        quelle="chat") and f"Folge-FA {ziel} = {fa.strip()}")
                          or "keine Änderung")

    @srv.tool(annotations=schreiben)
    def auftrag_planen(fa: str, teilenummer: str = "", extruder: str = "", arbeitsplatz: str = "", termin: str = "",
                       menge: str = "", anmerkung: str = "", bestaetigung: str = "",
                       ctx: Context | None = None) -> dict[str, Any]:
        """Auftrag in die Planung aufnehmen oder ändern (ans Ende der Reihenfolge). termin als TT.MM.JJJJ.
        Zweistufig mit Bestätigung."""
        if d.planung is None:
            raise RamexFehler("Planung nicht eingerichtet")
        werte = {k: v for k, v in {"teilenummer": teilenummer, "anlage": _anlage_key(extruder) if extruder else "",
                                   "arbeitsplatz": arbeitsplatz, "termin": termin, "menge": menge,
                                   "anmerkung": anmerkung}.items() if v != ""}
        vorhanden = d.planung.auftrag(fa.strip()) is not None
        vorschau = (f"{'Ändern' if vorhanden else 'Neu einplanen'}: FA {fa.strip()} – "
                    + ", ".join(f"{k} {v}" for k, v in werte.items()))
        return zweistufig("auftrag_planen", {"fa": fa.strip(), **werte, "bestaetigung": bestaetigung}, vorschau,
                          lambda: d.planung.speichern(fa.strip(), werte, neu=not vorhanden, benutzer=benutzer(ctx)))

    @srv.tool(annotations=schreiben)
    def auftrag_verschieben(fa: str, richtung: str, schritte: int = 1, bestaetigung: str = "") -> dict[str, Any]:
        """Auftrag in der Prio-Reihenfolge nach 'oben' oder 'unten' schieben. Zweistufig mit Bestätigung."""
        if d.planung is None:
            raise RamexFehler("Planung nicht eingerichtet")
        r = -1 if richtung.lower().startswith(("o", "h", "v")) else 1
        n = max(1, min(schritte, 50))

        def los() -> str:
            for _ in range(n):
                d.planung.verschieben(fa.strip(), r)
            return f"FA {fa.strip()} {n}× nach {'oben' if r < 0 else 'unten'}"
        return zweistufig("auftrag_verschieben", {"fa": fa.strip(), "r": r, "n": n, "bestaetigung": bestaetigung},
                          f"FA {fa.strip()} um {n} Position(en) nach {'oben' if r < 0 else 'unten'} schieben", los)

    @srv.tool(annotations=schreiben)
    def auftrag_erledigen(fa: str, bestaetigung: str = "", ctx: Context | None = None) -> dict[str, Any]:
        """Auftrag in der Planung als erledigt markieren. Zweistufig mit Bestätigung."""
        if d.planung is None or d.planung.auftrag(fa.strip()) is None:
            raise RamexFehler(f"FA {fa} ist nicht in der Planung")
        return zweistufig("auftrag_erledigen", {"fa": fa.strip(), "bestaetigung": bestaetigung},
                          f"FA {fa.strip()} als erledigt markieren",
                          lambda: d.planung.erledigen(fa.strip(), True, benutzer(ctx)) or f"FA {fa.strip()} erledigt")

    def satz_finden(satz: str) -> dict[str, Any]:
        if d.rohre is None:
            raise RamexFehler("Rohrverwaltung nicht eingerichtet")
        if satz.strip().isdigit():
            s = d.rohre.satz(int(satz.strip()))
            if s:
                return s
        treffer = [s for s in d.rohre.saetze(suche=satz.strip(), limit=10)
                   if s["BEZEICHNUNG"].lower() == satz.strip().lower()] or d.rohre.saetze(suche=satz.strip(), limit=10)
        if len(treffer) != 1:
            raise RamexFehler(f"Rohrsatz „{satz}“ nicht eindeutig: " +
                              (", ".join(f"{s['ID']}={s['BEZEICHNUNG']}" for s in treffer) or "kein Treffer"))
        return treffer[0]

    @srv.tool(annotations=schreiben)
    def rohrsatz_aktion(satz: str, aktion: str, extruder: str = "", meter: str = "", auftrag: str = "",
                        material: str = "", grund: str = "", bemerkung: str = "", bestaetigung: str = "",
                        ctx: Context | None = None) -> dict[str, Any]:
        """Aktion an einem Rohrsatz (satz = ID oder Bezeichnung). aktion: einbauen, strahlen_einbauen, ausbauen,
        umbauen, meter, auftrag, einlagern, strahlen_einlagern, entsorgen. meter = produzierte Meter seit der
        letzten Meldung (bei ausbauen/meter). Zweistufig mit Bestätigung."""
        from .web.rohre import AKTIONEN
        if aktion not in AKTIONEN:
            raise RamexFehler(f"Unbekannte Aktion. Möglich: {', '.join(AKTIONEN)}")
        s = satz_finden(satz)
        ex = _anlage_key(extruder) if extruder else ""
        vorschau = (f"Rohrsatz {s['BEZEICHNUNG']} (ID {s['ID']}, jetzt {s['ZUSTAND']}, {s['ORT']}): {AKTIONEN[aktion]}"
                    + (f" in {ex}" if ex else "") + (f", {meter} m" if meter else "")
                    + (f", Auftrag {auftrag}" if auftrag else "") + (f", Grund {grund}" if grund else ""))
        werte = {"satz": s["ID"], "aktion": aktion, "extruder": ex, "meter": meter, "auftrag": auftrag,
                 "material": material, "grund": grund, "bemerkung": bemerkung, "bestaetigung": bestaetigung}
        return zweistufig("rohrsatz_aktion", werte, vorschau, lambda: d.rohre.aktion(
            s["ID"], aktion, anlage=ex, auftrag=auftrag, material=material, meter=meter or None, grund=grund,
            bemerkung=bemerkung or None, benutzer=benutzer(ctx), quelle="chat"))

    @srv.tool(annotations=schreiben)
    def rohrwechsel(extruder: str, neuer_satz: str, meter_alter_satz: str = "", sandstrahlen: bool = False,
                    auftrag: str = "", bestaetigung: str = "", ctx: Context | None = None) -> dict[str, Any]:
        """Rohrwechsel in einem Schritt: eingebauten Satz ausbauen (mit den gelaufenen Metern), neuen Satz
        einbauen (optional vorher sandstrahlen). Zweistufig mit Bestätigung."""
        if d.rohre is None:
            raise RamexFehler("Rohrverwaltung nicht eingerichtet")
        a = anlage(extruder)
        alt = d.rohre.eingebaut_in(a.key)
        neu = satz_finden(neuer_satz)
        vorschau = (f"{a.key}: " + (f"{alt['BEZEICHNUNG']} ausbauen" + (f" ({meter_alter_satz} m)" if meter_alter_satz else "")
                                    if alt else "kein Satz eingebaut") +
                    f", dann {neu['BEZEICHNUNG']} {'sandstrahlen und ' if sandstrahlen else ''}einbauen")

        def los() -> str:
            texte = []
            if alt:
                texte.append(d.rohre.aktion(alt["ID"], "ausbauen", meter=meter_alter_satz or None,
                                            benutzer=benutzer(ctx), quelle="chat"))
            texte.append(d.rohre.aktion(neu["ID"], "strahlen_einbauen" if sandstrahlen else "einbauen", anlage=a.key,
                                        auftrag=auftrag, benutzer=benutzer(ctx), quelle="chat"))
            return " · ".join(texte)
        return zweistufig("rohrwechsel", {"extruder": a.key, "neu": neu["ID"], "m": meter_alter_satz,
                                          "s": sandstrahlen, "auftrag": auftrag, "bestaetigung": bestaetigung},
                          vorschau, los)

    @srv.tool(annotations=schreiben)
    def stillstandsgrund_setzen(extruder: str, grund: str, bemerkung: str = "", bestaetigung: str = "",
                                ctx: Context | None = None) -> dict[str, Any]:
        """Grund für den aktuellen Stillstand eines Extruders eintragen. Zweistufig mit Bestätigung."""
        if d.still is None:
            raise RamexFehler("Stillstandsgründe nicht eingerichtet")
        a = anlage(extruder)
        treffer = next((g for g in cfg.stillstandsgruende if g.lower() == grund.lower()), None)
        if treffer is None:
            raise RamexFehler(f"Unbekannter Grund. Möglich: {', '.join(cfg.stillstandsgruende)}")
        return zweistufig("stillstandsgrund_setzen", {"extruder": a.key, "grund": treffer, "b": bemerkung,
                                                      "bestaetigung": bestaetigung},
                          f"{a.key}: Stillstandsgrund „{treffer}“" + (f" ({bemerkung})" if bemerkung else ""),
                          lambda: d.still.setze(a.key, treffer, bemerkung=bemerkung, benutzer=benutzer(ctx),
                                                erlaubt=cfg.stillstandsgruende) or "gespeichert")

    @srv.tool(annotations=schreiben)
    def einlagern(fach: str, teilenummer: str, meter: str = "", stueck: str = "", extruder: str = "", charge: str = "",
                  auftrag: str = "", lager_name: str = "", bestaetigung: str = "", ctx: Context | None = None) -> dict[str, Any]:
        """Produzierte Stangen einlagern. fach = 'Reihe-Spalte' (z. B. 2-5) oder 'wagen'. Probe wird über
        Charge/Auftrag automatisch zugeordnet. Zweistufig mit Bestätigung."""
        if d.lager is None:
            raise RamexFehler("Lager nicht eingerichtet")
        liste = d.lager.lager_liste()
        lg = next((x for x in liste if lager_name.lower() in x["NAME"].lower()), None) if lager_name else (liste[0] if liste else None)
        if lg is None:
            raise RamexFehler("Lager nicht gefunden")
        if fach.strip().lower() == "wagen":
            reihe = spalte = None
        else:
            m = re.fullmatch(r"\s*(\d+)\s*[-/ ,]\s*(\d+)\s*", fach)
            if not m:
                raise RamexFehler("Fach als Reihe-Spalte angeben, z. B. 2-5, oder 'wagen'")
            reihe, spalte = int(m.group(1)), int(m.group(2))
        ex = _anlage_key(extruder) if extruder else ""
        vorschau = (f"{lg['NAME']}, {'Wagen' if reihe is None else f'Fach {reihe}-{spalte}'}: Teil {teilenummer}, "
                    f"{(meter + ' m') if meter else (stueck + ' Stk')}" + (f", {ex}" if ex else "") +
                    (f", Charge {charge}" if charge else "") + (f", FA {auftrag}" if auftrag else ""))
        werte = {"lager": lg["ID"], "r": reihe, "s": spalte, "teil": teilenummer, "meter": meter, "stueck": stueck,
                 "ex": ex, "charge": charge, "fa": auftrag, "bestaetigung": bestaetigung}
        return zweistufig("einlagern", werte, vorschau, lambda: "Buchung " + str(d.lager.einlagern(
            lg["ID"], reihe=reihe, spalte=spalte, anlage=ex, auftrag=auftrag, teilenummer=teilenummer, charge=charge,
            meter=meter or None, stueck=stueck or None, benutzer=benutzer(ctx), quelle="chat")))

    @srv.tool(annotations=schreiben)
    def ablieferung_erfassen(fa: str, menge: str, ausschuss: str = "0", teillieferung: bool = False,
                             teilenummer: str = "", extruder: str = "", bemerkung: str = "", bestaetigung: str = "",
                             ctx: Context | None = None) -> dict[str, Any]:
        """Ablieferung zu einem FA erfassen. Ohne Teillieferung wird der Auftrag in der Planung abgeschlossen.
        Teil/Extruder werden aus der Planung ergänzt. Zweistufig mit Bestätigung."""
        if d.ablieferung is None:
            raise RamexFehler("Ablieferungen nicht eingerichtet")
        pa = d.planung.auftrag(fa.strip(), stamm=d.stamm) if d.planung is not None else None
        teil_ = teilenummer or (pa.teilenummer if pa else "")
        ex = _anlage_key(extruder) if extruder else (pa.extruder if pa else "")
        vorschau = (f"Ablieferung FA {fa.strip()}: {menge} geliefert, {ausschuss} Ausschuss"
                    + (f", Teil {teil_}" if teil_ else "") + (f", {ex}" if ex else "")
                    + (" (Teillieferung)" if teillieferung else (" – Auftrag wird in der Planung abgeschlossen" if pa else "")))

        def los() -> str:
            d.ablieferung.speichern(None, {"fa": fa.strip(), "menge": menge, "ausschuss": ausschuss,
                                           "teillieferung": teillieferung, "teilenummer": teil_, "anlage": ex,
                                           "bemerkung": bemerkung, "name": benutzer(ctx)}, benutzer=benutzer(ctx))
            if pa and not teillieferung:
                d.planung.erledigen(fa.strip(), True, benutzer(ctx))
            return "Ablieferung gespeichert"
        return zweistufig("ablieferung_erfassen", {"fa": fa.strip(), "menge": menge, "a": ausschuss,
                                                   "t": teillieferung, "teil": teil_, "ex": ex, "b": bemerkung,
                                                   "bestaetigung": bestaetigung}, vorschau, los)

    return srv


def einhaengen(app: Any) -> bool:
    """MCP unter /mcp/ in die Weboberfläche hängen (inkl. API-Schlüssel und Lebenszyklus). False, wenn das
    Paket 'mcp' fehlt."""
    try:
        from mcp.server.transport_security import TransportSecuritySettings
    except ImportError:
        log.info("Paket 'mcp' nicht installiert – MCP-Schnittstelle aus")
        return False
    from contextlib import asynccontextmanager

    d = app.state.ramex
    srv = baue_mcp(d)
    mcp_app = srv.streamable_http_app(streamable_http_path="/", stateless_http=True, json_response=True,
                                      transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False))
    schluessel = d.cfg.mcp_schluessel or d.cfg.api_schluessel

    async def mit_schluessel(scope: Any, receive: Any, send: Any) -> None:
        if scope["type"] == "http" and schluessel:
            h = {k.decode().lower(): v.decode() for k, v in scope.get("headers", [])}
            gegeben = h.get("x-api-key") or h.get("authorization", "").removeprefix("Bearer ").strip()
            if not (gegeben and secrets.compare_digest(gegeben, schluessel)):
                await send({"type": "http.response.start", "status": 401,
                            "headers": [(b"content-type", b"application/json")]})
                await send({"type": "http.response.body", "body": b'{"detail":"API-Schluessel fehlt oder ist falsch"}'})
                return
        await mcp_app(scope, receive, send)

    app.mount("/mcp", mit_schluessel)
    alt = app.router.lifespan_context

    @asynccontextmanager
    async def lebenszyklus(a: Any) -> Any:
        async with mcp_app.router.lifespan_context(mcp_app):
            async with alt(a) as zustand:
                yield zustand
    app.router.lifespan_context = lebenszyklus
    app.state.mcp = srv
    if not schluessel:
        log.warning("MCP ohne API-Schlüssel – nur im geschützten Werksnetz betreiben ([mcp] schluessel setzen)")
    return True
