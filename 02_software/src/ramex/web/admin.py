"""Stammdatenpflege im Browser: /stammdaten (geschützt mit admin_passwort aus der ramex.toml).

Alle Formulare laufen über eine generische Vorlage (stamm_form.html); jede Entität beschreibt nur
ihre Felder. Gespeichert wird über StammdatenRepo, das auch die Prüfung der Eingaben übernimmt.
"""
from __future__ import annotations

import hashlib
import hmac
import logging
import secrets
import tempfile
from pathlib import Path
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, Depends, HTTPException, Request, UploadFile
from fastapi.responses import RedirectResponse
from fastapi.security import HTTPBasic, HTTPBasicCredentials

from .. import pruefplan as pp
from ..config import Konfig
from ..proben import testdruck
from ..stammdaten import (RX_ABTEILUNG, RX_ANLAGE, RX_BEREICH, RX_DRUCKER, RX_TEIL, StammdatenFehler,
                          StammdatenRepo)

log = logging.getLogger(__name__)
_basic = HTTPBasic(auto_error=False, realm="RAMEX Stammdaten")


def _feld(name: str, label: str, wert: Any = "", typ: str = "text", *, pflicht: bool = False,
          optionen: list[tuple[str, str]] | None = None, hinweis: str = "", nur_lesen: bool = False) -> dict[str, Any]:
    return {"name": name, "label": label, "wert": "" if wert is None else wert, "typ": typ, "pflicht": pflicht,
            "optionen": optionen or [], "hinweis": hinweis, "nur_lesen": nur_lesen}


ADMIN_COOKIE = "ramex_admin"
ANMELDUNG_STUNDEN = 12


class AnmeldungNoetig(Exception):
    """Nicht angemeldet: Browser auf /anmelden umleiten (statt Passwortfenster, das iPads oft nicht zeigen)."""
    def __init__(self, weiter: str):
        self.weiter = weiter


def admin_token(cfg: Konfig) -> str:
    """Cookie-Wert: aus dem Passwort abgeleitet – ändert sich das Passwort, sind alle Anmeldungen ungültig."""
    schluessel = hashlib.sha256(("ramex-admin:" + cfg.admin_passwort).encode()).digest()
    return hmac.new(schluessel, b"admin", hashlib.sha256).hexdigest()


def ist_admin(cfg: Konfig, request: Request, cred: HTTPBasicCredentials | None = None) -> bool:
    if not cfg.admin_passwort:
        return False
    if cred is not None and secrets.compare_digest(cred.password.encode(), cfg.admin_passwort.encode()):
        return True          # Skripte/Tests: HTTP Basic weiterhin möglich
    return secrets.compare_digest(request.cookies.get(ADMIN_COOKIE, ""), admin_token(cfg))


def admin_abhaengigkeit(cfg: Konfig) -> Callable[..., None]:
    """Schutz für Stammdaten und Korrekturen: Anmeldeseite mit Cookie, Passwort aus RAMEX_ADMIN_PASSWORT."""
    def admin(request: Request, cred: HTTPBasicCredentials | None = Depends(_basic)) -> None:
        if ist_admin(cfg, request, cred):
            return
        if request.method == "GET":
            raise AnmeldungNoetig(str(request.url.path) + (f"?{request.url.query}" if request.url.query else ""))
        raise AnmeldungNoetig(str(request.url.path))
    return admin


def anmelde_router(cfg: Konfig, seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter()

    def sicheres_ziel(weiter: str) -> str:
        return weiter if weiter.startswith("/") and not weiter.startswith("//") else "/stammdaten"

    @r.get("/anmelden")
    def anmelden(request: Request, weiter: str = "/stammdaten"):
        return seite(request, "anmelden.html", weiter=sicheres_ziel(weiter), gesperrt=not cfg.admin_passwort,
                     angemeldet=ist_admin(cfg, request))

    @r.post("/anmelden")
    async def anmelden_pruefen(request: Request):
        f = await request.form()
        weiter = sicheres_ziel(str(f.get("weiter", "/stammdaten")))
        pw = str(f.get("passwort", ""))
        if not cfg.admin_passwort or not secrets.compare_digest(pw.encode(), cfg.admin_passwort.encode()):
            log.warning("Fehlgeschlagene Anmeldung von %s", request.client.host if request.client else "?")
            return seite(request, "anmelden.html", weiter=weiter, gesperrt=not cfg.admin_passwort, angemeldet=False,
                         meldung=("err", "Passwort falsch.") if cfg.admin_passwort else None)
        antwort = RedirectResponse(weiter, status_code=303)
        antwort.set_cookie(ADMIN_COOKIE, admin_token(cfg), max_age=ANMELDUNG_STUNDEN * 3600, httponly=True,
                           samesite="lax")
        return antwort

    @r.post("/abmelden")
    def abmelden():
        antwort = RedirectResponse("/", status_code=303)
        antwort.delete_cookie(ADMIN_COOKIE)
        return antwort

    return r


def admin_router(cfg: Konfig, stamm: StammdatenRepo, seite: Callable[..., Any]) -> APIRouter:
    admin = admin_abhaengigkeit(cfg)

    r = APIRouter(prefix="/stammdaten", dependencies=[Depends(admin)])

    def drucker_optionen(leer: str) -> list[tuple[str, str]]:
        return [("", leer)] + [(str(d["ID"]), d["NAME"] + ("" if d["AKTIV"] else " (deaktiviert)"))
                               for d in stamm.drucker_liste()]

    def bereich_optionen(leer: str | None = None) -> list[tuple[str, str]]:
        opts = [(str(b["ID"]), f'{b["ABTEILUNG"]} · {b["NAME"]}') for b in stamm.bereiche()]
        return ([("", leer)] if leer is not None else []) + opts

    def formular(request: Request, *, titel: str, aktion: str, felder: list[dict[str, Any]],
                 fehler: str | None = None, zurueck: str = "/stammdaten", extra: str = "",
                 test_aktion: str | None = None):
        return seite(request, "stamm_form.html", titel=titel, aktion=aktion, felder=felder, fehler=fehler,
                     zurueck=zurueck, extra=extra, test_aktion=test_aktion)

    def zurueck(url: str) -> RedirectResponse:
        return RedirectResponse(url + ("&" if "?" in url else "?") + "m=gespeichert", status_code=303)

    # ------------------------------------------------------------------ Übersicht
    def uebersicht_daten() -> dict[str, Any]:
        anlagen = stamm.anlagen()
        baum = []
        for abt in stamm.abteilungen():
            bereiche = []
            for b in [b for b in stamm.bereiche() if b["ABTEILUNG_ID"] == abt["ID"]]:
                bereiche.append({**b, "anlagen": [a for a in anlagen if a.bereich_id == b["ID"]]})
            baum.append({**abt, "bereiche": bereiche})
        return {"baum": baum, "drucker": stamm.drucker_liste(), "teile_anzahl": len(stamm.teile(limit=100000))}

    @r.get("")
    def uebersicht(request: Request):
        return seite(request, "stammdaten.html", **uebersicht_daten())

    # ------------------------------------------------------------------ Abteilung
    def abteilung_felder(w: dict[str, Any]) -> list[dict[str, Any]]:
        return [_feld("name", "Name", w.get("NAME"), pflicht=True),
                _feld("aktiv", "Aktiv", w.get("AKTIV", True), "checkbox")]

    @r.get("/abteilung/neu")
    def abteilung_neu(request: Request):
        return formular(request, titel="Neue Abteilung", aktion="/stammdaten/abteilung/neu", felder=abteilung_felder({}))

    @r.get("/abteilung/{id}")
    def abteilung_bearbeiten(request: Request, id: int):
        w = stamm.zeile(RX_ABTEILUNG, id) or _404("Abteilung")
        return formular(request, titel=f"Abteilung {w['NAME']}", aktion=f"/stammdaten/abteilung/{id}",
                        felder=abteilung_felder(w))

    @r.post("/abteilung/{id}")
    async def abteilung_speichern(request: Request, id: str):
        f = await request.form()
        try:
            stamm.speichere_abteilung(None if id == "neu" else int(id), name=f.get("name", ""),
                                      aktiv=bool(f.get("aktiv")))
        except StammdatenFehler as e:
            w = {"NAME": f.get("name"), "AKTIV": bool(f.get("aktiv"))}
            return formular(request, titel="Abteilung", aktion=f"/stammdaten/abteilung/{id}",
                            felder=abteilung_felder(w), fehler=str(e))
        return zurueck("/stammdaten")

    # ------------------------------------------------------------------ Bereich
    def bereich_felder(w: dict[str, Any]) -> list[dict[str, Any]]:
        return [
            _feld("name", "Name", w.get("NAME"), pflicht=True),
            _feld("abteilung_id", "Abteilung", w.get("ABTEILUNG_ID"), "select", pflicht=True,
                  optionen=[(str(a["ID"]), a["NAME"]) for a in stamm.abteilungen()]),
            _feld("drucker_id", "Labeldrucker", w.get("DRUCKER_ID"), "select",
                  optionen=drucker_optionen("Kein Drucker"),
                  hinweis="Gilt für alle Anlagen des Bereichs, die keinen eigenen Drucker haben."),
            _feld("lk_abteilung", "Abteilung in Leistungskennwerte", w.get("LK_ABTEILUNG"),
                  hinweis="Name in EKTB_Leistungskennwerte.Data.Abteilung, z. B. „Insel 4 RAM“. "
                          "Nur nötig für den Messintervall-Status im Hallenplan."),
            _feld("aktiv", "Aktiv", w.get("AKTIV", True), "checkbox"),
        ]

    @r.get("/bereich/neu")
    def bereich_neu(request: Request, abteilung: int | None = None):
        if not stamm.abteilungen():
            return RedirectResponse("/stammdaten/abteilung/neu", status_code=303)
        return formular(request, titel="Neuer Bereich", aktion="/stammdaten/bereich/neu",
                        felder=bereich_felder({"ABTEILUNG_ID": abteilung}))

    @r.get("/bereich/{id}")
    def bereich_bearbeiten(request: Request, id: int):
        w = stamm.zeile(RX_BEREICH, id) or _404("Bereich")
        return formular(request, titel=f"Bereich {w['NAME']}", aktion=f"/stammdaten/bereich/{id}",
                        felder=bereich_felder(w))

    @r.post("/bereich/{id}")
    async def bereich_speichern(request: Request, id: str):
        f = await request.form()
        try:
            stamm.speichere_bereich(None if id == "neu" else int(id), name=f.get("name", ""),
                                    abteilung_id=f.get("abteilung_id"), drucker_id=f.get("drucker_id"),
                                    lk_abteilung=f.get("lk_abteilung", ""), aktiv=bool(f.get("aktiv")))
        except StammdatenFehler as e:
            w = {"NAME": f.get("name"), "ABTEILUNG_ID": f.get("abteilung_id"), "DRUCKER_ID": f.get("drucker_id"),
                 "LK_ABTEILUNG": f.get("lk_abteilung"), "AKTIV": bool(f.get("aktiv"))}
            return formular(request, titel="Bereich", aktion=f"/stammdaten/bereich/{id}", felder=bereich_felder(w),
                            fehler=str(e))
        return zurueck("/stammdaten")

    # ------------------------------------------------------------------ Anlage
    def anlage_felder(w: dict[str, Any], neu: bool) -> list[dict[str, Any]]:
        pruef = w.get("PRUEFUNGEN") or [pp.FLACHZUG]
        if isinstance(pruef, str):
            pruef = pruef.split(",")
        return [
            _feld("key", "Kürzel", w.get("KEY"), pflicht=True,
                  hinweis="Kurz, z. B. EX3. Steht im Hallenplan und auf jedem Label. Beim Umbenennen ziehen Proben, "
                          "Stillstände und Rohrsätze mit; schon gedruckte Labels behalten das alte Kürzel."),
            _feld("name", "Name", w.get("NAME"), pflicht=True),
            _feld("bereich_id", "Bereich", w.get("BEREICH_ID"), "select", pflicht=True, optionen=bereich_optionen()),
            _feld("maschinennr", "Maschinennummer", w.get("MASCHINENNR"),
                  hinweis="Wie in der Messwerterfassung (ZeitArchiv.Maschine), z. B. 17469."),
            _feld("sap_nr", "SAP-Nummer", w.get("SAP_NR"), hinweis="Equipment- bzw. Anlagennummer in SAP."),
            _feld("bemerkung", "Bemerkung", w.get("BEMERKUNG"), hinweis="z. B. Typ, Baujahr, Besonderheiten."),
            _feld("arbeitsplatz", "Arbeitsplatz", w.get("ARBEITSPLATZ"), hinweis="SAP-Arbeitsplatz (Hierarchie), z. B. 18001."),
            _feld("werkzeuge", "Mögliche Werkzeuge", w.get("WERKZEUGE"), hinweis="z. B. 1/4/6/10/12-Fach."),
            _feld("pruefungen", "Ersatz-Prüfungen", pruef, "checkboxes",
                  optionen=[(m, m) for m in pp.PRUEFUNGEN],
                  hinweis="Normalerweise leer lassen: Die Prüfungen kommen aus den Grenzwerten in Stamm_Material "
                          "(Material/Verfahren) und Stamm_Teilenummer. Nur wenn ein Material dort fehlt, "
                          "werden diese gedruckt (leer = Flachzug)."),
            _feld("labels_pro_pruefung", "Labels je Prüfung", w.get("LABELS_PRO_PRUEFUNG", 1), "number"),
            _feld("drucker_id", "Eigener Drucker", w.get("DRUCKER_ID"), "select",
                  optionen=drucker_optionen("Drucker des Bereichs verwenden")),
            _feld("pos_x", "Hallenplan X", w.get("POS_X"), "number",
                  hinweis="Einfacher per Drag and Drop unter Stammdaten → Hallenplan bearbeiten. Leer = nicht im Plan."),
            _feld("pos_y", "Hallenplan Y", w.get("POS_Y"), "number"),
            _feld("mw_kommentar_esp", "Grund der ESP abfragen", w.get("MW_KOMMENTAR_ESP", True), "checkbox",
                  hinweis="Messwerterfassung: vor jeder Übertragung den Grund der Erststückprüfung wählen."),
            _feld("mw_zeitstempel", "Zeitstempel", str(w.get("MW_ZEITSTEMPEL", 1)), "select",
                  optionen=[("0", "Aus"), ("1", "ESP"), ("2", "ZP")],
                  hinweis="Eintrag in ZeitArchiv je Übertragung – daraus rechnet der Hallenplan das Messintervall."),
            _feld("mw_gemeinsame_zeit", "Gemeinsames Zeitintervall ESP/ZP", w.get("MW_GEMEINSAME_ZEIT", False),
                  "checkbox"),
            _feld("mw_lk_senden", "Leistungskennwerte senden", w.get("MW_LK_SENDEN", True), "checkbox",
                  hinweis="Auftrag, Charge und CPK-Werte in EKTB_Leistungskennwerte.Data schreiben."),
            _feld("mw_insel", "Insel (Mail-Verteiler n.i.O.)", w.get("MW_INSEL"),
                  hinweis="Nummer für Settings.EMAIL_NIO_INSEL1–4; leer = 4."),
            _feld("aktiv", "Aktiv", w.get("AKTIV", True), "checkbox"),
        ]

    @r.get("/anlage/neu")
    def anlage_neu(request: Request, bereich: int | None = None):
        if not stamm.bereiche():
            return RedirectResponse("/stammdaten/bereich/neu", status_code=303)
        return formular(request, titel="Neue Anlage", aktion="/stammdaten/anlage/neu",
                        felder=anlage_felder({"BEREICH_ID": bereich}, True))

    @r.get("/anlage/{key}")
    def anlage_bearbeiten(request: Request, key: str):
        w = stamm.zeile(RX_ANLAGE, key) or _404("Anlage")
        info = stamm.anlage(key)
        extra = (f"Labels gehen an: {info.drucker.name} ({info.drucker_quelle})" if info and info.drucker
                 else "Achtung: Für diese Anlage ist kein aktiver Drucker eingerichtet.")
        return formular(request, titel=f"Anlage {w['NAME']}", aktion=f"/stammdaten/anlage/{quote(key)}",
                        felder=anlage_felder(w, False), extra=extra)

    @r.post("/anlage/{key}")
    async def anlage_speichern(request: Request, key: str):
        f = await request.form()
        neu = key == "neu"
        schluessel = f.get("key", "") if neu else key
        try:
            if not neu and str(f.get("key", key)).strip().upper() != key:
                schluessel = stamm.umbenennen(key, f.get("key", ""))
            stamm.speichere_anlage(schluessel, name=f.get("name", ""), bereich_id=f.get("bereich_id"),
                                   pruefungen=f.getlist("pruefungen"), labels_pro_pruefung=f.get("labels_pro_pruefung", 1),
                                   maschinennr=f.get("maschinennr", ""), drucker_id=f.get("drucker_id"),
                                   pos_x=f.get("pos_x"), pos_y=f.get("pos_y"), aktiv=bool(f.get("aktiv")), neu=neu,
                                   mw_kommentar_esp=bool(f.get("mw_kommentar_esp")),
                                   mw_zeitstempel=f.get("mw_zeitstempel", "1"),
                                   mw_gemeinsame_zeit=bool(f.get("mw_gemeinsame_zeit")),
                                   mw_lk_senden=bool(f.get("mw_lk_senden")), mw_insel=f.get("mw_insel", ""),
                                   sap_nr=f.get("sap_nr", ""), bemerkung=f.get("bemerkung", ""),
                                   arbeitsplatz=f.get("arbeitsplatz", ""), werkzeuge=f.get("werkzeuge", ""))
        except StammdatenFehler as e:
            w = {"KEY": f.get("key", schluessel), "SAP_NR": f.get("sap_nr"), "BEMERKUNG": f.get("bemerkung"),
                 "ARBEITSPLATZ": f.get("arbeitsplatz"), "WERKZEUGE": f.get("werkzeuge"), "NAME": f.get("name"), "BEREICH_ID": f.get("bereich_id"),
                 "MASCHINENNR": f.get("maschinennr"), "PRUEFUNGEN": f.getlist("pruefungen"),
                 "LABELS_PRO_PRUEFUNG": f.get("labels_pro_pruefung"), "DRUCKER_ID": f.get("drucker_id"),
                 "POS_X": f.get("pos_x"), "POS_Y": f.get("pos_y"), "AKTIV": bool(f.get("aktiv")),
                 "MW_KOMMENTAR_ESP": bool(f.get("mw_kommentar_esp")), "MW_ZEITSTEMPEL": f.get("mw_zeitstempel"),
                 "MW_GEMEINSAME_ZEIT": bool(f.get("mw_gemeinsame_zeit")),
                 "MW_LK_SENDEN": bool(f.get("mw_lk_senden")), "MW_INSEL": f.get("mw_insel")}
            return formular(request, titel="Anlage", aktion=f"/stammdaten/anlage/{quote(key)}",
                            felder=anlage_felder(w, neu), fehler=str(e))
        return zurueck("/stammdaten")

    # ------------------------------------------------------------------ Hallenplan (Drag and Drop)
    def editor(request: Request, bereich_id: int | None, *, fehler: str | None = None,
               entwurf: list[dict[str, Any]] | None = None):
        from .halle import KACHEL_B, KACHEL_H
        bereiche = [b for b in stamm.bereiche() if b["AKTIV"]] or stamm.bereiche()
        if not bereiche:
            return RedirectResponse("/stammdaten/bereich/neu", status_code=303)
        if bereich_id is None or bereich_id not in {b["ID"] for b in bereiche}:
            mit_plan = [a.bereich_id for a in stamm.anlagen() if a.pos_x is not None]
            bereich_id = mit_plan[0] if mit_plan else bereiche[0]["ID"]
        anlagen = entwurf if entwurf is not None else [
            {"alt": a.key, "key": a.key, "name": a.name, "maschinennr": a.maschinennr, "sap_nr": a.sap_nr,
             "bemerkung": a.bemerkung, "aktiv": a.aktiv, "x": a.pos_x, "y": a.pos_y}
            for a in sorted(stamm.anlagen(), key=lambda a: (len(a.key), a.key)) if a.bereich_id == bereich_id]
        return seite(request, "hallenplan_editor.html", bereiche=bereiche, bereich_id=bereich_id, anlagen=anlagen,
                     kachel=(KACHEL_B, KACHEL_H), fehler=fehler)

    @r.get("/hallenplan")
    def hallenplan_bearbeiten(request: Request, bereich: int | None = None):
        return editor(request, bereich)

    @r.post("/hallenplan/{bereich_id}")
    async def hallenplan_speichern(request: Request, bereich_id: int):
        import json
        f = await request.form()
        try:
            eintraege = json.loads(f.get("daten") or "[]")
            if not isinstance(eintraege, list):
                raise ValueError
        except ValueError:
            return editor(request, bereich_id, fehler="Die Änderungen kamen unvollständig an. Bitte erneut speichern.")
        try:
            z = stamm.hallenplan_speichern(bereich_id, eintraege)
        except StammdatenFehler as e:
            return editor(request, bereich_id, fehler=str(e), entwurf=eintraege)
        teile = [f"{n} {t}" for t, n in (("verschoben", z["verschoben"]), ("umbenannt", z["umbenannt"]),
                                         ("geändert", z["geaendert"])) if n]
        return RedirectResponse(f"/stammdaten/hallenplan?bereich={bereich_id}&m=plan_ok&t="
                                + quote("Hallenplan gespeichert: " + (", ".join(teile) or "keine Änderung") + "."), status_code=303)

    # ------------------------------------------------------------------ Drucker
    def drucker_felder(w: dict[str, Any]) -> list[dict[str, Any]]:
        return [
            _feld("name", "Name", w.get("NAME"), pflicht=True, hinweis="z. B. Zebra Halle 2 Nord"),
            _feld("art", "Art", w.get("ART", "netzwerk"), "select",
                  optionen=[("netzwerk", "Netzwerk (Zebra, ZPL über Port 9100)"),
                            ("datei", "Datei (schreibt .zpl, für Test)")]),
            _feld("host", "IP-Adresse / Host", w.get("HOST")),
            _feld("port", "Port", w.get("PORT", 9100), "number"),
            _feld("ordner", "Ordner", w.get("ORDNER"), hinweis="Nur für Art „Datei“. Leer = Standardordner."),
            _feld("breite_mm", "Etikett Breite (mm)", w.get("BREITE_MM", 50), "number"),
            _feld("hoehe_mm", "Etikett Höhe (mm)", w.get("HOEHE_MM", 30), "number"),
            _feld("dpi", "Auflösung (dpi)", w.get("DPI", 203), "select",
                  optionen=[("203", "203 dpi"), ("300", "300 dpi"), ("600", "600 dpi")]),
            _feld("standort", "Standort", w.get("STANDORT")),
            _feld("aktiv", "Aktiv", w.get("AKTIV", True), "checkbox"),
        ]

    @r.get("/drucker/neu")
    def drucker_neu(request: Request):
        return formular(request, titel="Neuer Drucker", aktion="/stammdaten/drucker/neu", felder=drucker_felder({}))

    @r.get("/drucker/{id}")
    def drucker_bearbeiten(request: Request, id: int):
        w = stamm.zeile(RX_DRUCKER, id) or _404("Drucker")
        nutzer = [b["NAME"] for b in stamm.bereiche() if b["DRUCKER_ID"] == id] + \
                 [a.name for a in stamm.anlagen() if a.drucker and a.drucker.id == id and a.drucker_quelle == "Anlage"]
        extra = ("Verwendet von: " + ", ".join(nutzer)) if nutzer else "Wird noch von keinem Bereich verwendet."
        return formular(request, titel=f"Drucker {w['NAME']}", aktion=f"/stammdaten/drucker/{id}",
                        felder=drucker_felder(w), extra=extra, test_aktion=f"/stammdaten/drucker/{id}/test")

    @r.post("/drucker/{id}/test")
    def drucker_test(request: Request, id: int):
        try:
            testdruck(stamm, id)
        except Exception as e:
            log.warning("Testdruck fehlgeschlagen: %s", e)
            w = stamm.zeile(RX_DRUCKER, id) or _404("Drucker")
            return formular(request, titel=f"Drucker {w['NAME']}", aktion=f"/stammdaten/drucker/{id}",
                            felder=drucker_felder(w), fehler=f"Testdruck fehlgeschlagen: {e}",
                            test_aktion=f"/stammdaten/drucker/{id}/test")
        return RedirectResponse(f"/stammdaten/drucker/{id}?m=testdruck", status_code=303)

    @r.post("/drucker/{id}")
    async def drucker_speichern(request: Request, id: str):
        f = await request.form()
        try:
            stamm.speichere_drucker(None if id == "neu" else int(id), name=f.get("name", ""), art=f.get("art", ""),
                                    host=f.get("host", ""), port=f.get("port", 9100), ordner=f.get("ordner", ""),
                                    breite_mm=f.get("breite_mm", 50), hoehe_mm=f.get("hoehe_mm", 30),
                                    dpi=f.get("dpi", 203), standort=f.get("standort", ""), aktiv=bool(f.get("aktiv")))
        except StammdatenFehler as e:
            w = {k.upper(): f.get(k) for k in ("name", "art", "host", "port", "ordner", "breite_mm", "hoehe_mm",
                                               "dpi", "standort")}
            w["AKTIV"] = bool(f.get("aktiv"))
            return formular(request, titel="Drucker", aktion=f"/stammdaten/drucker/{id}", felder=drucker_felder(w),
                            fehler=str(e))
        return zurueck("/stammdaten")

    # ------------------------------------------------------------------ Teile
    def teil_felder(w: dict[str, Any], neu: bool) -> list[dict[str, Any]]:
        return [
            _feld("teilenummer", "Teilenummer", w.get("TEILENUMMER"), pflicht=True, nur_lesen=not neu),
            _feld("bezeichnung", "Bezeichnung", w.get("BEZEICHNUNG")),
            _feld("material", "Material", w.get("MATERIAL"), hinweis="Wird beim Anlegen einer Probe vorbelegt."),
            _feld("verfahren", "Verfahren", w.get("VERFAHREN")),
            _feld("bereich_id", "Bereich", w.get("BEREICH_ID"), "select", optionen=bereich_optionen("Alle Bereiche"),
                  hinweis="Teile des eigenen Bereichs stehen in der Auswahl an der Anlage oben."),
            _feld("kunde", "Kunde / Gruppe", w.get("KUNDE"), hinweis="z. B. Faltenbalg (RAM Planung, Extruderzuordnung)."),
            _feld("extruder", "Mögliche Extruder", w.get("EXTRUDER"), hinweis="z. B. EX5, EX6"),
            _feld("werkzeug", "Werkzeug", w.get("WERKZEUG"), hinweis="Werkzeugmaße, z. B. 35,5x2000"),
            _feld("rohre", "Rohre", w.get("ROHRE"), hinweis="z. B. 4-Fach lang – die Zahl vor „Fach“ sind die Kavitäten"),
            _feld("stangenlaenge", "Stangenlänge (m)", w.get("STANGENLAENGE_M"),
                  hinweis="Leer = aus den Werkzeugmaßen (letzte Zahl in mm, z. B. …x3000 = 3 m). Für Lager und Ablieferung."),
            _feld("stundenleistung", "Stundenleistung je Kavität", w.get("STUNDENLEISTUNG"),
                  hinweis="Soll-Menge je Kavität und Stunde. Für die Terminprognose, solange an der Maschine nichts gemessen ist."),
            _feld("pruef_intervall_h", "Messintervall (h)", w.get("PRUEF_INTERVALL_H"), "number",
                  hinweis="Abstand der Messungen an der Maschine (früher Blatt „Settings“ im MAIN_RAM). Leer = 24 h."),
            _feld("aktiv", "Aktiv", w.get("AKTIV", True), "checkbox"),
        ]

    @r.get("/teile")
    def teile(request: Request, q: str = ""):
        return seite(request, "stamm_teile.html", q=q, teile=stamm.teile(q))

    @r.get("/teil/neu")
    def teil_neu(request: Request):
        return formular(request, titel="Neue Teilenummer", aktion="/stammdaten/teil/neu", felder=teil_felder({}, True),
                        zurueck="/stammdaten/teile")

    @r.get("/teil/{nr:path}")
    def teil_bearbeiten(request: Request, nr: str):
        w = stamm.zeile(RX_TEIL, nr) or _404("Teilenummer")
        return formular(request, titel=f"Teil {nr}", aktion=f"/stammdaten/teil/{quote(nr)}",
                        felder=teil_felder(w, False), zurueck="/stammdaten/teile")

    @r.post("/teil/{nr:path}")
    async def teil_speichern(request: Request, nr: str):
        f = await request.form()
        neu = nr == "neu"
        schluessel = f.get("teilenummer", "") if neu else nr
        try:
            stamm.speichere_teil(schluessel, bezeichnung=f.get("bezeichnung", ""), material=f.get("material", ""),
                                 verfahren=f.get("verfahren", ""), bereich_id=f.get("bereich_id"),
                                 pruef_intervall_h=f.get("pruef_intervall_h"), aktiv=bool(f.get("aktiv")), neu=neu,
                                 kunde=f.get("kunde", ""), extruder=f.get("extruder", ""),
                                 werkzeug=f.get("werkzeug", ""), rohre=f.get("rohre", ""),
                                 stundenleistung=f.get("stundenleistung", ""),
                                 stangenlaenge=f.get("stangenlaenge", ""))
        except StammdatenFehler as e:
            w = {k.upper(): f.get(k) for k in ("bezeichnung", "material", "verfahren", "bereich_id",
                                               "pruef_intervall_h", "kunde", "extruder", "werkzeug", "rohre",
                                               "stundenleistung", "stangenlaenge")}
            w.update(TEILENUMMER=schluessel, AKTIV=bool(f.get("aktiv")))
            return formular(request, titel="Teilenummer", aktion=f"/stammdaten/teil/{quote(nr)}",
                            felder=teil_felder(w, neu), fehler=str(e), zurueck="/stammdaten/teile")
        return zurueck("/stammdaten/teile")

    # ------------------------------------------------------------------ Import
    @r.post("/import")
    async def importieren(request: Request, datei: UploadFile):
        inhalt = await datei.read()
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "stammdaten.toml"
            p.write_bytes(inhalt)
            try:
                erg = stamm.importiere_toml(p)
                meldung = ("ok", f"Import abgeschlossen. {erg}")
            except Exception as e:  # Syntaxfehler in der Datei oder ungültige Werte
                meldung = ("err", f"Import abgebrochen: {e}. Einträge vor der fehlerhaften Stelle wurden "
                                  "übernommen; nach der Korrektur die Datei einfach erneut importieren.")
        return seite(request, "stammdaten.html", meldung=meldung, **uebersicht_daten())

    return r


def _404(was: str) -> Any:
    raise HTTPException(404, f"{was} nicht gefunden")
