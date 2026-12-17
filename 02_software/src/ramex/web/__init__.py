"""Weboberfläche für Produktion und Labor (FastAPI, serverseitig gerendert, ohne JavaScript-Framework).

Seiten
  /                      Anlage wählen
  /anlage/{key}          Probe anlegen + Labels drucken (Lesezeichen am Anlagenterminal)
  /probe/{pid}           Status der Prüfungen, Nachdruck
  /offen                 Offene Prüfungen je Charge (aktualisiert sich jede Minute)
  /proben                Suche nach PID, Charge, Teilenummer, Auftrag
JSON-API (für automatische Auslösung, z. B. aus MES/Anlagensteuerung)
  POST /api/proben, GET /api/proben/{pid}, GET /api/offen, GET /health
"""
from __future__ import annotations

import datetime as dt

import logging
import secrets
import threading
from collections import OrderedDict
from pathlib import Path
from typing import Any

import sqlalchemy as sa
from urllib.parse import quote

from fastapi import Depends, FastAPI, Form, Header, HTTPException, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from ..config import Konfig
from ..db import NurLesenFehler, Repository
from ..proben import labels_drucken, probe_anlegen
from ..stammdaten import StammdatenRepo
from .admin import AnmeldungNoetig, admin_router, anmelde_router
from .halle import dauer_kurz, dauer_text, faellig_kurz, halle_router, zeit_bis
from .messung import messung_router
from ..hallenplan import LeistungskennwerteRepo
from ..messplatz import MessService
from ..rohre import RohrRepo

log = logging.getLogger(__name__)
HIER = Path(__file__).parent

MELDUNGEN = {
    "neu": ("ok", "Probe angelegt, Labels gedruckt."),
    "neu_ohne_druck": ("ok", "Probe angelegt. Es wurden keine Labels gedruckt."),
    "gedruckt": ("ok", "Labels gedruckt."),
    "druckfehler": ("err", "Probe angelegt, aber der Drucker hat nicht geantwortet. Bitte Nachdruck auslösen."),
    "nachdruckfehler": ("err", "Drucker nicht erreichbar. Bitte Verbindung prüfen und erneut versuchen."),
    "keindrucker": ("err", "Probe angelegt. Für diese Anlage ist kein Labeldrucker eingerichtet (Stammdaten)."),
    "gespeichert": ("ok", "Gespeichert."),
    "rohr_angelegt": ("ok", "Rohrsätze angelegt. Die Werkzeuge befinden sich in der Ramex – bitte einlagern."),
    "testdruck": ("ok", "Testlabel gesendet."),
    "stillstand_an": ("ok", "Maschinenstillstand gemeldet."),
    "stillstand_aus": ("ok", "Maschinenstillstand aufgehoben."),
    "uebertragen": ("ok", "Datenübertragung erfolgreich."),
    "uebertragen_nio": ("err", "Datenübertragung erfolgreich. ! Korrektur ! Prozesskorrektur an der Maschine "
                               "durchführen und durch i.O.-Messung bestätigen, anschließend ist der Prozess wieder "
                               "freigegeben. Die Qualitätssicherung wurde per E-Mail informiert."),
    "verworfen": ("ok", "Messung verworfen, Werte gelöscht."),
    "auftrag_gestartet": ("ok", "Auftrag gestartet."),
    "auftrag_beendet": ("ok", "Auftrag erfolgreich beendet."),
    "stillstand_fehlt": ("err", "Maschine ist in der Tabelle RAMEX nicht eingetragen – nichts geändert."),
}

STATUS_TEXT = {
    "offen": "Offen", "wartet_auf_werte": "Wartet auf Werte", "io": "i.O.", "nio": "n.i.O.",
    "angelegt": "Angelegt", "in_pruefung": "In Prüfung", "frei": "Frei", "gesperrt": "Gesperrt",
    "Angelegt": "Angelegt", "In Prüfung": "In Prüfung", "Frei": "Frei", "Gesperrt": "Gesperrt",
}
# Zeitraum-Filter der Prüfergebnisse: Kürzel -> (Text, Tage; 0 = alle)
ZEITRAUM_PROBEN = {"heute": ("Heute", 1), "7t": ("7 Tage", 7), "30t": ("30 Tage", 30), "90t": ("90 Tage", 90),
                   "jahr": ("1 Jahr", 365)}
STATUS_KLASSE = {
    "offen": "neutral", "angelegt": "neutral", "in_pruefung": "neutral", "wartet_auf_werte": "warn",
    "io": "ok", "frei": "ok", "nio": "err", "gesperrt": "err",
    "Angelegt": "neutral", "In Prüfung": "neutral", "Frei": "ok", "Gesperrt": "err",
}


class _Einmal:
    """Doppelklick-Schutz: dasselbe Formular-Token legt nie zwei Proben an."""

    def __init__(self, max_eintraege: int = 2000):
        self._d: OrderedDict[str, str] = OrderedDict()
        self._lock = threading.Lock()
        self._max = max_eintraege

    def holen(self, token: str) -> str | None:
        with self._lock:
            return self._d.get(token)

    def merken(self, token: str, pid: str) -> None:
        with self._lock:
            self._d[token] = pid
            while len(self._d) > self._max:
                self._d.popitem(last=False)


class ProbeAnfrage(BaseModel):
    anlage: str
    teilenummer: str
    material: str
    verfahren: str = ""          # leer = [transfer] verfahren (RAM-Ex)
    charge: str
    auftrag: str = ""
    benutzer: str = "api"
    pruefungen: list[str] | None = None
    drucken: bool = True


def create_app(cfg: Konfig, repo: Repository, stamm: StammdatenRepo,
               lk: LeistungskennwerteRepo | None = None, mess: "MessService | None" = None,
               rohre: "RohrRepo | None" = None, demo: bool = False, prozess: Any = None) -> FastAPI:
    """prozess: Quelle für Druck/Temperaturen (ramex.prozessdaten); ohne Angabe aus [prozessdaten] quelle."""
    if prozess is None and cfg.prozessdaten_quelle:
        from ..prozessdaten import quelle_aus_konfig
        prozess = quelle_aus_konfig(cfg.prozessdaten_quelle, einstellungen=cfg.prozessdaten, basis=cfg.basis)
    app = FastAPI(title="RAMEX Probenverwaltung", docs_url="/api/docs", redoc_url=None)
    app.mount("/static", StaticFiles(directory=HIER / "static"), name="static")
    from .zeitmessung import einrichten as zeitmessung_einrichten
    zeitmessung_einrichten(app)
    tpl = Jinja2Templates(directory=HIER / "templates")
    tpl.env.globals.update(status_text=lambda s: STATUS_TEXT.get(s or "", s or ""),
                           status_klasse=lambda s: STATUS_KLASSE.get(s or "", "neutral"))
    tpl.env.filters["zeit"] = lambda d: (d.strftime("%d.%m.%Y %H:%M") if hasattr(d, "strftime")
                                         else str(d)[:16]) if d else ""
    tpl.env.filters["zeit_bis"] = zeit_bis
    tpl.env.filters["faellig_kurz"] = faellig_kurz
    tpl.env.filters["dauer"] = dauer_text
    tpl.env.filters["dauer_kurz"] = dauer_kurz
    from ..messwerte import runden
    tpl.env.filters["wert"] = runden
    # Cache-Kennung: nach einem Update laden Browser/iPads die neue CSS-Datei statt der zwischengespeicherten
    import hashlib
    tpl.env.globals["css_version"] = hashlib.sha1((HIER / "static" / "style.css").read_bytes()).hexdigest()[:10]
    einmal = _Einmal()
    druck_lock = threading.Lock()   # Druckaufträge nicht verschränken

    def seite(request: Request, name: str, **ctx: Any) -> HTMLResponse:
        code = request.query_params.get("m")
        if code in ("rohr_ok", "rohr_err", "demo_ok", "demo_err", "plan_ok", "lager_ok", "beleg_ok"):
            ctx.setdefault("meldung", ("err" if code.endswith("_err") else "ok",
                                       request.query_params.get("t", "Gespeichert.")[:300]))
        ctx.setdefault("meldung", MELDUNGEN.get(code) if code else None)
        return tpl.TemplateResponse(request, name, {"cfg": cfg, "pfad": request.url.path, "demo_modus": demo,
                                                    "lesemodus": repo.nur_lesen, **ctx})

    def _teile(a: Any) -> list[dict[str, str]]:
        """Teilenummern für die Auswahlliste: zuerst die des eigenen Bereichs."""
        alle = stamm.teile(nur_aktiv=True, limit=5000)
        alle.sort(key=lambda t: (t["BEREICH_ID"] != a.bereich_id, t["TEILENUMMER"]))
        return [{"nr": t["TEILENUMMER"], "bez": t["BEZEICHNUNG"] or "", "material": t["MATERIAL"] or "",
                 "verfahren": t["VERFAHREN"] or ""} for t in alle]

    app.include_router(anmelde_router(cfg, seite))
    app.include_router(admin_router(cfg, stamm, seite))
    if demo:
        from .demo import demo_router
        app.include_router(demo_router(cfg, repo, seite))
    # Tabellen selbst anlegen nur auf SQLite (Demo, Tests, Lesemodus). Auf SQL Server nie: dort legt sie der
    # DBA bzw. sql/001_rx_tabellen.sql an – sonst landen sie bei falscher Konfiguration still in der falschen DB.
    anlegen = repo.rx_engine.dialect.name != "mssql"
    if not anlegen:
        from ..db_check import rx_tabellennamen
        try:
            vorhanden = {t.lower() for t in sa.inspect(repo.rx_engine).get_table_names()}
            from ..db import synonyme
            vorhanden |= set(synonyme(repo.rx_engine))
            fehlend = [t for t in rx_tabellennamen() if t.lower() not in vorhanden]
            if fehlend:
                log.error("In %s fehlen RX_-Tabellen: %s – sql/001_rx_tabellen.sql dort ausführen oder "
                          "[datenbank] rx_url prüfen", repo.rx_engine.url.database, ", ".join(fehlend))
            else:
                log.info("RX_-Tabellen in %s vollständig", repo.rx_engine.url.database)
        except Exception as e:
            log.warning("RX_-Tabellen nicht prüfbar: %s", e)
        from ..db import RX_PROBE
        try:
            with repo.rx_engine.connect() as c:
                c.execute(sa.select(sa.func.count()).select_from(RX_PROBE)).scalar()
            log.info("Modus %s – Proben in %s", cfg.modus or "-", RX_PROBE.fullname)
        except Exception as e:
            log.error("Proben-Tabelle %s nicht lesbar (%s) – [datenbank] proben_tabelle prüfen",
                      RX_PROBE.fullname, str(e).splitlines()[0][:200])

    def init(obj: Any, text: str) -> bool:
        """init_tabellen() nur auf SQLite; False, wenn das Anlegen scheitert."""
        if not anlegen:
            return True
        try:
            obj.init_tabellen()
            return True
        except Exception as e:
            log.warning("%s nicht angelegt (%s) – bitte ramex db-init ausführen", text, e)
            return False
    init(stamm, "Neue Spalten in RX_Anlage")
    from ..betrieb import StillstandRepo
    still = StillstandRepo(repo.rx_engine)
    if not init(still, "RX_StillstandGrund"):
        still = None
    from ..lager import LagerRepo
    from .lager import lager_router
    lager = LagerRepo(repo.rx_engine)
    init(lager, "Lagertabellen")
    from ..belegung import BelegungRepo
    from .belegung import belegung_router
    belegung: BelegungRepo | None = BelegungRepo(repo.rx_engine)
    if not init(belegung, "Belegungstabellen"):
        belegung = None
    from ..planung import PlanungRepo
    from .planung import planung_router
    planung: PlanungRepo | None = PlanungRepo(repo.rx_engine)
    if not init(planung, "Planungstabelle"):
        planung = None
    from ..ablieferung import AblieferungRepo
    from .ablieferung import ablieferung_router
    ablieferung: AblieferungRepo | None = AblieferungRepo(repo.rx_engine)
    if not init(ablieferung, "Ablieferungstabelle"):
        ablieferung = None
    if belegung is not None:
        app.include_router(belegung_router(cfg, belegung, stamm, seite, planung=planung))
    if planung is not None:
        app.include_router(planung_router(cfg, planung, stamm, belegung, seite, ablieferung=ablieferung, mess=mess))
    if ablieferung is not None:
        app.include_router(ablieferung_router(cfg, ablieferung, stamm, planung, seite))
    app.include_router(lager_router(cfg, lager, stamm, repo, seite, ablieferung=ablieferung, planung=planung))
    halle = halle_router(cfg, repo, stamm, lk, seite, messung_aktiv=mess is not None, rohre=rohre,
                         prozess=prozess, still=still, mw=getattr(mess, "mw", None),
                         spc=getattr(mess, "spc", None), belegung=belegung, lager=lager, planung=planung)
    app.include_router(halle)
    from types import SimpleNamespace
    app.state.ramex = SimpleNamespace(cfg=cfg, repo=repo, stamm=stamm, lk=lk, mess=mess, rohre=rohre, lager=lager,
                                      belegung=belegung, planung=planung, ablieferung=ablieferung, still=still,
                                      halle=halle.dienste)
    from .admin import admin_abhaengigkeit
    pruef_admin = admin_abhaengigkeit(cfg)

    def check_ergebnis() -> Any:
        from ..inbetriebnahme import pruefen
        d = app.state.ramex
        return pruefen(cfg=cfg, repo=repo, stamm=stamm, belegung=d.belegung, planung=d.planung,
                       ablieferung=d.ablieferung, lager=d.lager, spc=getattr(mess, "spc", None))

    @app.get("/stammdaten/check", response_class=HTMLResponse, dependencies=[Depends(pruef_admin)])
    def inbetriebnahme_check(request: Request):
        return seite(request, "inbetriebnahme.html", erg=check_ergebnis())

    @app.get("/stammdaten/check/pruefplan.csv", dependencies=[Depends(pruef_admin)])
    def pruefplan_csv():
        from fastapi.responses import Response
        return Response(check_ergebnis().pruefplan_csv(), media_type="text/csv; charset=utf-8",
                        headers={"Content-Disposition": 'attachment; filename="ramex-pruefplan.csv"'})

    from ..mcp_server import einhaengen
    try:
        einhaengen(app)            # /mcp/ für LibreChat & Co.
    except Exception:
        log.exception("MCP-Schnittstelle konnte nicht gestartet werden – Weboberfläche läuft ohne")
    if rohre is not None:
        from .kardex import kardex_router
        from .rohre import rohre_router
        app.include_router(kardex_router(cfg, rohre, stamm, seite))   # vor /rohre/{satz_id}
        from ..benachrichtigung import Mailer
        app.include_router(rohre_router(cfg, rohre, stamm, Mailer(cfg.mail), seite))
    if mess is not None:
        app.include_router(messung_router(mess, seite, belegung=belegung, planung=planung))

    def api_schluessel(x_api_key: str | None = Header(default=None)) -> None:
        if cfg.api_schluessel and not (x_api_key and secrets.compare_digest(x_api_key, cfg.api_schluessel)):
            raise HTTPException(401, "API-Schlüssel fehlt oder ist falsch")

    # ------------------------------------------------------------------ Seiten
    @app.get("/")
    def start_umleitung():
        """Startseite ist der Hallenplan – dort wird die Probe über die Maschine angelegt."""
        return RedirectResponse("/halle", status_code=303)

    @app.get("/anlagen", response_class=HTMLResponse)
    def start(request: Request):
        """Alle Anlagen als Liste – Rückfall für Anlagen ohne Position im Hallenplan (nicht in der Navigation)."""
        gruppen: OrderedDict[tuple[str, str], list[Any]] = OrderedDict()
        for a in stamm.anlagen(nur_aktiv=True):
            gruppen.setdefault((a.abteilung, a.bereich), []).append(a)
        return seite(request, "start.html", offen=repo.offene_je_anlage(), gruppen=gruppen)

    def vorbelegung(a: Any, letzte: dict[str, Any], teil: str = "") -> tuple[dict[str, Any], list[str]]:
        """Formularwerte so vollständig wie möglich, in dieser Reihenfolge:
        laufender Auftrag (RAMEX-Messwerterfassung, sonst Leistungskennwerte Data) > Belegung > letzte Probe.
        Material: Teile-Stammdaten > letzte Messung/Probe der Teilenummer."""
        werte: dict[str, Any] = {"teilenummer": "", "material": "", "charge": "", "auftrag": "",
                                 "benutzer": "", "anzahl": a.labels_pro_pruefung}
        quelle: list[str] = []
        lauf: dict[str, str] | None = None
        try:
            from ..messwerterfassung import ABGESCHLOSSEN, RX_MESSAUFTRAG
            with repo.rx_engine.connect() as c:
                r = c.execute(sa.select(RX_MESSAUFTRAG).where(RX_MESSAUFTRAG.c.ANLAGE == a.key)).mappings().first()
            if r and r["AUFTRAG"] and r["AUFTRAG"] != ABGESCHLOSSEN:
                lauf = {"Auftrag": r["AUFTRAG"], "Teilenummer": r["TEILENUMMER"] or "", "Charge": r["CHARGE"] or ""}
                quelle.append("laufendem Auftrag (Messwerterfassung)")
        except Exception as e:
            log.debug("RX_Messauftrag nicht lesbar: %s", e)
        if lauf is None and lk is not None and a.maschinennr:
            try:
                lauf = lk.aktueller_auftrag(a.maschinennr, a.lk_abteilung or "")
                if lauf:
                    quelle.append("laufendem Auftrag (Leistungskennwerte)")
            except Exception as e:
                log.warning("Laufender Auftrag %s nicht lesbar: %s", a.maschinennr, e)
        if lauf:
            werte.update(auftrag=lauf["Auftrag"], teilenummer=lauf["Teilenummer"], charge=lauf["Charge"])
        b = belegung.fuer(a.key) if belegung is not None else None
        if b is not None:
            if not werte["teilenummer"] and b.teilenummer:
                werte["teilenummer"] = b.teilenummer
                quelle.append("Belegung")
            if not werte["auftrag"] and b.fa:
                werte["auftrag"] = b.fa
        if teil and not werte["teilenummer"]:
            werte["teilenummer"] = teil
        if not werte["teilenummer"] and letzte:
            werte["teilenummer"] = letzte.get("TEILENUMMER") or ""
        gleiche_teil = letzte.get("TEILENUMMER") == werte["teilenummer"]
        if not werte["auftrag"] and gleiche_teil:
            werte["auftrag"] = letzte.get("AUFTRAG") or ""
        if not werte["charge"] and gleiche_teil and letzte.get("AUFTRAG") == werte["auftrag"]:
            werte["charge"] = letzte.get("CHARGE") or ""
        tnr = werte["teilenummer"]
        if tnr:
            norm = tnr.replace(" ", "").upper()
            t = next((t for t in stamm.teile(nur_aktiv=True, limit=5000)
                      if t["TEILENUMMER"].replace(" ", "").upper() == norm), None)
            werte["material"] = ((t or {}).get("MATERIAL") or (letzte.get("MATERIAL") if gleiche_teil else "")
                                 or _sicher_material(tnr))
        return werte, quelle

    def _sicher_material(teil: str) -> str:
        try:
            return repo.material_zu_teil(teil)
        except Exception as e:
            log.warning("Material zu %s nicht ermittelbar: %s", teil, e)
            return ""

    @app.get("/anlage/{key}/material")
    def material_fuer_teil(key: str, teil: str = ""):
        """Für das Formular: Material zur eingegebenen Teilenummer."""
        return {"material": _sicher_material(teil.strip())}

    @app.get("/anlage/{key}", response_class=HTMLResponse)
    def formular(request: Request, key: str, teil: str = ""):
        a = stamm.anlage(key)
        if a is None or not a.aktiv:
            raise HTTPException(404, f"Anlage {key} ist nicht angelegt oder deaktiviert")
        letzte = repo.letzte_probe(key) or {}
        werte, quelle = vorbelegung(a, letzte, teil)
        werte["benutzer"] = request.cookies.get("ramex_bediener", "")
        return seite(request, "anlage.html", anlage=a, werte=werte, token=secrets.token_urlsafe(16),
                     fehler=None, letzte=letzte or None, teile=_teile(a), quelle=quelle)

    @app.post("/anlage/{key}")
    def anlegen(request: Request, key: str, token: str = Form(...), teilenummer: str = Form(...),
                material: str = Form(...), charge: str = Form(...),
                auftrag: str = Form(""), benutzer: str = Form(""), anzahl: int = Form(1),
                drucken: str | None = Form(None)):
        a = stamm.anlage(key)
        if a is None or not a.aktiv:
            raise HTTPException(404, f"Anlage {key} ist nicht angelegt oder deaktiviert")
        if (vorhanden := einmal.holen(token)) is not None:
            return RedirectResponse(f"/probe/{quote(vorhanden)}", status_code=303)
        werte = {k: v.strip() for k, v in dict(teilenummer=teilenummer, material=material, verfahren=cfg.verfahren,
                                               charge=charge, auftrag=auftrag, benutzer=benutzer).items()}
        werte["anzahl"] = anzahl
        leer = [n for n in ("teilenummer", "material", "charge") if not werte[n]]
        if leer or not 1 <= anzahl <= 20:
            fehler = ("Bitte ausfüllen: " + ", ".join(n.capitalize() for n in leer)) if leer \
                else "Labels je Prüfung: 1 bis 20"
            return seite(request, "anlage.html", anlage=a, werte=werte, token=token, fehler=fehler, letzte=None,
                         teile=_teile(a))
        try:
            probe = probe_anlegen(cfg, repo, stamm, anlage=key, teilenummer=werte["teilenummer"],
                                  material=werte["material"], verfahren=werte["verfahren"],
                                  charge=werte["charge"], auftrag=werte["auftrag"],
                                  benutzer=werte["benutzer"], drucken=False)
        except ValueError as e:
            return seite(request, "anlage.html", anlage=a, werte=werte, token=token, fehler=str(e), letzte=None,
                         teile=_teile(a))
        einmal.merken(token, probe.pid)
        code = "neu_ohne_druck"
        if drucken and a.drucker is None:
            code = "keindrucker"
        elif drucken:
            try:
                with druck_lock:
                    labels_drucken(cfg, repo, stamm, probe.pid, anzahl=anzahl, benutzer=werte["benutzer"])
                code = "neu"
            except Exception:
                log.exception("Labeldruck für %s fehlgeschlagen", probe.pid)
                code = "druckfehler"
        antwort = RedirectResponse(f"/probe/{quote(probe.pid)}?m={code}", status_code=303)
        if werte["benutzer"]:
            antwort.set_cookie("ramex_bediener", werte["benutzer"], max_age=60 * 60 * 24 * 180, samesite="lax")
        return antwort

    @app.get("/probe/{pid}", response_class=HTMLResponse)
    def probe_seite(request: Request, pid: str):
        probe = repo.probe(pid)
        if probe is None:
            raise HTTPException(404, f"Proben-ID {pid} ist nicht registriert")
        from ..proben import label_vorschau
        from markupsafe import Markup
        vorschau = [{**v, "svg": Markup(v["svg"])} for v in label_vorschau(repo, stamm, pid, cfg)]
        from ..messwerte import messwerte_probe
        try:
            bloecke = messwerte_probe(repo.engine, pid,
                                      material_spec=repo.material_spec(probe.get("MATERIAL") or "",
                                                                       probe.get("VERFAHREN") or cfg.verfahren),
                                      teil_spec=repo.teil_stamm(probe.get("TEILENUMMER") or ""))
        except Exception as e:
            log.warning("Messwerte %s nicht lesbar: %s", pid, e)
            bloecke = []
        return seite(request, "probe.html", probe=probe, auftraege=repo.pruefauftraege(pid), vorschau=vorschau,
                     bloecke=bloecke,
                     demo=demo, drucke=repo.labeldrucke(pid), anlage=stamm.anlage(probe.get("ANLAGE") or ""),
                     warnung=None if repo.material_spec(probe.get("MATERIAL") or "", probe.get("VERFAHREN") or "")
                     else "Für dieses Material und Verfahren ist keine Spezifikation hinterlegt. "
                          "Der Transfer im Labor wird abgelehnt, bis die Entwicklung sie angelegt hat.")

    @app.post("/probe/{pid}/nachdruck")
    def nachdruck(request: Request, pid: str, pruefung: str = Form(""), anzahl: int = Form(1)):
        if repo.probe(pid) is None:
            raise HTTPException(404, f"Proben-ID {pid} ist nicht registriert")
        anzahl = max(1, min(20, anzahl))
        try:
            with druck_lock:
                labels_drucken(cfg, repo, stamm, pid, pruefmethode=pruefung or None, anzahl=anzahl,
                               benutzer=request.cookies.get("ramex_bediener", ""))
            code = "gedruckt"
        except Exception:
            log.exception("Nachdruck für %s fehlgeschlagen", pid)
            code = "nachdruckfehler"
        return RedirectResponse(f"/probe/{quote(pid)}?m={code}", status_code=303)

    @app.get("/offen")
    def offen():
        """Offene Prüfungen stehen jetzt auf der Startseite (Hallenplan)."""
        return RedirectResponse("/halle#offen", status_code=303)

    @app.get("/scanner-test", response_class=HTMLResponse)
    def scanner_test(request: Request):
        """Testcodes am Bildschirm: kommt jedes Zeichen richtig an, wohin springt Tab in der testXpert-Maske?"""
        from markupsafe import Markup

        from ..labels import qr_svg
        zeichen = "Flachzug RAM-Ex FA1741234 15.12.2026 Zz Yy"
        tabs = "\t".join(str(i) for i in range(1, 13))
        codes = [{"titel": "1 · Zeichen", "text": "In das Feld unten scannen. RAMEX vergleicht, was ankommt.",
                  "svg": Markup(qr_svg(zeichen)), "erwartet": zeichen},
                 {"titel": "2 · Tab-Reihenfolge", "text": "In testXpert die Parametermaske öffnen, in Teilenummer "
                  "klicken, scannen. Die Zahlen zeigen, welches Feld beim wievielten Tab erreicht wird.",
                  "svg": Markup(qr_svg(tabs)), "erwartet": tabs}]
        return seite(request, "scanner_test.html", codes=codes, vorlagen=cfg.scan_vorlagen, tabs=cfg.scan_tabs)

    @app.get("/messwerte", response_class=HTMLResponse)
    def messwerte_seite(request: Request, teil: str = "", material: str = "", maschine: str = "", auftrag: str = "",
                        limit: int = 50):
        from ..messwerte import verlauf
        f = {"teil": teil.strip(), "material": material.strip(), "maschine": maschine.strip(), "auftrag": auftrag.strip()}
        limit = max(1, min(limit, 500))
        try:
            spalten, zeilen = verlauf(repo.engine, limit=limit, **f)
            fehler = None
        except Exception as e:
            log.warning("Messwerte nicht lesbar: %s", e)
            spalten, zeilen, fehler = [], [], f"Messungen nicht lesbar: {str(e).splitlines()[0][:200]}"
        return seite(request, "messwerte.html", f=f, spalten=spalten, zeilen=zeilen, limit=limit, fehler=fehler)

    @app.get("/auftrag/{nr}", response_class=HTMLResponse)
    def auftrag_pruefergebnisse(request: Request, nr: str):
        """Alle Materialprüfergebnisse eines Fertigungsauftrags: Trend je Merkmal, Kennzahlen, Proben."""
        from ..auftrag_labor import auftrag_labor
        try:
            a = auftrag_labor(repo.engine, nr, material_spec=repo.material_spec, teil_spec=repo.teil_stamm,
                              verfahren=cfg.verfahren)
        except Exception as e:
            log.warning("Auftrag %s nicht lesbar: %s", nr, e)
            raise HTTPException(500, f"Messwerte zu Auftrag {nr} nicht lesbar: {e}")
        rx_proben = [p for p in repo.suche_proben(text=nr, limit=500) if (p.get("AUFTRAG") or "").strip() == nr.strip()]
        # Anlagen: aus RAMEX-Proben (Kürzel) und Maschinennummern der Messungen
        nr_zu_anlage = {x.maschinennr: x.key for x in stamm.anlagen() if x.maschinennr}
        anlagen: list[str] = []
        for k in [p.get("ANLAGE") or "" for p in rx_proben] + [nr_zu_anlage.get(m, m) for m in a["maschinen"]]:
            if k and k not in anlagen:
                anlagen.append(k)
        prozess_link = ""
        for k in anlagen:
            an = stamm.anlage(k)
            if an is not None and getattr(an, "bereich_id", None):
                prozess_link = f"/halle/{an.bereich_id}?anlage={quote(an.key)}&auftrag={quote(nr)}"
                break
        # Zwischenprüfung an der Maschine (EKTB_Messwerte) – eigene Quelle neben den Laborwerten
        zwischen: dict[str, Any] = {"merkmale": [], "reihen": 0, "von": None, "bis": None}
        mw = getattr(mess, "mw", None)
        if mw is not None:
            from ..auftrag import merkmal_statistik
            from ..auftrag_labor import auftrag_varianten
            from ..hallenplan import _datum
            try:
                werte = [w for v in auftrag_varianten(nr) for w in mw.nach_auftrag(v)]
            except Exception as e:
                log.warning("Zwischenprüfung %s nicht lesbar: %s", nr, e)
                werte = []
            stamm_m: dict[str, Any] = {}
            spc = getattr(mess, "spc", None)
            for tn in sorted({str(w.get("Teilenummer")) for w in werte if w.get("Teilenummer")}) if spc else []:
                try:
                    td = spc.teiledaten(tn)
                except Exception:
                    td = None
                for m in (td.merkmale if td else []):
                    if m.merkmalsnummer:
                        stamm_m.setdefault(str(m.merkmalsnummer), m)
            zeiten = [d for d in (_datum(w.get("Datum")) for w in werte) if d]
            zwischen = {"merkmale": merkmal_statistik(werte, stamm_m), "werte": len(werte),
                        "reihen": len({(w.get("Maschine"), w.get("Messreihe"), str(w.get("Datum"))[:16]) for w in werte}),
                        "von": min(zeiten, default=None), "bis": max(zeiten, default=None),
                        "maschinen": sorted({nr_zu_anlage.get(str(w.get("Maschine") or "").strip(),
                                                              str(w.get("Maschine") or "").strip()) for w in werte} - {""})}
            # Einzelwerte je Merkmal zum Aufklappen: je Messung (Zeit, Maschine) die Werte in Messfolge
            from ..auftrag import _zahl
            for m in zwischen["merkmale"]:
                messungen: dict[tuple[Any, str], dict[str, Any]] = {}
                for w in werte:
                    if str(w.get("SAP_Merkmal") or "–") != m["nr"]:
                        continue
                    d = _datum(w.get("Datum"))
                    ma = str(w.get("Maschine") or "").strip()
                    z = messungen.setdefault((d.replace(second=0, microsecond=0) if d else None, ma),
                                             {"datum": d, "anlage": nr_zu_anlage.get(ma, ma), "werte": []})
                    x = _zahl(w.get("Messwert"))
                    z["werte"].append({"text": str(w.get("Messwert") if w.get("Messwert") is not None else "–"),
                                       "aus": x is not None and ((m["usg"] is not None and x < m["usg"])
                                                                 or (m["osg"] is not None and x > m["osg"]))})
                m["einzeln"] = sorted(messungen.values(), key=lambda z: z["datum"] or dt.datetime.min, reverse=True)
            for k in zwischen["maschinen"]:
                if k not in anlagen:
                    anlagen.append(k)
            if not prozess_link:
                for k in zwischen["maschinen"]:
                    an = stamm.anlage(k)
                    if an is not None and getattr(an, "bereich_id", None):
                        prozess_link = f"/halle/{an.bereich_id}?anlage={quote(an.key)}&auftrag={quote(nr)}"
                        break
        merkmale = [m for b in a["bloecke"] for m in b.merkmale]
        tabelle_spalten = [{"spalte": m.spalte, "je": {p.pid: p for p in m.punkte}}
                           for b in a["bloecke"][:1] for m in b.merkmale]
        return seite(request, "auftrag_labor.html", a=a, anlagen=anlagen, prozess_link=prozess_link,
                     rx_proben=rx_proben, tabelle_spalten=tabelle_spalten, zwischen=zwischen,
                     auffaellig=[m for m in merkmale if m.kennzahlen["aus"]],
                     kritisch=[m for m in merkmale if m.kennzahlen["trend"].get("kritisch")])

    @app.get("/proben", response_class=HTMLResponse)
    def proben(request: Request, q: str = "", anlage: str = "", material: str = "", zeitraum: str = "",
               von: str = "", bis: str = "", status: str = ""):
        """Materialprüfergebnisse: Proben suchen (Freitext) und filtern (Anlage, Material, Zeitraum, Status)."""
        q = q.strip()
        if q and (treffer := repo.probe(q.upper())) is not None:
            return RedirectResponse(f"/probe/{quote(treffer['PROBEID'])}", status_code=303)

        def tag(t: str) -> dt.datetime | None:
            try:
                return dt.datetime.strptime(t.strip(), "%Y-%m-%d")
            except ValueError:
                return None
        heute = dt.datetime.combine(dt.date.today(), dt.time())
        d_von, d_bis = tag(von), tag(bis)
        if d_bis is not None:
            d_bis += dt.timedelta(days=1)                       # "bis" einschließlich dieses Tages
        if zeitraum in ZEITRAUM_PROBEN and not (d_von or d_bis):
            tage = ZEITRAUM_PROBEN[zeitraum][1]
            d_von = heute - dt.timedelta(days=tage - 1) if tage else None
        stati = {"offen": ["angelegt", "Angelegt", "in_pruefung", "In Prüfung"], "frei": ["frei", "Frei"],
                 "gesperrt": ["gesperrt", "Gesperrt"]}.get(status)
        f = {"q": q, "anlage": anlage, "material": material.strip(), "zeitraum": zeitraum, "von": von, "bis": bis,
             "status": status}
        gefiltert = any(f[k] for k in ("anlage", "material", "zeitraum", "von", "bis", "status"))
        proben = repo.suche_proben(q, anlage=anlage or None, material=material, von=d_von, bis=d_bis, status=stati,
                                   limit=200 if gefiltert else 50)
        from urllib.parse import urlencode

        def link(k: str) -> str:
            return "?" + urlencode({n: v for n, v in {**f, "zeitraum": k, "von": "", "bis": ""}.items() if v})
        eigen = bool(f["von"] or f["bis"])
        zeitraeume = [(text, link(k), not eigen and zeitraum == k) for k, (text, _) in ZEITRAUM_PROBEN.items()]
        zeitraeume.append(("Alle", link(""), not eigen and zeitraum not in ZEITRAUM_PROBEN))
        # Suche passt genau auf eine Auftragsnummer: direkt zur Gesamtübersicht anbieten
        auftraege = sorted({str(p.get("AUFTRAG") or "").strip() for p in proben
                            if q and str(p.get("AUFTRAG") or "").strip() == q})
        return seite(request, "proben.html", q=q, f=f, proben=proben, gefiltert=gefiltert, auftraege=auftraege,
                     zeitraeume=zeitraeume, anlagen=[a.key for a in stamm.anlagen()])

    # ------------------------------------------------------------------ API
    @app.post("/api/proben", dependencies=[Depends(api_schluessel)])
    def api_anlegen(anfrage: ProbeAnfrage):
        try:
            probe = probe_anlegen(cfg, repo, stamm, anlage=anfrage.anlage, teilenummer=anfrage.teilenummer,
                                  material=anfrage.material, verfahren=anfrage.verfahren or cfg.verfahren, charge=anfrage.charge,
                                  auftrag=anfrage.auftrag, benutzer=anfrage.benutzer,
                                  pruefungen=anfrage.pruefungen, drucken=False)
        except ValueError as e:
            raise HTTPException(422, str(e))
        gedruckt, druckfehler = 0, None
        if anfrage.drucken:
            try:
                with druck_lock:
                    gedruckt = labels_drucken(cfg, repo, stamm, probe.pid, benutzer=anfrage.benutzer)
            except Exception as e:
                druckfehler = str(e)
        return {"pid": probe.pid, "pruefungen": probe.pruefungen, "labels": gedruckt,
                "druckfehler": druckfehler, "warnungen": probe.warnungen}

    @app.get("/api/proben/{pid}", dependencies=[Depends(api_schluessel)])
    def api_probe(pid: str):
        probe = repo.probe(pid)
        if probe is None:
            raise HTTPException(404, "nicht gefunden")
        return {"probe": probe, "pruefauftraege": repo.pruefauftraege(pid)}

    @app.get("/api/offen", dependencies=[Depends(api_schluessel)])
    def api_offen(anlage: str = ""):
        return repo.offene_pruefauftraege(anlage or None)

    @app.get("/health")
    def health():
        try:
            repo.offene_je_anlage()
            return {"status": "ok"}
        except Exception as e:
            return JSONResponse({"status": "fehler", "detail": str(e)}, status_code=503)

    @app.exception_handler(AnmeldungNoetig)
    def anmeldung(request: Request, exc: AnmeldungNoetig):
        if request.url.path.startswith("/api"):
            return JSONResponse({"detail": "Anmeldung erforderlich"}, status_code=401)
        return RedirectResponse(f"/anmelden?weiter={quote(exc.weiter, safe='')}", status_code=303)

    @app.exception_handler(NurLesenFehler)
    def nur_lesen(request: Request, exc: NurLesenFehler):
        if request.url.path.startswith("/api"):
            return JSONResponse({"detail": str(exc)}, status_code=409)
        return tpl.TemplateResponse(request, "fehler.html", {"cfg": cfg, "pfad": request.url.path, "meldung": None,
                                                             "text": str(exc), "titel": "Lesemodus",
                                                             "lesemodus": True}, status_code=409)

    @app.exception_handler(Exception)
    def unerwartet(request: Request, exc: Exception):
        """Statt nur „Internal Server Error“: Fehler ins Log (mit Traceback) und lesbar im Browser anzeigen."""
        logging.getLogger("ramex.web").exception("Fehler bei %s %s", request.method, request.url.path)
        text = f"{type(exc).__name__}: {exc}"[:1500]
        if request.url.path.startswith("/api") or request.url.path.startswith("/mcp"):
            return JSONResponse({"detail": text}, status_code=500)
        return tpl.TemplateResponse(request, "fehler.html", {"cfg": cfg, "pfad": request.url.path, "meldung": None,
                                                             "text": text + "\n\n(Details in log/ramex.log)",
                                                             "titel": "Interner Fehler"}, status_code=500)

    @app.exception_handler(HTTPException)
    def http_fehler(request: Request, exc: HTTPException):
        if request.url.path.startswith("/api") or request.url.path == "/health":
            return JSONResponse({"detail": exc.detail}, status_code=exc.status_code)
        titel = {401: "Anmeldung erforderlich", 403: "Gesperrt", 404: "Nicht gefunden"}.get(exc.status_code, "Fehler")
        return tpl.TemplateResponse(request, "fehler.html", {"cfg": cfg, "pfad": request.url.path, "meldung": None,
                                                             "text": exc.detail, "titel": titel},
                                    status_code=exc.status_code, headers=exc.headers)

    return app

