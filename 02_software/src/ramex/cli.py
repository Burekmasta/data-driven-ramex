"""Kommandozeile: ramex <befehl> --help"""
from __future__ import annotations

import argparse
import datetime as dt
import getpass
import logging
import logging.handlers
import sys
from pathlib import Path
from typing import Any

from . import benachrichtigung
from .config import Konfig, lade_konfig
from .db import Repository, erzeuge_engine, schreibschutz
from .stammdaten import StammdatenRepo

log = logging.getLogger("ramex")


def _logging(cfg: Konfig | None, verbose: bool) -> None:
    handler: list[logging.Handler] = [logging.StreamHandler()]
    if cfg is not None:
        cfg.log_ordner.mkdir(parents=True, exist_ok=True)
        handler.append(logging.handlers.TimedRotatingFileHandler(
            cfg.log_ordner / "ramex.log", when="midnight", backupCount=365, encoding="utf-8"))
    logging.basicConfig(level=logging.DEBUG if verbose else logging.INFO, handlers=handler,
                        format="%(asctime)s | %(levelname)s | %(name)s | %(message)s")


def _service(cfg: Konfig):
    from .transfer import TransferService
    repo = Repository.aus_konfig(cfg)
    return TransferService(cfg, repo, benachrichtigung.Mailer(cfg.mail)), repo


def _sammler(cfg: Konfig):
    from .pmquality import PmEinstellungen, Sammler
    from .prozessdaten import PM_QUALITY
    if (cfg.prozessdaten_quelle or "").strip().lower() not in PM_QUALITY:
        return None
    e = PmEinstellungen.aus_dict(cfg.prozessdaten, cfg.basis)
    s: Sammler

    def maschinen() -> list[str]:
        """Alle aktiven Anlagen mit Maschinennummer (plus die in [prozessdaten.maschinen] genannten).
        Das Anlagen-Kürzel (EX13) dient der automatischen Zuordnung zur PM-Einheit 13RAM…"""
        nrs = e.konfigurierte_maschinen()
        try:
            repo = Repository.aus_konfig(cfg)
            for a in StammdatenRepo(repo.rx_engine, cfg.label_ordner).anlagen(nur_aktiv=True):
                if a.maschinennr:
                    nrs.append(a.maschinennr)
                    s.hinweise[a.maschinennr] = a.key
        except Exception as ex:
            log.warning("Anlagen für PM-QUALITY nicht lesbar: %s", ex)
        return list(dict.fromkeys(nrs))
    s = Sammler(e, maschinen=maschinen)
    return s


def _sammler_starten(cfg: Konfig, app: Any) -> None:
    """PM-QUALITY-Sammler im Hintergrund von ramex web ([prozessdaten] sammler = false schaltet ab)."""
    s = getattr(app.state, "pm_sammler", None)
    if s is not None and cfg.prozessdaten.get("sammler", True):
        s._maschinen()                          # Zuordnung Kürzel -> Einheit vor dem ersten Live-Abruf
        s.starten()


def _web_app(cfg: Konfig):
    """Weboberfläche mit allen Datenquellen (auch für die MCP-Schnittstelle)."""
    from .hallenplan import LeistungskennwerteRepo
    from .messplatz import MessService
    from .messwerterfassung import LkMessRepo, MesswerteRepo, SpcRepo
    from .rohre import RohrRepo
    from .web import create_app
    repo = Repository.aus_konfig(cfg)

    def engine(url: str, name: str):
        if not url:
            return None
        e = erzeuge_engine(url)
        return schreibschutz(e, name) if cfg.lesemodus else e
    lk_e = engine(cfg.lk_db_url, "EKTB_Leistungskennwerte")
    spc_e = engine(cfg.spc_db_url, "EKTB_SPC_Teilenummer")
    mw_e = engine(cfg.messwerte_db_url, "EKTB_Messwerte")
    stamm = StammdatenRepo(repo.rx_engine, cfg.label_ordner)
    lk = LeistungskennwerteRepo(lk_e) if lk_e else None
    mess = MessService(cfg, repo, stamm, lk=LkMessRepo(lk_e) if lk_e else None,
                       spc=SpcRepo(spc_e) if spc_e else None, mw=MesswerteRepo(mw_e) if mw_e else None,
                       mailer=benachrichtigung.Mailer(cfg.mail))
    prozess, sammler = None, _sammler(cfg)
    if sammler is not None:              # PM-QUALITY: Quelle liest den Speicher des Sammlers, Live-Dienst für 1 s
        from .pmquality import LiveDienst, PmQualityQuelle
        prozess = PmQualityQuelle(sammler.e, speicher=sammler.speicher, live=LiveDienst(sammler))
    app = create_app(cfg, repo, stamm, lk, mess, RohrRepo(repo.rx_engine), prozess=prozess)
    app.state.pm_sammler = sammler
    return app


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="ramex", description="Materialdatenerfassung RAMEX")
    ap.add_argument("--config", help="Pfad zur ramex.toml (Standard: $RAMEX_CONFIG oder ./ramex.toml)")
    ap.add_argument("-v", "--verbose", action="store_true")
    sub = ap.add_subparsers(dest="befehl", required=True)

    sub.add_parser("watch", help="Eingangsordner dauerhaft überwachen und automatisch übertragen")
    sub.add_parser("mcp", help="MCP-Schnittstelle über stdio (zum Testen; LibreChat nutzt /mcp/ der Weboberfläche)")
    w = sub.add_parser("web", help="Weboberfläche für Produktion und Labor starten")
    w.add_argument("--host")
    w.add_argument("--port", type=int)

    pd_ = sub.add_parser("prozessdaten", help="PM-QUALITY: Werte abholen (Sammler) bzw. Stand anzeigen")
    pd_.add_argument("--einmal", action="store_true", help="nur ein Durchlauf, dann Ergebnis ausgeben")
    pd_.add_argument("--stand", action="store_true", help="Stand je Maschine/Kanal aus dem lokalen Speicher")
    pd_.add_argument("--datenpunkte", metavar="BATCH", help="alle Datenpunkte (Signale) eines Batches auflisten")
    pd_.add_argument("--messen", nargs="?", const="", metavar="EXTRUDER",
                     help="Antwortzeiten von PM-QUALITY und Abstand der Werte messen (Fehlersuche); "
                          "Extruder als Nummer (13), Kürzel (EX13) oder Maschinennummer")
    pd_.add_argument("--live-test", nargs="?", const="", metavar="EXTRUDER",
                     help="ein Signal 60 s lang jede Sekunde abfragen: kommen die Werte gleichmäßig oder in Schüben?")
    pd_.add_argument("--signal", default="t1", help="Signal für --live-test (t1, druck, …)")
    pd_.add_argument("--zuordnung", action="store_true",
                     help="je Maschine: PM-Einheit und aktuelle Charge (wie scan_all_extruders.py)")

    t = sub.add_parser("transfer", help="Eine Exportdatei übertragen")
    t.add_argument("datei")
    t.add_argument("--maschine", required=True)
    t.add_argument("--dry-run", action="store_true", help="Nur prüfen und Ergebnis anzeigen, nichts schreiben")

    p = sub.add_parser("probe", help="Probe anlegen, PID vergeben, Labels drucken")
    p.add_argument("--anlage", required=True)
    p.add_argument("--teil", required=True)
    p.add_argument("--material", required=True)
    p.add_argument("--verfahren", default="", help="Standard: [transfer] verfahren (RAM-Ex)")
    p.add_argument("--charge", required=True)
    p.add_argument("--auftrag", default="")
    p.add_argument("--pruefung", action="append", help="Prüfplan überschreiben (mehrfach möglich)")
    p.add_argument("--kein-druck", action="store_true")

    n = sub.add_parser("nachdruck", help="Labels einer Probe erneut drucken")
    n.add_argument("pid")
    n.add_argument("--pruefung")
    n.add_argument("--anzahl", type=int)

    s = sub.add_parser("status", help="Prüfaufträge einer Probe anzeigen")
    s.add_argument("pid")

    o = sub.add_parser("offen", help="Offene Prüfaufträge anzeigen")
    o.add_argument("--anlage")

    d = sub.add_parser("dsc", help="DSC-Dateien zu einer Probe in der DB ablegen")
    d.add_argument("pid")
    d.add_argument("dateien", nargs="+")

    si = sub.add_parser("stammdaten-import", help="Abteilungen, Bereiche, Anlagen, Drucker, Teile aus TOML einlesen")
    si.add_argument("datei")

    bi = sub.add_parser("belegung-import", help="Extruderbelegung aus RAM Planung.xlsx übernehmen")
    bi.add_argument("datei")

    ai = sub.add_parser("ablieferung-import", help="Ablieferungen aus RAM Planung.xlsx (Blatt Aufträge abgeliefert)")
    ai.add_argument("datei")

    pi = sub.add_parser("planung-import", help="Aufträge aus RAM Planung.xlsx (Blätter Pipeline, Prio-Liste) übernehmen")
    pi.add_argument("datei")

    ti = sub.add_parser("teile-import", help="Teile aus RAM Planung.xlsx (Blatt Extruderzuordnung) übernehmen")
    ti.add_argument("datei")
    ti.add_argument("--verfahren", default="RAM-Ex", help="für neue Teile ohne Verfahren (Standard: RAM-Ex)")
    ti.add_argument("--material-ueberschreiben", action="store_true",
                    help="Material durch den Rohstoff aus der Excel ersetzen, auch wenn schon eins eingetragen ist")

    ic = sub.add_parser("inbetriebnahme-check", help="Vor dem Echtbetrieb: Teile, Prüfplan, Mail, Drucker, PID prüfen (nur lesend)")
    ic.add_argument("--pruefplan", help="Prüfplan als CSV für das Labor speichern, z. B. pruefplan.csv")

    sub.add_parser("db-check", help="Firmendatenbanken nur lesend prüfen (Tabellen, Spalten, Dezimaltrennzeichen)")

    ri = sub.add_parser("rohre-import", help="Rohrsätze aus Bestandsführung.accdb übernehmen")
    ri.add_argument("datei")

    sub.add_parser("lager-regale", help="Regale des RAM-Stangenlagers anlegen (Regal 1–3 mit Ring-Reihen, Musterregal)")
    i = sub.add_parser("db-init", help="RX_-Tabellen und PID-Sequenz anlegen (bestehende Tabellen bleiben unberührt)")
    i.add_argument("--pid-start", type=int, help="Startwert der PID-Sequenz (Standard: höchste vorhandene + 1)")

    args = ap.parse_args(argv)
    cfg = lade_konfig(args.config)
    _logging(cfg, args.verbose)
    benutzer = getpass.getuser()

    if cfg.lesemodus:
        print(f"LESEMODUS: Firmendatenbanken nur lesend, RAMEX-eigene Daten in {cfg.lokal_datei}", file=sys.stderr)

    if args.befehl == "watch":
        if cfg.lesemodus:
            print("Im Lesemodus gesperrt: watch würde Messungen in die Materialdatenbank schreiben.")
            return 1
        from .watcher import Watcher
        service, _ = _service(cfg)
        Watcher(cfg, service).laufen()
        return 0

    if args.befehl == "prozessdaten":
        s = _sammler(cfg)
        if s is None:
            print('[prozessdaten] quelle = "pm_quality" ist nicht gesetzt', file=sys.stderr)
            return 1
        if args.messen is not None:
            s.messen(args.messen, ausgabe=lambda z: print(z, flush=True))
            return 0
        if args.live_test is not None:
            s.live_test(args.live_test, kanal=args.signal, ausgabe=lambda z: print(z, flush=True))
            return 0
        if args.zuordnung:
            from .pmquality import feld
            print("RAM-Einheiten in PM-QUALITY: " + ", ".join(str(feld(u, "name")) for u in s.einheiten()))
            for m in s._maschinen():
                try:
                    einheit = s.einheit_fuer(m) if (m in s.e.maschinen or s.hinweise.get(m)) else m
                    print(f"{m:>8} ({s.hinweise.get(m, '-')}) -> {einheit}  Charge {s.batch_fuer(m) or '–'}")
                except Exception as ex:
                    print(f"{m:>8} ({s.hinweise.get(m, '-')}) -> Fehler: {ex}")
            return 0
        if args.datenpunkte:
            for p in s.klient.datenpunkte(args.datenpunkte):
                print(f"{p.get('id')}\t{p.get('address')}\t{p.get('name', '')}")
            return 0
        if args.stand:
            for st in s.speicher.staende():
                t = dt.datetime.fromtimestamp(st["letzte_zeit"]).strftime("%d.%m.%Y %H:%M:%S") if st["letzte_zeit"] else "–"
                print(f"{st['maschine']:>8}  {st['kanal']:<7} Batch {st['batch'] or '–':<10} letzter Wert {t}  {st['fehler'] or ''}")
            print(f"Noch nachzuholen: {s.speicher.offen_s() / 3600:.1f} h (alle Kanäle zusammen)")
            return 0
        if args.einmal:
            for m, erg in s.einmal().items():
                print(f"{m}: {erg if isinstance(erg, str) else f'{erg} neue Werte'}")
            return 0
        s.schleife()                   # läuft bis Strg+C
        return 0

    if args.befehl in ("web", "mcp"):
        app = _web_app(cfg)
        if args.befehl == "mcp":            # MCP über stdio (z. B. Claude Desktop, MCP Inspector)
            import asyncio
            if getattr(app.state, "mcp", None) is None:
                print("Paket 'mcp' fehlt: .venv\\Scripts\\python -m pip install -r requirements.txt", file=sys.stderr)
                return 1
            asyncio.run(app.state.mcp.run_stdio_async())
            return 0
        _sammler_starten(cfg, app)
        import uvicorn
        uvicorn.run(app, host=args.host or cfg.web_host, port=args.port or cfg.web_port, log_config=None)
        return 0

    if args.befehl == "transfer":
        service, _ = _service(cfg)
        erg = service.verarbeite(Path(args.datei), args.maschine, dry_run=args.dry_run)
        print(f"{'[DRY-RUN] ' if erg.dry_run else ''}{erg.ergebnis.value}  PID={erg.pid or '-'}  Status={erg.status or '-'}")
        print(erg.meldung)
        return 0 if erg.ergebnis.value in ("io", "teil_io", "nio") else 1

    if args.befehl == "inbetriebnahme-check":
        from .inbetriebnahme import aus_konfig
        erg = aus_konfig(cfg)
        print(erg.text())
        if args.pruefplan:
            Path(args.pruefplan).write_text(erg.pruefplan_csv(), encoding="utf-8")
            print(f"Prüfplan ({len(erg.pruefplan)} Zeilen) gespeichert: {args.pruefplan}")
        return 1 if erg.zaehle("FEHLT") else 0

    if args.befehl == "db-check":
        from .db_check import db_check, engines_aus_konfig
        bericht = db_check({n: e and schreibschutz(e, n) for n, e in engines_aus_konfig(cfg).items()})
        print(bericht)
        print(f"\n{bericht.fehler} Fehler" if bericht.fehler else "\nAlles vorhanden.")
        return 1 if bericht.fehler else 0

    repo = Repository.aus_konfig(cfg)
    stamm = StammdatenRepo(repo.rx_engine, cfg.label_ordner)

    if args.befehl == "probe":
        from .proben import probe_anlegen
        pr = probe_anlegen(cfg, repo, stamm, anlage=args.anlage, teilenummer=args.teil, material=args.material,
                           verfahren=args.verfahren or cfg.verfahren, charge=args.charge, auftrag=args.auftrag, benutzer=benutzer,
                           pruefungen=args.pruefung, drucken=not args.kein_druck)
        print(f"Proben-ID {pr.pid}  Prüfungen: {', '.join(pr.pruefungen)}  Labels: {pr.labels}")
        for w in pr.warnungen:
            print(f"WARNUNG: {w}")
    elif args.befehl == "nachdruck":
        from .proben import labels_drucken
        print(f"{labels_drucken(cfg, repo, stamm, args.pid, pruefmethode=args.pruefung, anzahl=args.anzahl, benutzer=benutzer)} Labels gedruckt")
    elif args.befehl == "status":
        probe = repo.probe(args.pid)
        if probe is None:
            print(f"{args.pid} ist nicht in RX_Probe registriert")
            return 1
        print(f"{probe['PROBEID']}  {probe['STATUS']}  Anlage {probe['ANLAGE'] or '-'}  Teil {probe['TEILENUMMER']}  "
              f"Charge {probe['CHARGE']}")
        for a in repo.pruefauftraege(args.pid):
            print(f"  {a['PRUEFMETHODE']:<20} {a['STATUS']:<18} {a['ERLEDIGT_AM'] or ''}")
    elif args.befehl == "offen":
        for a in repo.offene_pruefauftraege(args.anlage):
            print(f"{a['PROBEID']}  {a['PRUEFMETHODE']:<20} {a['STATUS']:<18} {a['ANLAGE'] or '-':<10} "
                  f"Teil {a['TEILENUMMER']}  Ch. {a['CHARGE']}  seit {a['ANGELEGT_AM']}")
    elif args.befehl == "dsc":
        if repo.probe_kopf(args.pid) is None:
            print(f"Proben-ID {args.pid} nicht gefunden")
            return 1
        for f in map(Path, args.dateien):
            repo.dsc_ablegen(args.pid, f.name, f.read_bytes())
            print(f"{f.name} abgelegt")
    elif args.befehl == "db-init":
        repo.init_rx_tabellen(args.pid_start)
        stamm.init_tabellen()
        from .messwerterfassung import RX_MESSAUFTRAG
        RX_MESSAUFTRAG.create(repo.rx_engine, checkfirst=True)
        from .rohre import RohrRepo
        RohrRepo(repo.rx_engine).init_tabellen()
        from .betrieb import StillstandRepo
        StillstandRepo(repo.rx_engine).init_tabellen()
        from .lager import LagerRepo
        LagerRepo(repo.rx_engine).init_tabellen()
        from .belegung import BelegungRepo
        BelegungRepo(repo.rx_engine).init_tabellen()
        from .planung import PlanungRepo
        PlanungRepo(repo.rx_engine).init_tabellen()
        from .ablieferung import AblieferungRepo
        AblieferungRepo(repo.rx_engine).init_tabellen()
        wo = (f"lokal in {cfg.lokal_datei}" if cfg.lesemodus else
              f"in {repo.rx_engine.url.database}" if repo.getrennt else "in der Materialdatenbank")
        print(f"RX_-Tabellen, Stammdatentabellen und PID-Zähler {wo} angelegt")
    elif args.befehl == "lager-regale":
        from .lager import LagerRepo, regale_anlegen
        lr = LagerRepo(repo.rx_engine)
        lr.init_tabellen()
        neu = regale_anlegen(lr)
        print("angelegt: " + ", ".join(neu) if neu else "Alle Regale gab es schon – nichts geändert")
    elif args.befehl == "rohre-import":
        from .rohre import RohrRepo, archiviere_access, importiere_access, lese_accdb
        rr = RohrRepo(repo.rx_engine)
        rr.init_tabellen()
        for tabelle, n in archiviere_access(repo.rx_engine, args.datei).items():
            print(f"Archiv: {n} Zeilen -> {tabelle}")
        b = importiere_access(rr, lese_accdb(args.datei))
        print(f"{b['uebernommen']} Sätze übernommen, {b['vorhanden']} bereits vorhanden, "
              f"{len(b['uebersprungen'])} übersprungen, Sand: {b['sand']}")
        for z in b["uebersprungen"]:
            print("  übersprungen:", z)
        from .kardex import KardexRepo
        k = KardexRepo(rr).aus_bestand_anlegen()
        print(f"Kardex: {k['tablare']} Tablare angelegt, {k['zugeordnet']} Sätze zugeordnet (Fach im Browser bestätigen)")
    elif args.befehl == "belegung-import":
        from .belegung import BelegungRepo, importiere_planung
        bel = BelegungRepo(repo.rx_engine)
        bel.init_tabellen()
        stamm.init_tabellen()
        erg = importiere_planung(args.datei, stamm, bel, benutzer=benutzer)
        print(f"Belegung übernommen: {', '.join(erg['uebernommen']) or '-'}")
        if erg["unbekannt"]:
            print(f"Nicht zugeordnet (Maschinennummer in den Stammdaten fehlt): {', '.join(erg['unbekannt'])}")
    elif args.befehl == "ablieferung-import":
        from .ablieferung import AblieferungRepo, importiere_ablieferungen
        abl = AblieferungRepo(repo.rx_engine)
        abl.init_tabellen()
        erg = importiere_ablieferungen(args.datei, abl)
        print(f"Ablieferungen: {erg['zeilen']} Zeilen übernommen ({erg['ohne_datum']} ohne gültiges Datum)")
    elif args.befehl == "planung-import":
        from .planung import PlanungRepo, importiere_pipeline
        pl = PlanungRepo(repo.rx_engine)
        pl.init_tabellen()
        erg = importiere_pipeline(args.datei, pl, stamm, benutzer=benutzer)
        print(f"Aufträge: {erg['neu']} neu, {erg['aktualisiert']} aktualisiert")
    elif args.befehl == "teile-import":
        from .belegung import importiere_teile
        stamm.init_tabellen()
        erg = importiere_teile(args.datei, stamm, verfahren=args.verfahren,
                               material_ueberschreiben=args.material_ueberschreiben)
        print(f"Teile: {erg['neu']} neu, {erg['aktualisiert']} ergänzt")
        for x in erg["material_abweichend"]:
            print("  Material weicht ab (nicht geändert, siehe --material-ueberschreiben):", x)
    elif args.befehl == "stammdaten-import":
        print(stamm.importiere_toml(args.datei))
    return 0


if __name__ == "__main__":
    sys.exit(main())
