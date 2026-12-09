"""Inbetriebnahme-Check: Was fehlt noch, bevor RAMEX produktiv geht? (nur lesend)

Prüft gegen die echten Datenbanken und die Konfiguration:
  * Teile aus Planung, Belegung, Stammdaten und Ablieferungen: Spezifikation (Stamm_Material), Kombi-Prüfung
    (Stamm_Teilenummer), Messwerterfassung (SPC), Messintervall, Stundenleistung, Kavitäten
  * Prüfplan je Extruder und Teil: welche Prüfungen und wie viele Labels gedruckt würden (für die Freigabe
    durch das Labor, auch als CSV)
  * Mail (Versand, Empfänger je Gruppe), Drucker, Extruder-Stammdaten, Proben-ID-Sequenz, Sicherheit, Zwick-Ordner

Alle Datenbankverbindungen laufen mit Schreibsperre – der Check kann nichts verändern.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from . import pruefplan as pp

STUFEN = ("FEHLT", "WARN", "OK", "INFO")
MAIL_GRUPPEN = {
    "material_nio": "Flachzug/Ring/Rück n.i.O.", "material_io": "Freigabe i.O.", "moldflon_nio": "Moldflon n.i.O.",
    "moldflon_io": "Moldflon i.O.", "schlauch_nio": "Schlauchzug n.i.O.", "labor": "Übertragungsfehler ans Labor",
    "entwicklung": "fehlende Spezifikation",
}


@dataclass
class Abschnitt:
    titel: str
    zeilen: list[tuple[str, str]] = field(default_factory=list)

    def add(self, stufe: str, text: str) -> None:
        self.zeilen.append((stufe, text))

    @property
    def schlechteste(self) -> str:
        return next((s for s in STUFEN if any(z[0] == s for z in self.zeilen)), "OK")


@dataclass
class Ergebnis:
    abschnitte: list[Abschnitt] = field(default_factory=list)
    pruefplan: list[dict[str, Any]] = field(default_factory=list)

    def zaehle(self, stufe: str) -> int:
        return sum(1 for a in self.abschnitte for s, _ in a.zeilen if s == stufe)

    def text(self) -> str:
        out = []
        for a in self.abschnitte:
            out.append(f"\n== {a.titel} ==")
            out += [f"{s:<6} {t}" for s, t in a.zeilen]
        out.append(f"\n{self.zaehle('FEHLT')} FEHLT · {self.zaehle('WARN')} WARN")
        return "\n".join(out)

    def pruefplan_csv(self) -> str:
        """Für das Labor zum Abhaken (Excel: Semikolon, UTF-8 mit BOM)."""
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Extruder", "Teilenummer", "Material", "Verfahren", "Quelle", "Prüfungen", "Labels je Prüfung",
                    "Labels gesamt", "Drucker", "Spezifikation", "OK Labor (x)", "Bemerkung"])
        for z in self.pruefplan:
            w.writerow([z["extruder"], z["teil"], z["material"], z["verfahren"], z["quelle"], ", ".join(z["pruefungen"]),
                        z["labels_je"], z["labels"], z["drucker"], "ja" if z["spec"] else "FEHLT", "", ""])
        return "﻿" + buf.getvalue()


def _sicher(abschnitt: Abschnitt, f: Callable[[], Any], was: str) -> Any:
    try:
        return f()
    except Exception as e:                       # fehlende Tabelle, keine Verbindung …
        abschnitt.add("FEHLT", f"{was}: {str(e).splitlines()[0][:200]}")
        return None


def pruefen(*, cfg: Any, repo: Any, stamm: Any, belegung: Any = None, planung: Any = None, ablieferung: Any = None,
            lager: Any = None, spc: Any = None, heute: dt.date | None = None) -> Ergebnis:
    heute = heute or dt.date.today()
    erg = Ergebnis()

    # ------------------------------------------------------------------ Extruder
    ab = Abschnitt("Extruder (Stammdaten)")
    erg.abschnitte.append(ab)
    anlagen = _sicher(ab, lambda: stamm.anlagen(nur_aktiv=True), "Anlagen lesen") or []
    if not anlagen:
        ab.add("FEHLT", "Keine aktiven Anlagen – stammdaten-import ausführen")
    for a in anlagen:
        fehlt = [n for n, v in (("Maschinennummer", a.maschinennr), ("Position im Hallenplan", a.pos_x is not None),
                                ("Labeldrucker", a.drucker)) if not v]
        nice = [n for n, v in (("Arbeitsplatz", a.arbeitsplatz), ("Abteilung in Leistungskennwerte", a.lk_abteilung))
                if not v]
        if fehlt:
            ab.add("FEHLT", f"{a.key}: {', '.join(fehlt)} fehlt")
        elif nice:
            ab.add("WARN", f"{a.key}: {', '.join(nice)} fehlt")
        else:
            ersatz = f" · Ersatz-Prüfung {', '.join(a.pruefungen)}" if a.pruefungen else ""
            ab.add("OK", f"{a.key} {a.maschinennr} · AP {a.arbeitsplatz}{ersatz} · {a.drucker.name}")

    # ------------------------------------------------------------------ Drucker
    ab = Abschnitt("Labeldrucker")
    erg.abschnitte.append(ab)
    for d in _sicher(ab, lambda: stamm.drucker_liste(nur_aktiv=True), "Drucker lesen") or []:
        if d["ART"] == "netzwerk":
            ab.add("OK" if d["HOST"] else "FEHLT",
                   f"{d['NAME']}: {d['HOST'] or 'keine IP-Adresse'}:{d['PORT']} · {d['BREITE_MM']:g}×{d['HOEHE_MM']:g} mm "
                   f"· {d['DPI']} dpi" + (" – Testdruck unter Stammdaten → Drucker" if d["HOST"] else ""))
        else:
            ab.add("WARN", f"{d['NAME']}: druckt nur in eine Datei ({d['ORDNER'] or cfg.label_ordner}) – für den "
                           "Betrieb auf 'netzwerk' mit IP-Adresse umstellen")

    # ------------------------------------------------------------------ Teile
    ab = Abschnitt("Teilenummern")
    erg.abschnitte.append(ab)
    from .stammdaten import RX_TEIL
    rx_teile = {t["TEILENUMMER"]: t for t in (_sicher(ab, lambda: stamm.teile(limit=100000), "RX_Teil lesen") or [])}
    herkunft: dict[str, set[str]] = {}

    def merke(t: str | None, quelle: str) -> None:
        if t and str(t).strip():
            herkunft.setdefault(str(t).strip(), set()).add(quelle)
    for t, x in rx_teile.items():
        if x.get("AKTIV"):
            merke(t, "Stammdaten")
    if planung is not None:
        for x in _sicher(ab, planung.auftraege, "Planung lesen") or []:
            merke(x.teilenummer, "Planung")
    if belegung is not None:
        for x in (_sicher(ab, belegung.alle, "Belegung lesen") or {}).values():
            merke(x.teilenummer, "Belegung")
    if ablieferung is not None:
        for x in _sicher(ab, lambda: ablieferung.liste(von=heute - dt.timedelta(days=365)), "Ablieferungen lesen") or []:
            merke(x["TEILENUMMER"], "Ablieferungen 12 Mon.")
    spc_teile = None
    if spc is not None:
        spc_teile = {str(t["Teilenummer"]).strip() for t in (_sicher(ab, spc.teileliste, "SPC lesen") or [])}
    else:
        ab.add("INFO", "Keine Verbindung zu EKTB_SPC_Teilenummer konfiguriert – Messwerterfassung nicht geprüft")
    zaehler = {"ok": 0, "fehlt": 0, "warn": 0}
    spec_cache: dict[tuple[str, str], Any] = {}
    teilinfo: dict[str, dict[str, Any]] = {}
    for t in sorted(herkunft):
        x = rx_teile.get(t)
        material, verfahren = ((x or {}).get("MATERIAL") or "", (x or {}).get("VERFAHREN") or "")
        stamm_tn = _sicher(ab, lambda: repo.teil_stamm(t), f"Stamm_Teilenummer {t}") if t else None
        key = (material, verfahren)
        if material and verfahren and key not in spec_cache:
            spec_cache[key] = _sicher(ab, lambda: repo.material_spec(material, verfahren),
                                      f"Stamm_Material {material}/{verfahren}")
        spec_dict = spec_cache.get(key)
        spec = spec_dict is not None
        teilinfo[t] = {"material": material, "verfahren": verfahren, "spec": spec, "spec_dict": spec_dict,
                       "stamm": stamm_tn}
        fehlt, warn = [], []
        if x is None:
            fehlt.append("nicht in RAMEX-Stammdaten (teile-import / Stammdaten → Teilenummern)")
        else:
            if not material or not verfahren:
                fehlt.append("Material/Verfahren leer")
            elif not spec:
                fehlt.append(f"keine Spezifikation in Stamm_Material für {material} / {verfahren} – Zwick-Transfer scheitert")
            if not x.get("PRUEF_INTERVALL_H"):
                warn.append("Messintervall leer (24 h)")
            if not x.get("STUNDENLEISTUNG"):
                warn.append("Stundenleistung leer (keine Terminprognose)")
            if not x.get("ROHRE"):
                warn.append("Rohre/Kavitäten leer")
            from .stammdaten import stangenlaenge
            if stangenlaenge(x)[0] is None:
                warn.append("Stangenlänge unbekannt (weder eingetragen noch aus Werkzeugmaßen)")
        if spc_teile is not None and t not in spc_teile:
            warn.append("nicht in EKTB_SPC_Teilenummer (Messwerterfassung nicht möglich)")
        quelle = ", ".join(sorted(herkunft[t]))
        if fehlt and herkunft[t] == {"Stammdaten"}:      # nirgends im Einsatz -> kein Hindernis für den Start
            warn, fehlt = fehlt + warn, []
        if fehlt:
            zaehler["fehlt"] += 1
            ab.add("FEHLT", f"{t} ({quelle}): {'; '.join(fehlt + warn)}")
        elif warn:
            zaehler["warn"] += 1
            ab.add("WARN", f"{t} ({quelle}): {'; '.join(warn)}")
        else:
            zaehler["ok"] += 1
    ab.zeilen.sort(key=lambda z: STUFEN.index(z[0]))   # Fehler zuerst
    ab.zeilen.insert(0, ("INFO", f"{len(herkunft)} Teile geprüft: {zaehler['ok']} vollständig, {zaehler['warn']} mit "
                                 f"Hinweisen, {zaehler['fehlt']} mit Fehlern (Fehler nur bei Teilen in Planung, "
                                 "Belegung oder Ablieferungen der letzten 12 Monate)"))

    # ------------------------------------------------------------------ Prüfplan je Extruder und Teil
    ab = Abschnitt("Prüfplan (was beim Labeldruck gedruckt würde)")
    erg.abschnitte.append(ab)
    bel = (_sicher(ab, belegung.alle, "Belegung lesen") or {}) if belegung is not None else {}
    geplant = (_sicher(ab, planung.auftraege, "Planung lesen") or []) if planung is not None else []
    for a in anlagen:
        teile: dict[str, str] = {}
        if a.key in bel and bel[a.key].teilenummer:
            teile[bel[a.key].teilenummer] = "Belegung"
        for x in geplant:
            if x.teilenummer and (x.anlage == a.key or (a.arbeitsplatz and x.arbeitsplatz == a.arbeitsplatz)):
                teile.setdefault(x.teilenummer, "Planung")
        for t, x in rx_teile.items():
            if x.get("AKTIV") and a.key in [e.strip() for e in (x.get("EXTRUDER") or "").split(",")]:
                teile.setdefault(t, "mögliche Extruder")
        for t, quelle in sorted(teile.items()):
            info = teilinfo.get(t) or {"material": "", "verfahren": "", "spec": False,
                                       "stamm": _sicher(ab, lambda: repo.teil_stamm(t), f"Stamm_Teilenummer {t}")}
            plan = pp.pruefplan_neue_probe(info.get("spec_dict"), info["stamm"], a.pruefungen)
            erg.pruefplan.append({"extruder": a.key, "teil": t, "material": info["material"],
                                  "verfahren": info["verfahren"], "quelle": quelle, "pruefungen": plan,
                                  "labels_je": a.labels_pro_pruefung, "labels": len(plan) * a.labels_pro_pruefung,
                                  "drucker": a.drucker.name if a.drucker else "–", "spec": info["spec"]})
    n_kombi = sum(1 for z in erg.pruefplan if pp.RINGZUG in z["pruefungen"])
    ab.add("INFO", f"{len(erg.pruefplan)} Kombinationen Extruder/Teil, davon {n_kombi} mit Ring/Rück. "
                   "Liste vom Labor freigeben lassen (CSV-Export).")
    for z in erg.pruefplan:
        if not z["spec"]:
            ab.add("WARN", f"{z['extruder']} · {z['teil']}: Material {z['material'] or '–'}/{z['verfahren'] or '–'} "
                           f"nicht in Stamm_Material – Ersatzregel: {', '.join(z['pruefungen'])}")

    # ------------------------------------------------------------------ Mail
    ab = Abschnitt("Mail")
    erg.abschnitte.append(ab)
    m = cfg.mail
    if m.backend != "smtp":
        ab.add("FEHLT", f"Versand aus: backend = '{m.backend}' – Mails landen nur als Datei in {m.ordner}. "
                        "[mail] backend = \"smtp\" mit smtp_host, absender, RAMEX_SMTP_PASSWORT eintragen")
    else:
        ab.add("OK" if m.smtp_host else "FEHLT", f"SMTP {m.smtp_host or '(kein Server)'}:{m.smtp_port}, Absender {m.absender}")
        if m.absender.endswith(".invalid"):
            ab.add("FEHLT", "Absender ist noch der Platzhalter")
    for g, wozu in MAIL_GRUPPEN.items():
        an = m.an(g)
        ab.add("OK" if an else "FEHLT", f"{g} ({wozu}): {', '.join(an) if an else 'keine Empfänger'}")
    if not cfg.kugel_kundenforderung:
        ab.add("WARN", "Kugeldruckhärte-Kundenforderung: Liste leer (aus Blatt 'Data' übernehmen)")

    # ------------------------------------------------------------------ Proben-ID
    ab = Abschnitt("Proben-ID")
    erg.abschnitte.append(ab)
    hoechste = _sicher(ab, repo._hoechste_legacy_pid, "höchste PID in Messungen_Material")
    if hoechste is not None:
        naechste = None
        if repo.ist_mssql:
            import sqlalchemy as sa
            naechste = _sicher(ab, lambda: _scalar(repo.rx_engine, sa.text(
                "SELECT CAST(current_value AS INT) FROM sys.sequences WHERE name = :n"),
                {"n": repo.pid_sequenz.split(".")[-1]}), "PID-Sequenz")
        else:
            from .db import RX_PID_ZAEHLER
            import sqlalchemy as sa
            naechste = _sicher(ab, lambda: _scalar(repo.rx_engine, sa.select(RX_PID_ZAEHLER.c.WERT)
                                                    .where(RX_PID_ZAEHLER.c.NAME == "PROBEID")), "PID-Zähler")
        if naechste is None:
            ab.add("FEHLT", f"PID-Sequenz fehlt (db-init) – höchste vorhandene PID P{hoechste:07d}")
        elif naechste <= hoechste:
            ab.add("FEHLT", f"PID-Sequenz steht bei {naechste}, höchste vorhandene PID ist P{hoechste:07d} – Doppelvergabe!")
        else:
            ab.add("OK", f"nächste PID nach {naechste} (höchste vorhandene P{hoechste:07d})")

    # ------------------------------------------------------------------ Sicherheit und Betrieb
    ab = Abschnitt("Sicherheit und Betrieb")
    erg.abschnitte.append(ab)
    ab.add("OK" if cfg.admin_passwort else "FEHLT", "Admin-Passwort (Stammdaten) " + ("gesetzt" if cfg.admin_passwort else
                                                                                    "fehlt: RAMEX_ADMIN_PASSWORT"))
    ab.add("OK" if cfg.api_schluessel else "WARN", "API-Schlüssel " + ("gesetzt" if cfg.api_schluessel else
                                                                       "fehlt: RAMEX_API_KEY (API offen im Werksnetz)"))
    if cfg.mcp_schreiben:
        ab.add("OK" if (cfg.mcp_schluessel or cfg.api_schluessel) else "FEHLT",
               "MCP: Ändern per Chat erlaubt" + ("" if (cfg.mcp_schluessel or cfg.api_schluessel) else " – OHNE Schlüssel!"))
    else:
        ab.add("INFO", "MCP: nur Lesen ([mcp] schreiben = false)")
    if cfg.lesemodus:
        ab.add("WARN", f"Lesemodus aktiv – RAMEX schreibt nichts in die Firmendatenbanken (lokal: {cfg.lokal_datei})")
    for e in cfg.eingaenge:
        ab.add("OK" if Path(e.ordner).is_dir() else "FEHLT", f"Zwick-Ordner Maschine {e.maschine}: {e.ordner}"
               + ("" if Path(e.ordner).is_dir() else " – nicht erreichbar"))
    if not cfg.eingaenge:
        ab.add("WARN", "Keine Zwick-Eingangsordner konfiguriert ([transfer] eingang)")
    for name, url in (("Leistungskennwerte", cfg.lk_db_url), ("SPC", cfg.spc_db_url), ("Messwerte", cfg.messwerte_db_url)):
        if not url:
            ab.add("WARN", f"Keine Verbindung zu EKTB_{name} konfiguriert")
    if lager is not None:
        n = len(_sicher(ab, lager.lager_liste, "Lager lesen") or [])
        ab.add("OK" if n else "WARN", f"{n} Lager eingerichtet" if n else "Kein Lager eingerichtet (Lager → Einrichten)")
    return erg


def _scalar(engine: Any, q: Any, params: dict[str, Any] | None = None) -> Any:
    with engine.connect() as c:
        return c.execute(q, params or {}).scalar()


def aus_konfig(cfg: Any) -> Ergebnis:
    """Für die Kommandozeile: alle Verbindungen mit Schreibsperre aufbauen und prüfen."""
    import sqlalchemy as sa

    from .ablieferung import AblieferungRepo
    from .belegung import BelegungRepo
    from .db import Repository, erzeuge_engine, schreibschutz
    from .lager import LagerRepo
    from .messwerterfassung import SpcRepo
    from .planung import PlanungRepo
    from .stammdaten import StammdatenRepo
    repo = Repository.aus_konfig(cfg)
    if not repo.nur_lesen:                     # Check darf nie schreiben – auch nicht in die RX_-Tabellen
        schreibschutz(repo.engine, "Materialdatenbank")          # gilt im Normalbetrieb auch für rx_engine
    if repo.getrennt:                          # Lesemodus: lokale SQLite-Datei ebenfalls nur lesen
        repo.rx_engine = schreibschutz(sa.create_engine(repo.rx_engine.url), "RAMEX-Tabellen")
    rx = repo.rx_engine
    spc = SpcRepo(schreibschutz(erzeuge_engine(cfg.spc_db_url), "EKTB_SPC_Teilenummer")) if cfg.spc_db_url else None
    return pruefen(cfg=cfg, repo=repo, stamm=StammdatenRepo(rx, cfg.label_ordner), belegung=BelegungRepo(rx),
                   planung=PlanungRepo(rx), ablieferung=AblieferungRepo(rx), lager=LagerRepo(rx), spc=spc)
