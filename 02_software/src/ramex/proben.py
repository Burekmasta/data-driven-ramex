"""Probe in der Produktion anlegen: Proben-ID vergeben, Prüfaufträge anlegen, Labels drucken.

Das ist der neue Startpunkt des Ablaufs. Bisher entstand die PID erst im Labor beim Transfer;
jetzt entsteht sie an der Anlage und begleitet die Prüfkörper durch alle Prüfungen.
Anlage, Bereich und Drucker kommen aus den Stammdaten (stammdaten.py).
"""
from __future__ import annotations

import datetime as dt
import logging
from dataclasses import dataclass, field

from . import pruefplan as pp
from .config import Konfig
from .db import Repository
from .labels import DateiDrucker, LabelDaten, drucker_aus_konfig, scan_inhalt, zpl
from .stammdaten import StammdatenRepo

log = logging.getLogger(__name__)


@dataclass
class NeueProbe:
    pid: str
    pruefungen: list[str]
    labels: int = 0
    warnungen: list[str] = field(default_factory=list)


def probe_anlegen(cfg: Konfig, repo: Repository, stamm: StammdatenRepo, *, anlage: str, teilenummer: str,
                  material: str, verfahren: str, charge: str, auftrag: str = "", benutzer: str = "",
                  pruefungen: list[str] | None = None, drucken: bool = True) -> NeueProbe:
    a = stamm.anlage(anlage)
    if a is None or not a.aktiv:
        raise ValueError(f"Anlage '{anlage}' ist nicht angelegt oder deaktiviert")
    teil_stamm = repo.teil_stamm(teilenummer)
    spec = repo.material_spec(material, verfahren)
    plan = pruefungen or pp.pruefplan_neue_probe(spec, teil_stamm, a.pruefungen)
    ungueltig = [p for p in plan if p not in pp.PRUEFUNGEN]
    if ungueltig:
        raise ValueError(f"Unbekannte Prüfung(en): {', '.join(ungueltig)}")

    warnungen = []
    # Fehlende Spezifikation schon in der Produktion melden, nicht erst im Labor
    if spec is None:
        warnungen.append(f"Keine Spezifikation für {material} / {verfahren} in Stamm_Material – Labels nach "
                         f"Ersatzregel ({', '.join(plan)}), Transfer im Labor wird scheitern")
    if a.drucker is None:
        warnungen.append(f"Für {a.name} ist kein Labeldrucker eingerichtet")

    with repo.rx_transaktion() as c:
        pid = repo.naechste_pid(c)
        repo.lege_probe_an(c, pid, "label", ERSTELLT_VON=benutzer, ANLAGE=a.maschinennr or a.key, TEILENUMMER=teilenummer,
                           MATERIAL=material, VERFAHREN=verfahren, CHARGE=charge, AUFTRAG=auftrag)
        repo.lege_pruefauftraege_an(c, pid, plan)

    probe = NeueProbe(pid, plan, warnungen=warnungen)
    if drucken:
        probe.labels = labels_drucken(cfg, repo, stamm, pid, benutzer=benutzer)
    log.info("Probe %s angelegt (Anlage %s, Prüfungen %s)", pid, a.key, plan)
    return probe


def labels_drucken(cfg: Konfig, repo: Repository, stamm: StammdatenRepo, pid: str, *,
                   pruefmethode: str | None = None, anzahl: int | None = None, benutzer: str = "") -> int:
    """Druckt je Prüfauftrag die eingestellte Anzahl Labels (oder nur für eine Prüfmethode – Nachdruck)
    auf dem Drucker der Anlage bzw. ihres Bereichs."""
    probe = repo.probe(pid)
    if probe is None:
        raise ValueError(f"Proben-ID {pid} ist nicht in RX_Probe registriert")
    a = stamm.anlage(probe.get("ANLAGE") or "")
    if a is None or a.drucker is None:
        raise ValueError(f"Für Anlage {probe.get('ANLAGE') or '-'} ist kein aktiver Labeldrucker eingerichtet")
    # Lesemodus: PIDs sind nur lokal vergeben -> keine echten Etiketten, nur ZPL-Dateien im Label-Ordner
    drucker = (DateiDrucker(a.drucker.name, cfg.label_ordner) if repo.nur_lesen
               else drucker_aus_konfig(a.drucker.name, a.drucker.konfig))
    methoden = [pruefmethode] if pruefmethode else [p["PRUEFMETHODE"] for p in repo.pruefauftraege(pid)]
    je = anzahl or a.labels_pro_pruefung
    gesamt = 0
    for m in methoden:
        daten = label_daten(cfg, probe, m, a.key)
        drucker.drucke(zpl(daten, a.drucker.konfig, je))
        with repo.rx_transaktion() as c:
            repo.label_log(c, pid, m, je, a.drucker.name, benutzer)
        gesamt += je
    return gesamt


def label_daten(cfg: Konfig | None, probe: dict, pruefmethode: str, anlage: str) -> LabelDaten:
    """Labeltext + QR-Inhalt (Tastenfolge für die testXpert-Maske dieser Prüfmethode)."""
    erstellt = probe.get("ERSTELLT_AM")
    d = LabelDaten(pid=probe["PROBEID"], pruefmethode=pruefmethode, teilenummer=probe.get("TEILENUMMER") or "",
                   charge=probe.get("CHARGE") or "", material=probe.get("MATERIAL") or "", anlage=anlage,
                   auftrag=probe.get("AUFTRAG") or "",
                   verfahren=probe.get("VERFAHREN") or (cfg.verfahren if cfg else "RAM-Ex"),
                   datum=erstellt.date() if isinstance(erstellt, dt.datetime) else None)
    if cfg is not None:
        d.inhalt = scan_inhalt(d, cfg.scan_vorlagen.get(pruefmethode), cfg.scan_tabs, cfg.scan_ende)
    return d


def label_vorschau(repo: Repository, stamm: StammdatenRepo, pid: str,
                   cfg: Konfig | None = None) -> list[dict[str, object]]:
    """Alle Labels der Probe so, wie sie gedruckt werden (je Prüfauftrag × Labels je Prüfung) – als SVG."""
    from .labels import svg
    probe = repo.probe(pid)
    if probe is None:
        return []
    a = stamm.anlage(probe.get("ANLAGE") or "")
    dk = a.drucker.konfig if a and a.drucker else None
    if dk is None:
        from .config import Drucker as DruckerKonfig
        dk = DruckerKonfig()
    je = a.labels_pro_pruefung if a else 1
    out = []
    for p in repo.pruefauftraege(pid):
        daten = label_daten(cfg, probe, p["PRUEFMETHODE"], a.key if a else (probe.get("ANLAGE") or ""))
        bild = svg(daten, dk)
        felder = daten.inhalt.split("\t") if daten.inhalt and daten.inhalt != pid else []
        out += [{"methode": p["PRUEFMETHODE"], "svg": bild, "nr": i + 1, "von": je, "felder": felder}
                for i in range(min(je, 10))]
    return out


def testdruck(stamm: StammdatenRepo, drucker_id: int) -> None:
    d = stamm.drucker(drucker_id)
    if d is None:
        raise ValueError("Drucker nicht gefunden oder deaktiviert")
    drucker_aus_konfig(d.name, d.konfig).drucke(zpl(LabelDaten(pid="P0000000", pruefmethode="Testdruck", teilenummer="TEST", anlage=d.name), d.konfig))
