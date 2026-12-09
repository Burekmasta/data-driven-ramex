"""Ein Zwick-Export -> Prüfung -> Datenbank -> Status -> Mail.

Ersetzt im VBA: Datenexport.DB_Datenexport, Spezification.SpezifikationsCheck (Rahmen),
Database_tools.transmission und DB_ToleranzLog. Ohne Dialogfenster: alle Entscheidungen, die
früher per MsgBox abgefragt wurden, kommen aus der Exportdatei, den Stammdaten oder der Konfiguration.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import logging
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Mapping

from . import benachrichtigung as mail
from . import kennwerte as kw
from . import pruefplan as pp
from .auswertung import Auswertung, SpezFehler, fehlende_messwerte, ist_wahr, spec_rohwerte, werte_aus
from .config import Konfig
from .db import PROBE_FREI, PROBE_GESPERRT, PROBE_IN_PRUEFUNG, Repository
from .kennwerte import kennwert_fuer_ueberschrift
from .zwick import ExportFehler, ZwickExport, lese_export, zahl

log = logging.getLogger(__name__)


class Ergebnis(str, Enum):
    IO = "io"                       # Probe freigegeben
    TEIL_IO = "teil_io"             # Prüfung i.O., weitere Prüfungen (Ring/Rück) stehen noch aus
    NIO = "nio"                     # Probe/Nester gesperrt
    WARTET = "wartet_auf_werte"     # geforderte Messwerte fehlen im Export
    FEHLER = "fehler"               # fachlicher oder technischer Fehler, nichts gespeichert
    DUPLIKAT = "duplikat"           # Datei wurde bereits übertragen


@dataclass
class TransferErgebnis:
    ergebnis: Ergebnis
    meldung: str
    pid: str | None = None
    pruefmethode: str | None = None
    status: str | None = None
    gesperrte_nester: set[int] = field(default_factory=set)
    auswertung: Auswertung | None = None
    dry_run: bool = False


class _Abbruch(Exception):
    def __init__(self, ergebnis: Ergebnis, meldung: str):
        super().__init__(meldung)
        self.ergebnis = ergebnis
        self.meldung = meldung


def datei_hash(pfad: Path) -> str:
    return hashlib.sha256(pfad.read_bytes()).hexdigest()


def db_wert(wert: Any, nio: bool, dezimal: str) -> str:
    """Wie das VBA: auf 3 Stellen gerundet, als Text, n.i.O.-Werte mit '*' (Kennzeichnung für den DataViewer)."""
    z = None if isinstance(wert, str) and not wert.strip() else zahl(wert)
    if z is None:
        return "" if wert is None else str(wert).strip()
    s = f"{round(z, 3):.3f}".rstrip("0").rstrip(".")
    if s == "-0":
        s = "0"
    s = s.replace(".", dezimal)
    return s + "*" if nio else s


class TransferService:
    def __init__(self, cfg: Konfig, repo: Repository, mailer: mail.Mailer):
        self.cfg = cfg
        self.repo = repo
        self.mailer = mailer

    # ------------------------------------------------------------------ öffentlich
    def verarbeite(self, pfad: str | Path, maschine: str, dry_run: bool = False) -> TransferErgebnis:
        pfad = Path(pfad)
        if self.repo.nur_lesen and not dry_run:
            return TransferErgebnis(Ergebnis.FEHLER, "Lesemodus: Übertragen in die Materialdatenbank ist gesperrt "
                                                     "(nur Prüflauf mit --dry-run möglich).")
        h = datei_hash(pfad)
        if not dry_run and self.repo.bereits_uebertragen(h):
            return TransferErgebnis(Ergebnis.DUPLIKAT, "Datei wurde bereits erfolgreich übertragen")
        try:
            erg = self._verarbeite(pfad, maschine, dry_run)
        except _Abbruch as a:
            erg = TransferErgebnis(a.ergebnis, a.meldung)
        except (ExportFehler, SpezFehler, pp.AblaufFehler) as e:
            erg = TransferErgebnis(Ergebnis.FEHLER, str(e))
        except Exception as e:  # unerwartet: protokollieren, nichts ist gespeichert (Transaktion)
            log.exception("Unerwarteter Fehler bei %s", pfad.name)
            erg = TransferErgebnis(Ergebnis.FEHLER, f"Unerwarteter Fehler: {e!r}")
        erg.dry_run = dry_run
        if not dry_run:
            try:
                self.repo.transfer_log(pfad.name, h, erg.ergebnis.value, erg.meldung, erg.pid, erg.pruefmethode, maschine)
            except Exception:
                log.exception("Transferprotokoll konnte nicht geschrieben werden")
            if erg.ergebnis in (Ergebnis.FEHLER, Ergebnis.WARTET):
                self._sende(mail.mail_labor(self.cfg.mail, betreff=f"Materialdaten: {pfad.name} – {erg.ergebnis.value}",
                                            text=erg.meldung))
        log.info("%s: %s – %s", pfad.name, erg.ergebnis.value, erg.meldung.splitlines()[0] if erg.meldung else "")
        return erg

    # ------------------------------------------------------------------ intern
    def _verarbeite(self, pfad: Path, maschine: str, dry_run: bool) -> TransferErgebnis:
        ex = lese_export(pfad)
        methode = ex.param("pruefmethode")
        koerper = ex.param("pruefkoerper")
        teil = ex.param("teilenummer")
        material = ex.param("material")
        verfahren = ex.param("verfahren")
        pid: str | None = ex.param("probenid").strip().upper() or None

        teil_stamm = self.repo.teil_stamm(teil)
        ablauf = pp.bestimme_ablauf(methode, koerper, teil_stamm)

        # --- Proben-ID
        if methode in (pp.RINGZUG, pp.RUECK):
            if not pid:
                raise _Abbruch(Ergebnis.FEHLER, f"{methode}: Parameter 'ProbenID' fehlt im Export")
            kopf = self.repo.probe_kopf(pid)
            if kopf is None:
                raise _Abbruch(Ergebnis.FEHLER, f"ProbenID {pid}: kein Flachzug in Messungen_Material gefunden")
            if teil and kopf.get("TEILENUMMER") and str(kopf["TEILENUMMER"]).strip() != teil:
                raise _Abbruch(Ergebnis.FEHLER, f"ProbenID {pid} gehört zu Teilenummer {kopf['TEILENUMMER']}, "
                                                f"Export sagt {teil}")
            vorhanden = self.repo.hat_ringzug(pid) if methode == pp.RINGZUG else self.repo.hat_rueck(pid)
            if vorhanden:
                raise _Abbruch(Ergebnis.FEHLER, f"{methode} zu ProbenID {pid} ist bereits vorhanden")
            material = material or str(kopf.get("MATERIAL") or "")
            spec: Mapping[str, Any] = teil_stamm or {}
        else:
            if pid and self.repo.hat_flachzug(pid):
                raise _Abbruch(Ergebnis.FEHLER, f"Zu ProbenID {pid} sind bereits Flachzug-Messungen gespeichert")
            mspec = self.repo.material_spec(material, verfahren)
            if mspec is None:
                if not dry_run:
                    self._sende(mail.mail_spec_fehlt(self.cfg.mail, material=material, verfahren=verfahren,
                                                     datei=pfad.name))
                raise _Abbruch(Ergebnis.FEHLER, f"Keine Spezifikation für Material '{material}' / Verfahren "
                                                f"'{verfahren}' in Stamm_Material")
            spec = mspec

        merkmale = pp.merkmale_fuer(methode, koerper)
        nester = ex.nester() if ablauf.mit_nestern else None

        # --- Vollständigkeit
        bemerkung = ex.param("bemerkung")
        fehlend = fehlende_messwerte(ex, merkmale, spec, nester)
        if any(m.spec == kw.KUGEL_SPEC for m in fehlend):
            if self.cfg.kugel_fehlt == "kommentar" and teil not in self.cfg.kugel_kundenforderung:
                fehlend = [m for m in fehlend if m.spec != kw.KUGEL_SPEC]
                bemerkung = (bemerkung + "\n\n " if bemerkung else "") + self.cfg.kugel_kommentar
        if fehlend:
            text = (f"Für {methode} (Material {material}, Verfahren {verfahren}, Teil {teil}) fehlen Messwerte:\n"
                    + "\n".join(f"- {m.bezeichnung}" for m in fehlend)
                    + "\nBitte im Export ergänzen und die Datei wieder in den Eingangsordner legen.")
            if pid and not dry_run and self.repo.probe(pid):
                with self.repo.rx_transaktion() as c:
                    self.repo.setze_pruefauftrag(c, pid, methode, "wartet_auf_werte", maschine, text)
            raise _Abbruch(Ergebnis.WARTET, text)

        # --- Auswertung + Status
        aus = werte_aus(ex, merkmale, spec, nester)
        if ablauf.mit_nestern:
            vorher = self.repo.gesperrte_nester(pid) if (pid and methode in (pp.RINGZUG, pp.RUECK)) else set()
            ring_da = bool(pid) and methode != pp.RINGZUG and self.repo.hat_ringzug(pid)  # type: ignore[arg-type]
            rueck_da = bool(pid) and methode != pp.RUECK and self.repo.hat_rueck(pid)     # type: ignore[arg-type]
            status = pp.status_nach_pruefung(ablauf, methode, ring_da, rueck_da)
            gesperrt = vorher | aus.gesperrte_nester
            nio_gesamt = bool(gesperrt) or aus.nio
        else:
            status = pp.STATUS_GESPERRT if aus.nio else pp.STATUS_FREI
            gesperrt = set()
            nio_gesamt = aus.nio

        if nio_gesamt:
            ergebnis = Ergebnis.NIO
        elif status == pp.STATUS_FREI:
            ergebnis = Ergebnis.IO
        else:
            ergebnis = Ergebnis.TEIL_IO

        meldung = self._meldung(ergebnis, status, gesperrt, aus)
        if dry_run:
            return TransferErgebnis(ergebnis, meldung, pid, methode, status, gesperrt, aus)

        # --- Schreiben: eine Transaktion (mc = Materialdatenbank, rc = RX_-Tabellen; oft dieselbe)
        with self.repo.beide_transaktionen() as (mc, rc):
            if pid is None:
                pid = self.repo.naechste_pid(rc)
            if not self.repo.probe_existiert(rc, pid):
                self.repo.lege_probe_an(rc, pid, "transfer", TEILENUMMER=teil, MATERIAL=material, VERFAHREN=verfahren,
                                        CHARGE=ex.param("charge"), AUFTRAG=ex.param("auftrag"), STATUS=PROBE_IN_PRUEFUNG)
            self.repo.lege_pruefauftraege_an(rc, pid, list(ablauf.pruefungen))

            tabelle = {pp.RINGZUG: "Messungen_Ring", pp.RUECK: "Messungen_Rueck"}.get(methode, "Messungen_Material")
            self.repo.fuege_messungen_ein(mc, tabelle, self._messzeilen(ex, aus, pid, maschine, methode, bemerkung))

            if methode == pp.RINGZUG:
                self.repo.teil_spec_log(mc, pid, "Datum_Ring", self._spec_log(spec, kw.RING_SPEC_LOG_GRUPPEN))
            elif methode == pp.RUECK:
                self.repo.teil_spec_log(mc, pid, "Datum_Rueck", self._spec_log(spec, kw.RUECK_SPEC_LOG_GRUPPEN))
            else:
                werte = self._spec_log(spec, kw.MATERIAL_SPEC_LOG_GRUPPEN)
                for f in kw.MATERIAL_KOMBI_FLAGS:
                    roh = {k.lower(): v for k, v in spec.items()}.get(f.lower())
                    werte[f] = "" if roh is None else ("1" if ist_wahr(roh) else "0")
                self.repo.material_spec_log(mc, pid, werte)

            self.repo.setze_status(mc, pid, status, gesperrt)
            for pruefung, teil_aus in self._je_pruefgeraet(methode, aus).items():
                self.repo.setze_pruefauftrag(rc, pid, pruefung, "nio" if teil_aus.nio else "io", maschine,
                                             teil_aus.nio_text())
            self.repo.setze_probe_status(rc, pid, PROBE_GESPERRT if nio_gesamt else
                                         (PROBE_FREI if status == pp.STATUS_FREI else PROBE_IN_PRUEFUNG))

        # --- Mail (nach dem Commit; ein Mailfehler macht die Übertragung nicht rückgängig)
        auftrag = ex.param("auftrag")
        nest_liste = sorted(set(nester)) if nester else None
        if nio_gesamt:
            self._sende(mail.mail_nio(self.cfg.mail, material=material, auftrag=auftrag, pid=pid, maschine=maschine,
                                      pruefmethode=methode, verlauf=self._verlauf(ablauf, methode, status),
                                      nio_text=aus.nio_text(), nester=nest_liste, gesperrt=gesperrt))
        elif status == pp.STATUS_FREI and (methode != pp.SCHLAUCHZUG or self.cfg.io_mail_bei_schlauchzug
                                           or not ablauf.mit_nestern):
            self._sende(mail.mail_io(self.cfg.mail, material=material, auftrag=auftrag, pid=pid, maschine=maschine,
                                     nester=nest_liste))
        return TransferErgebnis(ergebnis, meldung, pid, methode, status, gesperrt, aus)

    def _messzeilen(self, ex: ZwickExport, aus: Auswertung, pid: str, maschine: str, methode: str,
                    bemerkung: str) -> list[dict[str, Any]]:
        p = ex.param
        jetzt = dt.datetime.now()
        basis: dict[str, Any] = {
            "PROBEID": pid, "DATUM": jetzt, "TEILENUMMER": p("teilenummer"), "AUFTRAG": p("auftrag"),
            "CHARGE": p("charge"), "PRUFER": p("pruefer"), "MASCHINE": maschine,
            "PRUEFKOERPER": p("pruefkoerper"), "BEMERKUNG": bemerkung, "PROBENANNAHME": p("probenannahme"),
        }
        if methode in (pp.RINGZUG, pp.RUECK):
            basis["PRUEFMETHODE"] = methode
        else:
            basis["MATERIAL"] = p("material")
            basis["VERFAHREN"] = p("verfahren")

        spalten: list[tuple[int, str]] = []
        gesehen: set[str] = set()
        for i, u in enumerate(ex.ueberschriften):
            k = kennwert_fuer_ueberschrift(u)
            if k and k not in gesehen:
                gesehen.add(k)
                spalten.append((i, k))

        zaehler: dict[str, int] = {}
        zeilen = []
        for r, werte in enumerate(ex.zeilen):
            z = dict(basis)
            for i, k in spalten:
                wert = db_wert(werte[i], aus.nio_zelle(r, k), self.cfg.dezimaltrennzeichen)
                z[k] = wert
                if k == "NEST":
                    zaehler[wert] = zaehler.get(wert, 0) + 1
                    z["NESTLFDNR"] = str(zaehler[wert])
            zeilen.append(z)
        return zeilen

    @staticmethod
    def _je_pruefgeraet(methode: str, aus: Auswertung) -> dict[str, Auswertung]:
        """Flachzug-Export: Dichte/Shore/Kugeldruck haben eigene Prüfaufträge (eigenes Label) und bekommen
        ihr eigenes Ergebnis; der Flachzug-Auftrag nur die Zug-/Dehnungswerte. Andere Methoden: ein Auftrag."""
        if methode != pp.FLACHZUG:
            return {methode: aus}
        gruppen: dict[str, list] = {methode: []}
        for e in aus.ergebnisse:
            gruppen.setdefault(pp.geraet_fuer_spec(e.merkmal.spec), []).append(e)
        return {g: Auswertung(liste, reihe_gesperrt=aus.reihe_gesperrt and any(e.nio for e in liste))
                for g, liste in gruppen.items()}

    @staticmethod
    def _spec_log(spec: Mapping[str, Any], gruppen: tuple[str, ...]) -> dict[str, str]:
        out: dict[str, str] = {}
        for g in gruppen:
            out.update(spec_rohwerte(spec, g))
        return out

    @staticmethod
    def _verlauf(ablauf: pp.Ablauf, methode: str, status: str) -> str:
        if not ablauf.mit_nestern:
            return ""
        if status in (pp.STATUS_FL_RI_IO, pp.STATUS_FL_RUE_IO):
            return "Bereits geprüft: Flachzug"
        if status == pp.STATUS_FREI and ablauf is pp.Ablauf.FLACH_RING_RUECK:
            return {pp.RUECK: "Bereits geprüft: Flachzug, Ringzug",
                    pp.RINGZUG: "Bereits geprüft: Flachzug, Rückstellverhalten"}.get(methode, "")
        if status == pp.STATUS_FREI and ablauf is pp.Ablauf.FLACH_RING and methode == pp.RINGZUG:
            return "Bereits geprüft: Flachzug"
        return ""

    @staticmethod
    def _meldung(ergebnis: Ergebnis, status: str, gesperrt: set[int], aus: Auswertung) -> str:
        if ergebnis is Ergebnis.IO:
            return "Datenübertragung erfolgreich / Material ist freigegeben"
        if ergebnis is Ergebnis.TEIL_IO:
            return f"Datenübertragung erfolgreich / Status {status} – weitere Prüfungen ausstehend"
        nester = ", ".join(f"Nest {n}" for n in sorted(gesperrt))
        kopf = "Datenübertragung erfolgreich / N.I.O. Werte gefunden / "
        kopf += f"Gesperrt: {nester}" if nester else "Material ist gesperrt"
        return kopf + ("\n" + aus.nio_text() if aus.nio_text() else "")

    def _sende(self, n: mail.Nachricht) -> None:
        try:
            self.mailer.sende(n)
        except Exception:
            log.exception("Mail '%s' konnte nicht versendet werden", n.betreff)
