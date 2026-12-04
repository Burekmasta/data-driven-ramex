"""Ablauf der Messwerterfassung je Maschine: Auftrag starten/beenden, prüfen, übertragen.

Die Dialoge des Excel (Freigabe, Fehlermeldung, Auswahl_Bemerkung) werden zu einer Prüfseite zusammengefasst:
erst `bewerten` (zeigt, was zu entscheiden ist), dann `uebertragen` mit den Entscheidungen. Der Server prüft
beim Übertragen alles noch einmal – dem Browser wird nichts geglaubt.
"""
from __future__ import annotations

import datetime as dt
import html
import json
import logging
from dataclasses import asdict, dataclass, field
from typing import Any

import sqlalchemy as sa

from .benachrichtigung import Mailer, Nachricht
from .config import Konfig
from .db import Repository
from .messwerterfassung import (ABGESCHLOSSEN, FREIGABE_MASSNAHMEN, RX_MESSAUFTRAG, ZEIT_KOMMENTARE,
                                CpkErgebnis, Eingabe, LkMessRepo, MessFehler, MesswerteRepo, SpcRepo, Teiledaten,
                                Vorpruefung, cpk_berechnen, pruefe, uebertragungswerte, zeitstempel_erlaubt)
from .stammdaten import AnlageInfo, StammdatenRepo

log = logging.getLogger(__name__)


@dataclass
class Messplatz:
    anlage: AnlageInfo
    auftrag: str = ""
    teilenummer: str = ""
    charge: str = ""
    teil: Teiledaten | None = None
    uebertragungen: int = 0
    cpk: list[CpkErgebnis] = field(default_factory=list)

    @property
    def aktiv(self) -> bool:
        return bool(self.auftrag) and self.auftrag != ABGESCHLOSSEN and self.teil is not None


@dataclass
class Entscheidung:
    freigabe_massnahme: str = ""
    nio_aktion: str = ""          # "uebertragen" | "verwerfen"
    eg_aktion: str = ""           # "uebertragen" | "verwerfen"
    esp_kommentar: str = ""
    zeit_kommentar: str = ""


@dataclass
class Bewertung:
    vor: Vorpruefung
    pruefung_100: bool = False
    nio_id: int | None = None
    gesperrt: bool = False
    esp_kommentare: list[str] = field(default_factory=list)
    zeit: dict[str, int] | None = None

    @property
    def blockiert(self) -> str | None:
        if self.gesperrt and self.vor.nio and not self.pruefung_100:
            return ("Der Prozess ist gesperrt, die Freigabe kann nur durch eine Messung ohne N.I.O. Werte "
                    "wieder freigegeben werden.")
        return None

    @property
    def freigabe_noetig(self) -> bool:
        return self.gesperrt and not self.vor.nio and not self.pruefung_100

    @property
    def entscheidung_noetig(self) -> bool:
        if self.pruefung_100:
            return False
        return bool(self.freigabe_noetig or self.vor.nio or self.vor.eg or self.esp_kommentare or self.zeit)


class MessService:
    def __init__(self, cfg: Konfig, repo: Repository, stamm: StammdatenRepo, *, lk: LkMessRepo | None,
                 spc: SpcRepo | None, mw: MesswerteRepo | None, mailer: Mailer):
        self.cfg, self.repo, self.stamm = cfg, repo, stamm
        self.lk, self.spc, self.mw, self.mailer = lk, spc, mw, mailer

    @property
    def verfuegbar(self) -> str | None:
        fehlend = [n for n, v in (("EKTB_SPC_Teilenummer", self.spc), ("EKTB_Messwerte", self.mw),
                                  ("EKTB_Leistungskennwerte", self.lk)) if v is None]
        return ("Keine Verbindung konfiguriert: " + ", ".join(fehlend)) if fehlend else None

    # ------------------------------------------------------------------ Zustand
    def messplatz(self, key: str) -> Messplatz:
        a = self.stamm.anlage(key)
        if a is None or not a.aktiv:
            raise MessFehler(f"Anlage {key} ist nicht angelegt oder deaktiviert")
        with self.repo.rx_engine.connect() as c:
            r = c.execute(sa.select(RX_MESSAUFTRAG).where(RX_MESSAUFTRAG.c.ANLAGE == a.key)).mappings().first()
        if r is None:
            return Messplatz(a)
        cpk = [CpkErgebnis(**d) for d in json.loads(r["CPK"] or "[]")]
        return Messplatz(a, r["AUFTRAG"], r["TEILENUMMER"] or "", r["CHARGE"] or "",
                         Teiledaten.aus_json(r["TEILEDATEN"]) if r["TEILEDATEN"] else None,
                         r["UEBERTRAGUNGEN"] or 0, cpk)

    def _speichern(self, c: sa.Connection, key: str, **werte: Any) -> None:
        werte["GEAENDERT_AM"] = dt.datetime.now()
        if c.execute(sa.select(RX_MESSAUFTRAG.c.ANLAGE).where(RX_MESSAUFTRAG.c.ANLAGE == key)).first():
            c.execute(RX_MESSAUFTRAG.update().where(RX_MESSAUFTRAG.c.ANLAGE == key).values(**werte))
        else:
            c.execute(RX_MESSAUFTRAG.insert().values(ANLAGE=key, **{"AUFTRAG": "", "UEBERTRAGUNGEN": 0, **werte}))

    # ------------------------------------------------------------------ Auftrag
    def teileliste(self) -> list[dict[str, Any]]:
        return self.spc.teileliste() if self.spc else []

    def auftrag_starten(self, key: str, *, auftrag: str, teilenummer: str, charge: str) -> Messplatz:
        """Auftrag.Auftrag_laden."""
        if self.spc is None:
            raise MessFehler(self.verfuegbar or "SPC-Datenbank fehlt")
        auftrag, teilenummer, charge = auftrag.strip(), teilenummer.strip(), charge.strip()
        if not auftrag or not teilenummer:
            raise MessFehler("Auftragsnummer und Teilenummer angeben")
        teil = self.spc.teiledaten(teilenummer)
        if teil is None:
            raise MessFehler("Bitte wählen Sie eine Teilenummer aus der Liste (Teilenummer nicht vorhanden)")
        mp = self.messplatz(key)
        a = mp.anlage
        if self.repo.nur_lesen:
            log.info("Lesemodus: Auftrag %s nur lokal gestartet, nicht an EKTB_Leistungskennwerte gemeldet", auftrag)
        elif a.mw_lk_senden and self.lk is not None:
            self.lk.neuer_auftrag(maschine=a.maschinennr, abteilung=a.lk_abteilung, auftrag=auftrag,
                                  teilenummer=teilenummer, charge=charge)
        with self.repo.rx_transaktion() as c:
            werte: dict[str, Any] = dict(AUFTRAG=auftrag, TEILENUMMER=teilenummer, CHARGE=charge,
                                         TEILEDATEN=teil.json())
            if mp.auftrag != auftrag:          # gleicher Auftrag: Zähler und CPK bleiben (wie Excel)
                werte.update(UEBERTRAGUNGEN=0, CPK="[]")
            self._speichern(c, a.key, **werte)
        log.info("Messplatz %s: Auftrag %s / %s / %s gestartet", a.key, auftrag, teilenummer, charge)
        return self.messplatz(key)

    def auftrag_beenden(self, key: str) -> None:
        """'Ohne neuen Auftrag beenden'."""
        a = self.messplatz(key).anlage
        with self.repo.rx_transaktion() as c:
            self._speichern(c, a.key, AUFTRAG=ABGESCHLOSSEN, CHARGE="")

    # ------------------------------------------------------------------ Prüfen
    def bewerten(self, key: str, eingabe: Eingabe, stand: int) -> tuple[Messplatz, Bewertung]:
        mp = self.messplatz(key)
        if not mp.aktiv:
            raise MessFehler("Ein neuer Auftrag muss gestartet werden. -> Auftrag beenden.")
        if mp.uebertragungen != stand:
            raise MessFehler("An dieser Maschine wurde inzwischen eine Messung übertragen. "
                             "Bitte Seite neu laden und Werte prüfen.")
        teil = mp.teil
        assert teil is not None
        if teil.uebertragung_aus:
            raise MessFehler("Für diese Teilenummer ist die Datenübertragung ausgeschaltet.")
        fehlt = self.verfuegbar
        if fehlt:
            raise MessFehler(fehlt)
        vor = pruefe(teil, eingabe)
        b = Bewertung(vor, pruefung_100=teil.pruefung_100)
        if teil.pruefung_100:
            return mp, b
        a = mp.anlage
        b.nio_id, status = self.lk.prozessstatus(auftrag=mp.auftrag, teilenummer=mp.teilenummer,  # type: ignore
                                                  maschine=a.maschinennr)
        b.gesperrt = status == "Prozess gesperrt"
        if a.mw_kommentar_esp:
            b.esp_kommentare = self.spc.kommentare_esp()  # type: ignore[union-attr]
        m1 = teil.merkmale[0] if teil.merkmale else None
        if m1 is not None and m1.aktiv and m1.intervall_min:
            letzte = self.lk.letzte_zeit(auftrag=mp.auftrag, maschine=a.maschinennr,  # type: ignore[union-attr]
                                         nur_zp=not a.mw_gemeinsame_zeit)
            if letzte is not None:
                ist = int((dt.datetime.now() - letzte).total_seconds() // 60)
                if ist > m1.intervall_min + m1.intervall_tol:
                    b.zeit = {"soll": m1.intervall_min, "toleranz": m1.intervall_tol, "ist": ist}
        return mp, b

    # ------------------------------------------------------------------ Übertragen
    def uebertragen(self, key: str, eingabe: Eingabe, stand: int, ent: Entscheidung,
                    benutzer: str = "") -> dict[str, Any]:
        mp, b = self.bewerten(key, eingabe, stand)
        if self.repo.nur_lesen:
            raise MessFehler("Lesemodus: Messwerte werden nicht in die Firmendatenbanken übertragen. "
                             "Die Prüfung oben zeigt, was beim Übertragen passieren würde.")
        a, teil = mp.anlage, mp.teil
        assert teil is not None and self.lk is not None and self.mw is not None
        nio_za = b.vor.nio
        kommentar_esp = kommentar_zeit = ""

        if not b.pruefung_100:
            if b.blockiert:
                raise MessFehler(b.blockiert)
            # Entscheidungen vollständig? (sonst nichts tun – wie die nicht schließbaren Dialoge im Excel)
            if b.freigabe_noetig and ent.freigabe_massnahme not in FREIGABE_MASSNAHMEN:
                raise MessFehler("Bitte Maßnahme zur Freigabe wählen.")
            if b.vor.nio and ent.nio_aktion not in ("uebertragen", "verwerfen"):
                raise MessFehler("Bitte wählen, ob die n.i.O.-Messung übertragen oder verworfen wird.")
            if not b.vor.nio and b.vor.eg and ent.eg_aktion not in ("uebertragen", "verwerfen"):
                raise MessFehler("Bitte die Verletzung der Eingriffsgrenzen bestätigen.")
            if b.esp_kommentare and ent.esp_kommentar not in b.esp_kommentare:
                raise MessFehler("Bitte den Grund der Erststückprüfung wählen.")
            if b.zeit and ent.zeit_kommentar not in ZEIT_KOMMENTARE:
                raise MessFehler("Messintervall nicht eingehalten – bitte Bemerkung wählen.")

            if b.freigabe_noetig and b.nio_id is not None:
                self.lk.nio_freigeben(b.nio_id, ent.freigabe_massnahme)
                self._mail(self.lk.email_freigabe(self.spc.insel(mp.teilenummer)),  # type: ignore[union-attr]
                           "Messwerte außerhalb der Spezifikation", "#00cd00", mp, "Massnahme",
                           ent.freigabe_massnahme)
            if b.vor.nio:
                if ent.nio_aktion == "verwerfen":
                    return {"verworfen": True}
                if not a.mw_gemeinsame_zeit:
                    self.lk.nio_sperren(auftrag=mp.auftrag, teilenummer=mp.teilenummer, maschine=a.maschinennr)
                    self._mail(self.lk.email_nio(a.mw_insel), "Messwerte außerhalb der Spezifikation", "#FF0000",
                               mp, "Fehlertext", "\n".join(b.vor.nio_text))
            elif b.vor.eg:
                if ent.eg_aktion == "verwerfen":
                    return {"verworfen": True}
                if teil.arbeitsgang_ram and self.cfg.ram_eg_empfaenger:
                    self._mail(self.cfg.ram_eg_empfaenger, "RAM-Ex Stundenleistung", "#FFB90F", mp, "Fehlertext",
                               "\n".join(b.vor.eg_text))
            kommentar_esp, kommentar_zeit = ent.esp_kommentar, ent.zeit_kommentar

        # --- Datentransfer
        werte = uebertragungswerte(teil, eingabe)
        try:
            erste_id = self.mw.speichern(auftrag=mp.auftrag, vorgang=teil.vorgang, teilenummer=mp.teilenummer,
                                         maschine=a.maschinennr, charge=mp.charge, werte=werte,
                                         kommentar_esp=kommentar_esp, kommentar_zeit=kommentar_zeit)
        except MessFehler:
            raise
        except Exception as e:
            log.exception("Messwerte konnten nicht gespeichert werden")
            raise MessFehler(f"Datenübertragung nicht erfolgreich ({e}).") from e

        cpk_alt = {e.merkmal_nr: e for e in mp.cpk}
        for m in teil.aktive:
            if m.grafik == 1:
                cpk_alt[m.nr] = cpk_berechnen(m, self.mw.cpk_werte(
                    maschine=a.maschinennr, auftrag=mp.auftrag, vorgang=teil.vorgang, merkmal=m.merkmalsnummer))
        cpk_liste = [cpk_alt[n] for n in sorted(cpk_alt)]

        if a.mw_lk_senden:
            self.lk.cpk_senden(maschine=a.maschinennr, abteilung=a.lk_abteilung,
                               cpk={e.merkmal_nr: f"{e.cpk:.2f}" for e in cpk_liste if e.cpk is not None})
        zeitstempel = a.mw_zeitstempel in (1, 2) and zeitstempel_erlaubt(teil, eingabe)
        if zeitstempel:
            self.lk.zeitstempel(auftrag=mp.auftrag, teilenummer=mp.teilenummer[:8], maschine=a.maschinennr,
                                pplan="ESP" if a.mw_zeitstempel == 1 else "ZP")
        with self.repo.rx_transaktion() as c:
            self._speichern(c, a.key, UEBERTRAGUNGEN=mp.uebertragungen + 1,
                            CPK=json.dumps([asdict(e) for e in cpk_liste], ensure_ascii=False))
        log.info("Messplatz %s: %d Messwerte übertragen (Messfolge %d) durch %s", a.key, len(werte), erste_id,
                 benutzer or "?")
        return {"verworfen": False, "anzahl": len(werte), "messfolge": erste_id, "nio": nio_za,
                "zeitstempel": zeitstempel}

    def verlauf(self, key: str, merkmal: str = "") -> tuple[Messplatz, list[dict[str, Any]]]:
        mp = self.messplatz(key)
        if self.mw is None or not mp.auftrag:
            return mp, []
        return mp, self.mw.verlauf(auftrag=mp.auftrag, teilenummer=mp.teilenummer,
                                   maschine=mp.anlage.maschinennr, merkmal=merkmal)

    # ------------------------------------------------------------------ Mail
    def _mail(self, an: list[str], betreff: str, farbe: str, mp: Messplatz, titel: str, text: str) -> None:
        body = (f'<p style="font-size:24px;font-weight:bold;color:{farbe}">EKTB Messwerterfassung</p>'
                f"<p>Teilenummer: {html.escape(mp.teilenummer)}<br>Maschine: {html.escape(mp.anlage.maschinennr)}"
                f"<br>Auftrag: {html.escape(mp.auftrag)}</p><p>{titel}:</p><p>"
                + "<br>".join(html.escape(z) for z in text.splitlines())
                + "</p><p>Diese E-Mail wurde automatisch erstellt.</p>")
        try:
            self.mailer.sende(Nachricht(an, betreff, f"<html><body>{body}</body></html>"))
        except Exception:
            log.exception("Mail '%s' konnte nicht versendet werden", betreff)
