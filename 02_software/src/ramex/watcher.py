"""Überwacht die Eingangsordner und verarbeitet jede neue Exportdatei automatisch.

Polling statt Dateisystem-Events: auf Netzlaufwerken (K:\\) sind Events unzuverlässig.
Eine Datei wird erst verarbeitet, wenn sie sich zwei Durchläufe lang nicht mehr verändert hat
(TestXpert schreibt evtl. noch). Danach wird sie verschoben:
  io / teil_io / nio  -> archiv/JJJJ/MM/
  wartet_auf_werte    -> wartet_auf_werte/  (+ .txt mit dem, was fehlt)
  fehler / duplikat   -> fehler/            (+ .txt mit der Meldung)
Die alte Regel "nur eine Datei im Ordner" entfällt – jede Datei wird einzeln verarbeitet.
"""
from __future__ import annotations

import datetime as dt
import logging
import os
import shutil
import time
from pathlib import Path

from .config import Eingang, Konfig
from .transfer import Ergebnis, TransferService

log = logging.getLogger(__name__)
ENDUNGEN = {".xls", ".xlsx"}


def _ziel_frei(ordner: Path, name: str) -> Path:
    ordner.mkdir(parents=True, exist_ok=True)
    ziel = ordner / name
    if ziel.exists():
        stamm, endung = os.path.splitext(name)
        ziel = ordner / f"{stamm}_{dt.datetime.now():%Y%m%d_%H%M%S}{endung}"
    return ziel


class Watcher:
    def __init__(self, cfg: Konfig, service: TransferService):
        self.cfg = cfg
        self.service = service
        self._zuletzt: dict[Path, tuple[int, float]] = {}

    def _stabil(self, p: Path) -> bool:
        try:
            st = p.stat()
        except FileNotFoundError:
            return False
        sig = (st.st_size, st.st_mtime)
        alt = self._zuletzt.get(p)
        self._zuletzt[p] = sig
        if alt != sig:
            return False
        try:  # unter Windows schlägt das fehl, solange TestXpert die Datei offen hat
            with open(p, "rb+"):
                pass
        except OSError:
            return False
        return True

    def einmal(self) -> int:
        """Ein Durchlauf über alle Eingangsordner. Gibt die Zahl verarbeiteter Dateien zurück."""
        n = 0
        for e in self.cfg.eingaenge:
            if not e.ordner.is_dir():
                log.error("Eingangsordner nicht erreichbar: %s", e.ordner)
                continue
            for p in sorted(e.ordner.iterdir()):
                if p.suffix.lower() not in ENDUNGEN or p.name.startswith("~$") or not p.is_file():
                    continue
                if self._stabil(p):
                    self._verarbeite(p, e)
                    self._zuletzt.pop(p, None)
                    n += 1
        return n

    def _verarbeite(self, p: Path, e: Eingang) -> None:
        erg = self.service.verarbeite(p, e.maschine)
        if erg.ergebnis in (Ergebnis.IO, Ergebnis.TEIL_IO, Ergebnis.NIO):
            jetzt = dt.datetime.now()
            ziel = _ziel_frei(self.cfg.archiv / f"{jetzt:%Y}" / f"{jetzt:%m}", p.name)
        elif erg.ergebnis is Ergebnis.WARTET:
            ziel = _ziel_frei(self.cfg.wartet, p.name)
        else:
            ziel = _ziel_frei(self.cfg.fehler, p.name)
        shutil.move(str(p), str(ziel))
        if erg.ergebnis not in (Ergebnis.IO, Ergebnis.TEIL_IO, Ergebnis.NIO):
            ziel.with_suffix(ziel.suffix + ".txt").write_text(
                f"{dt.datetime.now():%d.%m.%Y %H:%M:%S} | {erg.ergebnis.value}\n\n{erg.meldung}\n", encoding="utf-8")

    def laufen(self) -> None:
        log.info("Watcher gestartet: %s", ", ".join(f"{e.ordner} (MNr {e.maschine})" for e in self.cfg.eingaenge))
        while True:
            try:
                self.einmal()
            except Exception:  # der Dienst darf nie wegen einer Datei stehen bleiben
                log.exception("Fehler im Watcher-Durchlauf")
            time.sleep(self.cfg.poll_sekunden)
