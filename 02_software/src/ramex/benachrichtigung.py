"""E-Mails per SMTP (statt Outlook-Automation: läuft ohne angemeldeten Benutzer und ohne Outlook).

Backend "datei" schreibt .eml-Dateien in einen Ordner – für Test und Probebetrieb.
"""
from __future__ import annotations

import datetime as dt
import html
import logging
import re
import smtplib
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path

from .config import Mail

log = logging.getLogger(__name__)


@dataclass
class Nachricht:
    an: list[str]
    betreff: str
    html: str


class Mailer:
    def __init__(self, cfg: Mail):
        self.cfg = cfg

    def sende(self, n: Nachricht) -> None:
        if not n.an:
            log.warning("Keine Empfänger für '%s' konfiguriert – Mail nicht versendet", n.betreff)
            return
        msg = EmailMessage()
        msg["From"] = self.cfg.absender
        msg["To"] = ", ".join(n.an)
        msg["Subject"] = n.betreff
        msg.set_content(re.sub(r"<[^>]+>", "", n.html))
        msg.add_alternative(n.html, subtype="html")
        if self.cfg.backend == "smtp":
            with smtplib.SMTP(self.cfg.smtp_host, self.cfg.smtp_port, timeout=30) as s:
                if self.cfg.starttls:
                    s.starttls()
                if self.cfg.benutzer:
                    s.login(self.cfg.benutzer, self.cfg.passwort)
                s.send_message(msg)
        else:
            self.cfg.ordner.mkdir(parents=True, exist_ok=True)
            name = dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".eml"
            (self.cfg.ordner / name).write_bytes(bytes(msg))
        log.info("Mail '%s' an %s", n.betreff, n.an)


def _seite(titel: str, farbe: str, absaetze: list[str], tabelle: list[tuple[str, str]] | None = None) -> str:
    teile = [f'<p style="font-size:28px;font-weight:bold;color:{farbe};margin:0 0 12px">{html.escape(titel)}</p>']
    teile += [f'<p style="font-size:15px;margin:4px 0">{html.escape(a)}</p>' for a in absaetze if a]
    if tabelle:
        zeilen = "".join(
            f'<tr><td style="padding:2px 12px 2px 0">{html.escape(k)}</td>'
            f'<td style="padding:2px 0;color:{"#c00" if v == "Gesperrt" else "#080"}">{html.escape(v)}</td></tr>'
            for k, v in tabelle)
        teile.append(f'<table style="font-size:15px;border-collapse:collapse;margin-top:8px">{zeilen}</table>')
    teile.append('<p style="font-size:12px;color:#666;margin-top:16px">Diese E-Mail wurde automatisch erstellt. '
                 'Die physikalischen Werte können Sie im DataViewer einsehen.</p>')
    return "<html><body style=\"font-family:Arial,sans-serif\">" + "".join(teile) + "</body></html>"


def _betreff(auftrag: str, pid: str, maschine: str, ergebnis: str) -> str:
    return f"Materialprüfung Auftrag: {auftrag} / ProbenID: {pid} / MNr: {maschine} Ergebnis: {ergebnis}"


def mail_io(cfg: Mail, *, material: str, auftrag: str, pid: str, maschine: str,
            nester: list[int] | None) -> Nachricht:
    gruppe = "moldflon_io" if material.upper().startswith("MF") else "material_io"
    tab = [(f"Nest {n}", "Frei") for n in nester] if nester else None
    return Nachricht(cfg.an(gruppe), _betreff(auftrag, pid, maschine, "In Ordnung"),
                     _seite("Freigabe!", "#008000", ["Die Probe wurde automatisiert freigegeben."], tab))


def mail_nio(cfg: Mail, *, material: str, auftrag: str, pid: str, maschine: str, pruefmethode: str,
             verlauf: str, nio_text: str, nester: list[int] | None, gesperrt: set[int]) -> Nachricht:
    if material.upper().startswith("MF"):
        gruppe = "moldflon_nio"
    elif pruefmethode == "Schlauchzug":
        gruppe = "schlauch_nio"
    else:
        gruppe = "material_nio"
    tab = [(f"Nest {n}", "Gesperrt" if n in gesperrt else "Frei") for n in nester] if nester else None
    absaetze = [f"Prüfmethode: {pruefmethode}", verlauf, *nio_text.splitlines()]
    return Nachricht(cfg.an(gruppe), _betreff(auftrag, pid, maschine, "Nicht in Ordnung"),
                     _seite("Gesperrt!", "#FF0000", absaetze, tab))


def mail_spec_fehlt(cfg: Mail, *, material: str, verfahren: str, datei: str) -> Nachricht:
    return Nachricht(cfg.an("entwicklung"),
                     f"Material nicht in der Datenbank vorhanden | Material: {material} Verfahren: {verfahren}",
                     _seite("Toleranzprüfung nicht möglich!", "#000000",
                            [f"Für Material {material} / Verfahren {verfahren} ist keine Spezifikation hinterlegt.",
                             f"Exportdatei: {datei}"]))


def mail_labor(cfg: Mail, *, betreff: str, text: str) -> Nachricht:
    return Nachricht(cfg.an("labor"), betreff, _seite(betreff, "#B26B00", text.splitlines()))
