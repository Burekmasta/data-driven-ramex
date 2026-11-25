"""Vorführmodus (/demo): Leitfaden, Zwick-Prüfung simulieren, versendete Mails ansehen. Nur in scripts/demo.py aktiv."""
from __future__ import annotations

import datetime as dt
import email
from email import policy
from pathlib import Path
from typing import Any, Callable
from urllib.parse import quote

from fastapi import APIRouter, HTTPException, Request
from fastapi.responses import HTMLResponse, RedirectResponse

from .. import pruefplan as pp
from ..benachrichtigung import Mailer
from ..config import Konfig
from ..db import Repository
from ..demo_daten import zwick_export
from ..transfer import Ergebnis, TransferService


def _mail_lesen(pfad: Path) -> dict[str, Any]:
    m = email.message_from_bytes(pfad.read_bytes(), policy=policy.default)
    teil = m.get_body(("html", "plain"))
    return {"name": pfad.name, "an": m["To"] or "", "betreff": m["Subject"] or "",
            "zeit": dt.datetime.fromtimestamp(pfad.stat().st_mtime), "inhalt": teil.get_content() if teil else ""}


def demo_router(cfg: Konfig, repo: Repository, seite: Callable[..., Any]) -> APIRouter:
    r = APIRouter(prefix="/demo")
    transfer = TransferService(cfg, repo, Mailer(cfg.mail))

    @r.get("")
    def leitfaden(request: Request):
        return seite(request, "demo.html")

    @r.post("/zwick/{pid}")
    async def zwick(request: Request, pid: str):
        f = await request.form()
        methode, io = str(f.get("methode", "")), f.get("variante") != "nio"
        probe = repo.probe(pid)
        if probe is None or methode not in pp.PRUEFMETHODEN:
            raise HTTPException(404, "Probe oder Prüfmethode unbekannt")
        datei = cfg.archiv.parent / "zwick_export" / f"{pid}_{methode}_{dt.datetime.now():%H%M%S}.xlsx"
        zwick_export(datei, pid=pid, methode=methode, probe=probe, io=io)
        erg = transfer.verarbeite(datei, maschine="17469")
        stufe = "demo_ok" if erg.ergebnis in (Ergebnis.IO, Ergebnis.TEIL_IO) else "demo_err"
        text = f"Zwick {methode}: {erg.meldung.splitlines()[0] if erg.meldung else erg.ergebnis.value}"
        return RedirectResponse(f"/probe/{quote(pid)}?m={stufe}&t={quote(text)}#pruefungen", status_code=303)

    @r.get("/mails")
    def mails(request: Request):
        ordner = cfg.mail.ordner
        liste = sorted((_mail_lesen(p) for p in ordner.glob("*.eml")), key=lambda m: m["name"], reverse=True) \
            if ordner.exists() else []
        return seite(request, "demo_mails.html", mails=liste)

    @r.get("/mails/{name}")
    def mail(name: str):
        p = cfg.mail.ordner / Path(name).name
        if not p.exists() or p.suffix != ".eml":
            raise HTTPException(404, "Mail nicht gefunden")
        inhalt = _mail_lesen(p)["inhalt"]
        return HTMLResponse(inhalt if "<html" in inhalt else f"<pre>{inhalt}</pre>")

    return r
