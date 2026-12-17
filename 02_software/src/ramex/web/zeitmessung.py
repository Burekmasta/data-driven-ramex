"""Wie lange braucht eine Seite und wie viel davon die Datenbank? – für die Fehlersuche am Firmen-PC.

Jede Antwort bekommt einen Server-Timing-Kopf (sichtbar im Browser unter F12 → Netzwerk → Zeitablauf);
langsame Seiten (ab LANGSAM_MS) stehen mit Anzahl und Dauer der Datenbankabfragen im Log.
"""
from __future__ import annotations

import contextvars
import logging
import time
from typing import Any

import sqlalchemy as sa
from sqlalchemy.engine import Engine

log = logging.getLogger("ramex.zeit")
LANGSAM_MS = 500

_messung: contextvars.ContextVar[list[float] | None] = contextvars.ContextVar("ramex_messung", default=None)
_eingerichtet = False


def _vor(conn: Any, cursor: Any, statement: Any, params: Any, context: Any, many: Any) -> None:
    if _messung.get() is not None:
        conn.info.setdefault("ramex_t0", []).append(time.perf_counter())


def _nach(conn: Any, cursor: Any, statement: Any, params: Any, context: Any, many: Any) -> None:
    m = _messung.get()
    t0s = conn.info.get("ramex_t0")
    if m is not None and t0s:
        m[0] += 1
        m[1] += time.perf_counter() - t0s.pop()


def einrichten(app: Any) -> None:
    global _eingerichtet
    if not _eingerichtet:     # für alle Datenbanken (Materialdatenbank, Leistungskennwerte, RX_, PM-QUALITY …)
        sa.event.listen(Engine, "before_cursor_execute", _vor)
        sa.event.listen(Engine, "after_cursor_execute", _nach)
        _eingerichtet = True

    @app.middleware("http")
    async def zeit(request: Any, call_next: Any) -> Any:
        if request.url.path.startswith("/static/"):
            return await call_next(request)
        m = [0, 0.0]
        tok = _messung.set(m)
        t0 = time.perf_counter()
        try:
            antwort = await call_next(request)
        finally:
            _messung.reset(tok)
        ms = (time.perf_counter() - t0) * 1000
        antwort.headers["Server-Timing"] = f"db;desc=\"{m[0]} Abfragen\";dur={m[1] * 1000:.0f}, gesamt;dur={ms:.0f}"
        if ms >= LANGSAM_MS and not request.url.path.endswith("/live"):
            log.warning("Langsam: %s %s – %.0f ms, davon %d Datenbankabfragen %.0f ms", request.method,
                        request.url.path + ("?" + request.url.query if request.url.query else ""), ms, m[0],
                        m[1] * 1000)
        return antwort
