"""MCP-Schnittstelle: Werkzeuge, zweistufiges Ändern, HTTP wie LibreChat, API-Schlüssel."""
import asyncio
import json

import pytest
from fastapi.testclient import TestClient

from ramex.belegung import BelegungRepo
from ramex.planung import PlanungRepo
from ramex.web import create_app

pytest.importorskip("mcp")


def ergebnis(res):
    """CallToolResult -> dict (strukturiert oder aus dem Text)."""
    if getattr(res, "structuredContent", None):
        s = res.structuredContent
        return s.get("result", s) if isinstance(s, dict) and set(s) == {"result"} else s
    return json.loads(res.content[0].text)


def rufe(app, name, **args):
    return ergebnis(asyncio.run(app.state.mcp.call_tool(name, args)))


@pytest.fixture
def app(cfg, repo, stamm):
    for r in (BelegungRepo(repo.rx_engine), PlanungRepo(repo.rx_engine)):
        r.init_tabellen()
    stamm.speichere_anlage("EX1", name="Extruder 1", bereich_id=stamm.anlage("EX1").bereich_id,
                           pruefungen=["Flachzug"], pos_x=10, pos_y=10)
    cfg.mcp_schreiben = True
    return create_app(cfg, repo, stamm)


def test_werkzeuge_vorhanden(app):
    namen = {t.name for t in asyncio.run(app.state.mcp.list_tools())}
    assert {"hallenstatus", "extruder", "jetzt_zu_tun", "planung", "rohrwechsel", "folge_fa_setzen",
            "belegung_setzen", "stillstandsgrund_setzen", "einlagern", "ablieferung_erfassen"} <= namen


def test_lesen(app):
    h = rufe(app, "hallenstatus")
    assert h["extruder"][0]["extruder"] == "EX1"
    assert rufe(app, "extruder", extruder="Extruder 1")["extruder"] == "EX1"     # "Extruder 1" -> EX1
    assert "aufgaben" in rufe(app, "jetzt_zu_tun") and "auftraege" in rufe(app, "planung")


def test_aendern_nur_mit_bestaetigung(app, repo):
    v = rufe(app, "belegung_setzen", extruder="ex1", status="werkzeugwechsel", fa="8964366")
    assert v["gespeichert"] is False and "Werkzeugwechsel" in v["vorschau"] and v["bestaetigung"]
    bel = BelegungRepo(repo.rx_engine)
    assert bel.fuer("EX1").status == ""                                            # noch nichts gespeichert
    falsch = rufe(app, "belegung_setzen", extruder="ex1", status="Störung", fa="8964366", bestaetigung=v["bestaetigung"])
    assert falsch["gespeichert"] is False and "ungültig" in falsch["fehler"]       # Werte geändert -> Code passt nicht
    v = rufe(app, "belegung_setzen", extruder="ex1", status="Werkzeugwechsel", fa="8964366")
    ok = rufe(app, "belegung_setzen", extruder="ex1", status="Werkzeugwechsel", fa="8964366", bestaetigung=v["bestaetigung"])
    assert ok["gespeichert"] is True and bel.fuer("EX1").status == "Werkzeugwechsel"
    assert bel.verlauf("EX1")[0]["QUELLE"] == "chat" and bel.verlauf("EX1")[0]["BENUTZER"].endswith("(Chat)")
    nochmal = rufe(app, "belegung_setzen", extruder="ex1", status="Werkzeugwechsel", fa="8964366", bestaetigung=v["bestaetigung"])
    assert nochmal["gespeichert"] is False                                         # Code nur einmal gültig


def test_folge_fa_und_planung(app, repo):
    v = rufe(app, "auftrag_planen", fa="9014720", teilenummer="T-FRR", extruder="EX1", termin="20.12.2026", menge="500")
    rufe(app, "auftrag_planen", fa="9014720", teilenummer="T-FRR", extruder="EX1", termin="20.12.2026", menge="500",
         bestaetigung=v["bestaetigung"])
    assert PlanungRepo(repo.rx_engine).auftrag("9014720").anlage == "EX1"
    v = rufe(app, "folge_fa_setzen", fa="9014720")                                  # Extruder aus der Planung
    assert "EX1" in v["vorschau"]
    rufe(app, "folge_fa_setzen", fa="9014720", bestaetigung=v["bestaetigung"])
    assert BelegungRepo(repo.rx_engine).fuer("EX1").folge_fa == "9014720"
    assert any("als Folge eingeplant" in h for a in rufe(app, "planung")["auftraege"] for h in a["hinweise"])


def test_fachliche_fehler_kommen_zurueck(app):
    from mcp.server.mcpserver.exceptions import ToolError      # wird im Protokoll zu einer lesbaren Fehlermeldung
    with pytest.raises(ToolError, match="Unbekannter Status"):
        rufe(app, "belegung_setzen", extruder="EX1", status="Kaffeepause")
    with pytest.raises(ToolError, match="unbekannt"):
        rufe(app, "extruder", extruder="EX99")


def test_schreiben_aus(cfg, repo, stamm):
    for r in (BelegungRepo(repo.rx_engine), PlanungRepo(repo.rx_engine)):
        r.init_tabellen()
    cfg.mcp_schreiben = False
    app = create_app(cfg, repo, stamm)
    v = rufe(app, "belegung_setzen", extruder="EX1", status="Läuft")
    assert v["gespeichert"] is False and "ausgeschaltet" in v["fehler"]


def test_http_wie_librechat(cfg, repo, stamm):
    cfg.mcp_schluessel = "geheim-mcp"
    app = create_app(cfg, repo, stamm)
    kopf = {"Accept": "application/json, text/event-stream", "Content-Type": "application/json"}
    init = {"jsonrpc": "2.0", "id": 1, "method": "initialize",
            "params": {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "test", "version": "1"}}}
    with TestClient(app) as c:
        assert c.post("/mcp/", json=init, headers=kopf).status_code == 401
        r = c.post("/mcp/", json=init, headers={**kopf, "X-Api-Key": "geheim-mcp"})
        assert r.status_code == 200 and "RAMEX" in r.text
        r = c.post("/mcp/", json={"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}},
                   headers={**kopf, "Authorization": "Bearer geheim-mcp", "Mcp-Protocol-Version": "2025-06-18"})
        assert r.status_code == 200 and "hallenstatus" in r.text


def test_rohrwechsel(cfg, repo, stamm):
    from ramex.rohre import RohrRepo
    rr = RohrRepo(repo.rx_engine)
    rr.init_tabellen()
    alt, neu = rr.anlegen(masse="10x28x1160", groesse="10x", anzahl=2)
    rr.aktion(alt, "strahlen_einbauen", anlage="EX1", auftrag="4711")
    cfg.mcp_schreiben = True
    app = create_app(cfg, repo, stamm, rohre=rr)
    name_neu = rr.satz(neu)["BEZEICHNUNG"]
    v = rufe(app, "rohrwechsel", extruder="EX1", neuer_satz=str(neu), meter_alter_satz="1850", sandstrahlen=True)
    assert "ausbauen (1850 m)" in v["vorschau"] and name_neu in v["vorschau"]
    ok = rufe(app, "rohrwechsel", extruder="EX1", neuer_satz=str(neu), meter_alter_satz="1850", sandstrahlen=True,
              bestaetigung=v["bestaetigung"])
    assert ok["gespeichert"] is True
    assert rr.eingebaut_in("EX1")["ID"] == neu and rr.satz(alt)["METER_GESAMT"] == 1850
    assert any(e["QUELLE"] == "chat" for e in rr.ereignisse(neu))
