from ramex.config import Drucker
from ramex.labels import LabelDaten, zpl


def test_zpl_enthaelt_datamatrix_pid_und_anzahl():
    z = zpl(LabelDaten("P1013030", "Ringzug", "T-1", "C^7", anlage="EX1"), Drucker(), anzahl=2)
    assert z.startswith("^XA") and z.rstrip().endswith("^XZ")
    assert "^BQN,2," in z and "^FDMA,P1013030^FS" in z and "^FDP1013030^FS" in z and "^PQ2" in z
    assert "C\\5E7" in z            # ^ im Text darf das ZPL nicht zerstören


def test_vorschau_hat_gleiches_layout_wie_druck():
    from ramex.labels import layout, svg
    d = LabelDaten("P1013030", "Ringzug", "T-1", "C7", anlage="EX1")
    s = svg(d, Drucker())
    assert s.startswith("<svg") and ">P1013030</text>" in s and ">Ringzug</text>" in s and "<path" in s
    lay = layout(d, Drucker())
    assert (lay.breite, lay.hoehe) == (400, 240) and f"viewBox=\"0 0 400 240\"" in s


def test_sql_skript_ist_aktuell():
    """sql/001_rx_tabellen.sql muss aus dem Code erzeugt sein (python -m ramex.sql_schema)."""
    from pathlib import Path
    from ramex.sql_schema import skript
    datei = Path(__file__).resolve().parents[1] / "sql" / "001_rx_tabellen.sql"
    assert datei.read_text(encoding="utf-8") == skript(), "SQL-Skript neu erzeugen: python -m ramex.sql_schema"
    assert "NTEXT" not in skript()                    # veraltet; NVARCHAR(MAX) verwenden
    sql = skript()
    from ramex import db
    tabellen = [t.name for t in db.metadata.sorted_tables if t.name != "RX_PidZaehler"]
    for t in tabellen:                                # mehrfach ausführbar: jede Tabelle nur, wenn sie fehlt
        assert f"IF OBJECT_ID(N'dbo.{t}') IS NULL" in sql and f"CREATE TABLE [dbo].[{t}]" in sql
    assert "START WITH 1100000" not in sql and "@letzte_pid_altes_system" in sql   # schließt an alte PIDs an


def test_qr_fuellt_testxpert_maske_mit_tabs():
    import datetime as dt
    from ramex.labels import SCAN_VORLAGEN, layout, scan_inhalt, svg
    d = LabelDaten("P1013030", "Flachzug", "70054108", "0000983942", "RU71201", anlage="EX1",
                   datum=dt.date(2026, 12, 10), auftrag="9013464", verfahren="RAM-Ex")
    d.inhalt = scan_inhalt(d, SCAN_VORLAGEN["Flachzug"], tabs=2)
    assert d.inhalt.split("\t\t") == ["70054108", "9013464", "RU71201", "0000983942", "Flachzug", "Flachzug gestanzt",
                                       "RAM-Ex", "", "10.12.2026"]         # Prüfer leer, Bemerkung nicht angesprungen
    assert scan_inhalt(d, ["{pid}", "", ""]) == "P1013030"                # kein Tab ins Leere am Ende
    z = zpl(d, Drucker())
    assert "^FDMA,70054108\\09\\099013464\\09\\09RU71201" in z          # Tab als Hex im ZPL
    lay = layout(d, Drucker())
    assert lay.groesse > 21 and lay.qr_y + lay.groesse * lay.modul <= lay.hoehe   # größerer Code passt aufs Label
    assert "<path" in svg(d, Drucker())
    # zwei Tabs je Feld (falls die Häkchen mit angesprungen werden), Enter am Ende, ohne Vorlage nur PID
    assert scan_inhalt(d, ["{pid}", "{charge}"], tabs=2, ende="enter") == "P1013030\t\t0000983942\r"
    assert scan_inhalt(d, None) == "P1013030"


def test_scan_vorlagen_aus_toml(tmp_path):
    import pytest
    from ramex.config import lade_konfig as lade
    t = tmp_path / "ramex.toml"
    t.write_text('[datenbank]\nurl = "sqlite://"\n[scan]\ntabs = 2\n[scan.vorlagen]\nRingzug = ["{pid}", "{charge}"]\n',
                 encoding="utf-8")
    k = lade(t)
    assert k.scan_tabs == 2 and k.scan_vorlagen["Ringzug"] == ["{pid}", "{charge}"] and "Flachzug" in k.scan_vorlagen
    t.write_text('[datenbank]\nurl = "sqlite://"\n[scan.vorlagen]\nRingzug = ["{probe}"]\n', encoding="utf-8")
    with pytest.raises(ValueError, match="unbekannter Platzhalter"):
        lade(t)


def test_scanner_testseite(cfg, repo, stamm):
    from fastapi.testclient import TestClient
    from ramex.web import create_app
    r = TestClient(create_app(cfg, repo, stamm)).get("/scanner-test")
    assert r.status_code == 200 and "Tab-Reihenfolge" in r.text and r.text.count("<svg") >= 2
    assert "{datum}" in r.text
