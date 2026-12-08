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
        assert f"IF OBJECT_ID(N'dbo.{t}', N'U') IS NULL" in sql and f"CREATE TABLE [dbo].[{t}]" in sql
    assert "START WITH 1100000" not in sql and "@letzte_pid_altes_system" in sql   # schließt an alte PIDs an
