from ramex.config import Drucker
from ramex.labels import LabelDaten, zpl


def test_zpl_enthaelt_datamatrix_pid_und_anzahl():
    z = zpl(LabelDaten("P1013030", "Ringzug", "T-1", "C^7", anlage="EX1"), Drucker(), anzahl=2)
    assert z.startswith("^XA") and z.rstrip().endswith("^XZ")
    assert "^BXN" in z and "^FDP1013030^FS" in z and "^PQ2" in z
    assert "C\\5E7" in z            # ^ im Text darf das ZPL nicht zerstören


def test_sql_skript_ist_aktuell():
    """sql/001_rx_tabellen.sql muss aus dem Code erzeugt sein (python -m ramex.sql_schema)."""
    from pathlib import Path
    from ramex.sql_schema import skript
    datei = Path(__file__).resolve().parents[1] / "sql" / "001_rx_tabellen.sql"
    assert datei.read_text(encoding="utf-8") == skript(), "SQL-Skript neu erzeugen: python -m ramex.sql_schema"
