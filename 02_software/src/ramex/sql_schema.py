"""Erzeugt das MSSQL-Skript aller neuen RX_-Tabellen direkt aus den Tabellendefinitionen im Code.

    python -m ramex.sql_schema > sql/001_rx_tabellen.sql

So können Skript und Programm nicht auseinanderlaufen (ein Test prüft, dass die Datei aktuell ist).
Bestehende Tabellen (Messungen_*, Stamm_*, ZeitArchiv, Messwerte, …) werden nicht angefasst.
"""
from __future__ import annotations

from sqlalchemy.dialects import mssql
from sqlalchemy.schema import CreateIndex, CreateTable

KOPF = """-- RAMEX: neue Tabellen (Präfix RX_) für den MSSQL-Server.
-- AUTOMATISCH ERZEUGT mit: python -m ramex.sql_schema > sql/001_rx_tabellen.sql – nicht von Hand ändern.
-- Alternativ legt "ramex db-init" dasselbe an (überspringt vorhandene Tabellen).
-- Bestehende Tabellen werden nicht verändert. ZUERST auf der Testdatenbank ausführen.
"""

SEQUENZ = """-- Proben-ID-Sequenz. Startwert = höchste vorhandene PID + Reserve:
--   SELECT MAX(CAST(SUBSTRING(PROBEID, 2, 20) AS INT)) FROM Messungen_Material WHERE PROBEID LIKE 'P[0-9]%';
CREATE SEQUENCE dbo.RX_ProbeID_Seq AS INT START WITH 1100000 INCREMENT BY 1;
GO
"""

SICHT = """-- Sicht für Produktion / Dashboard / Power BI: was fehlt noch je Charge?
CREATE VIEW dbo.RX_V_OffenePruefungen AS
SELECT p.PROBEID, p.ANLAGE, p.TEILENUMMER, p.MATERIAL, p.CHARGE, p.AUFTRAG,
       a.PRUEFMETHODE, a.STATUS, a.ANGELEGT_AM,
       DATEDIFF(HOUR, a.ANGELEGT_AM, CURRENT_TIMESTAMP) AS OFFEN_SEIT_STUNDEN
FROM dbo.RX_Pruefauftrag a
JOIN dbo.RX_Probe p ON p.PROBEID = a.PROBEID
WHERE a.STATUS IN ('offen', 'wartet_auf_werte');
GO

-- Sicht: Rohrsätze im Einsatz mit Standzeit-Grenze
CREATE VIEW dbo.RX_V_RohreImEinsatz AS
SELECT s.ANLAGE, s.BEZEICHNUNG, t.MASSE, t.GROESSE, s.SANDSTRAHLUNGEN, s.METER_ZYKLUS, t.STANDZEIT_METER,
       CASE WHEN t.STANDZEIT_METER > 0 THEN 100.0 * s.METER_ZYKLUS / t.STANDZEIT_METER END AS STANDZEIT_PROZENT,
       s.AUFTRAG, s.MATERIAL, s.EINGEBAUT_AM
FROM dbo.RX_Rohrsatz s
JOIN dbo.RX_Rohrtyp t ON t.ID = s.TYP_ID
WHERE s.ZUSTAND = 'aktiv';
GO
"""


def skript() -> str:
    from . import ablieferung, belegung, betrieb, db, lager, planung, messwerterfassung, rohre, stammdaten  # noqa: F401  (registrieren ihre Tabellen)

    dialekt = mssql.dialect(deprecate_large_types=True)   # NVARCHAR(MAX) statt veraltetem NTEXT (ab SQL Server 2012)
    teile = [KOPF, SEQUENZ]
    for t in db.metadata.sorted_tables:
        if t.name == "RX_PidZaehler":          # nur für SQLite-Tests
            continue
        teile.append(str(CreateTable(t).compile(dialect=dialekt)).strip() + ";")
        for i in sorted(t.indexes, key=lambda i: i.name or ""):
            teile.append(str(CreateIndex(i).compile(dialect=dialekt)).strip() + ";")
        teile.append("GO\n")
    teile.append(SICHT)
    return "\n".join(teile)


if __name__ == "__main__":
    print(skript(), end="")
