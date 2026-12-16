"""Erzeugt das MSSQL-Skript aller neuen RX_-Tabellen direkt aus den Tabellendefinitionen im Code.

    python -m ramex.sql_schema > sql/001_rx_tabellen.sql

So können Skript und Programm nicht auseinanderlaufen (ein Test prüft, dass die Datei aktuell ist).
Bestehende Tabellen (Messungen_*, Stamm_*, ZeitArchiv, Messwerte, …) werden nicht angefasst.
"""
from __future__ import annotations

from sqlalchemy.dialects import mssql
from sqlalchemy.schema import CreateIndex, CreateTable

KOPF = """-- RAMEX: alle neuen Tabellen (Präfix RX_), Proben-ID-Sequenz und Sichten für den MSSQL-Server.
-- AUTOMATISCH ERZEUGT mit: python -m ramex.sql_schema > sql/001_rx_tabellen.sql – nicht von Hand ändern.
--
-- So geht's im SQL Server Management Studio:
--   1. Oben in der Datenbank-Auswahl die Datenbank für die RX_-Tabellen wählen: entweder die
--      Materialdatenbank selbst oder eine eigene RAMEX-Datenbank (z. B. EKTB_RAM). ZUERST die Testumgebung.
--   2. Unten im Abschnitt "Proben-ID-Sequenz" die zwei Werte prüfen.
--   3. Ausführen (F5). Im Reiter "Meldungen" steht, was angelegt wurde.
--
-- Das Skript darf beliebig oft laufen: Vorhandenes wird übersprungen, bestehende Tabellen
-- (Messungen_*, Stamm_*, …) werden nicht verändert, es wird nichts gelöscht.
-- Alternativ legt "ramex db-init" dasselbe an.

-- Schutz: abbrechen, wenn eine Systemdatenbank gewählt ist (danach wird nichts mehr ausgeführt).
IF DB_NAME() IN ('master', 'model', 'msdb', 'tempdb')
BEGIN
    RAISERROR('Systemdatenbank gewählt. Oben die Datenbank für die RX_-Tabellen auswählen.', 16, 1);
    SET NOEXEC ON;
END
GO
PRINT 'Datenbank: ' + DB_NAME();
GO
"""

SEQUENZ = """-- Proben-ID-Sequenz: schließt direkt an die bisherigen PIDs an.
-- Erste neue PID = höchste PID in Messungen_Material bzw. im alten Tool + 1.
-- WICHTIG: Ab dann darf nur noch RAMEX PIDs vergeben (sonst entstehen doppelte Nummern).
DECLARE @letzte_pid_altes_system INT = 0;   -- z. B. 1013028 für P1013028 (letzte Nummer im Blatt "Data"), 0 = nur Datenbank
DECLARE @materialdatenbank SYSNAME = N'';    -- nur bei eigener RAMEX-Datenbank: Name der Materialdatenbank, z. B. N'EKTB_Materialdatenbank'
DECLARE @in_db INT, @sql NVARCHAR(400), @quelle NVARCHAR(300);
IF OBJECT_ID(N'dbo.Messungen_Material', N'U') IS NOT NULL
    SET @quelle = N'dbo.Messungen_Material';
ELSE IF @materialdatenbank <> N'' AND OBJECT_ID(QUOTENAME(@materialdatenbank) + N'.dbo.Messungen_Material', N'U') IS NOT NULL
    SET @quelle = QUOTENAME(@materialdatenbank) + N'.dbo.Messungen_Material';
IF EXISTS (SELECT 1 FROM sys.sequences WHERE name = 'RX_ProbeID_Seq' AND schema_id = SCHEMA_ID('dbo'))
    PRINT 'Sequenz RX_ProbeID_Seq existiert schon – unverändert.';
ELSE IF @quelle IS NULL
    RAISERROR('Sequenz NICHT angelegt: Messungen_Material nicht gefunden. Bei eigener RAMEX-Datenbank oben @materialdatenbank eintragen und erneut ausführen.', 16, 1);
ELSE
BEGIN
    SET @sql = N'SELECT @m = MAX(TRY_CAST(SUBSTRING(PROBEID, 2, 20) AS INT)) FROM ' + @quelle + N' WHERE PROBEID LIKE ''P[0-9]%''';
    EXEC sp_executesql @sql, N'@m INT OUTPUT', @m = @in_db OUTPUT;
    DECLARE @start INT = (SELECT MAX(v) FROM (VALUES (ISNULL(@in_db, 0)), (@letzte_pid_altes_system)) AS x(v)) + 1;
    SET @sql = N'CREATE SEQUENCE dbo.RX_ProbeID_Seq AS INT START WITH ' + CAST(@start AS NVARCHAR(12)) + N' INCREMENT BY 1';
    EXEC (@sql);
    PRINT 'Höchste PID in ' + @quelle + ': ' + ISNULL('P' + CAST(@in_db AS VARCHAR(12)), 'keine');
    PRINT 'Sequenz RX_ProbeID_Seq angelegt. Erste neue PID: P' + RIGHT('0000000' + CAST(@start AS VARCHAR(12)), 7);
END
GO
"""

SICHTEN = {
    "RX_V_OffenePruefungen": ("Produktion / Dashboard / Power BI: was fehlt noch je Charge?", """\
CREATE VIEW dbo.RX_V_OffenePruefungen AS
SELECT p.PROBEID, p.ANLAGE, p.TEILENUMMER, p.MATERIAL, p.CHARGE, p.AUFTRAG,
       a.PRUEFMETHODE, a.STATUS, a.ANGELEGT_AM,
       DATEDIFF(HOUR, a.ANGELEGT_AM, CURRENT_TIMESTAMP) AS OFFEN_SEIT_STUNDEN
FROM dbo.RX_Pruefauftrag a
JOIN dbo.RX_Probe p ON p.PROBEID = a.PROBEID
WHERE a.STATUS IN ('offen', 'wartet_auf_werte')"""),
    "RX_V_RohreImEinsatz": ("Rohrsätze im Einsatz mit Standzeit-Grenze", """\
CREATE VIEW dbo.RX_V_RohreImEinsatz AS
SELECT s.ANLAGE, s.BEZEICHNUNG, t.MASSE, t.GROESSE, s.SANDSTRAHLUNGEN, s.METER_ZYKLUS, t.STANDZEIT_METER,
       CASE WHEN t.STANDZEIT_METER > 0 THEN 100.0 * s.METER_ZYKLUS / t.STANDZEIT_METER END AS STANDZEIT_PROZENT,
       s.AUFTRAG, s.MATERIAL, s.EINGEBAUT_AM
FROM dbo.RX_Rohrsatz s
JOIN dbo.RX_Rohrtyp t ON t.ID = s.TYP_ID
WHERE s.ZUSTAND = 'aktiv'"""),
}

RECHTE = """-- Rechte für das Konto, unter dem RAMEX läuft (Benutzer bzw. später Dienstkonto).
-- Platzhalter ersetzen, Kommentarzeichen entfernen und diesen Block markieren und ausführen.
-- Gibt es das Konto in der Datenbank noch nicht:  CREATE USER [DOMÄNE\\konto] FOR LOGIN [DOMÄNE\\konto];
-- ALTER ROLE db_datareader ADD MEMBER [DOMÄNE\\konto];          -- lesen (Messungen_*, Stamm_*, RX_*)
-- ALTER ROLE db_datawriter ADD MEMBER [DOMÄNE\\konto];          -- schreiben (Messungen_* beim Transfer, RX_*)
-- GRANT UPDATE ON OBJECT::dbo.RX_ProbeID_Seq TO [DOMÄNE\\konto]; -- neue PIDs ziehen; nur nötig, wenn das Konto NICHT in db_datawriter ist

PRINT 'Fertig.';
GO
SET NOEXEC OFF;
GO
"""


def _mit_dbo(sql: str) -> str:
    """Tabellen immer im Schema dbo anlegen, unabhängig vom Standardschema des ausführenden Kontos."""
    for vor in ("CREATE TABLE ", "REFERENCES ", " ON "):
        sql = sql.replace(vor + "[RX_", vor + "[dbo].[RX_")
    return sql


def _einruecken(sql: str) -> str:
    return "\n".join("    " + z if z else z for z in sql.splitlines())


def skript() -> str:
    from . import ablieferung, belegung, betrieb, db, lager, planung, messwerterfassung, rohre, stammdaten  # noqa: F401  (registrieren ihre Tabellen)

    dialekt = mssql.dialect(deprecate_large_types=True)   # NVARCHAR(MAX) statt veraltetem NTEXT (ab SQL Server 2012)
    teile = [KOPF, SEQUENZ]
    for t in db.metadata.sorted_tables:                    # Reihenfolge so, dass Fremdschlüssel-Ziele zuerst kommen
        if t.name == "RX_PidZaehler":          # nur für SQLite-Tests
            continue
        befehle = [str(CreateTable(t).compile(dialect=dialekt)).strip() + ";"]
        befehle += [str(CreateIndex(i).compile(dialect=dialekt)).strip() + ";"
                    for i in sorted(t.indexes, key=lambda i: i.name or "")]
        teile.append(f"IF OBJECT_ID(N'dbo.{t.name}') IS NULL\nBEGIN\n"
                     + _einruecken(_mit_dbo("\n".join(befehle)))
                     + f"\n    PRINT 'angelegt:  {t.name}';\nEND\n"
                     + f"ELSE PRINT 'vorhanden: {t.name}';\nGO\n")
    # später ergänzte Spalten in bereits vorhandenen Tabellen (nur hinzufügen)
    nachruesten = [("RX_Anlage", n, t) for n, t in stammdaten.NEUE_SPALTEN] + \
        [("RX_Teil", n, t) for n, t in stammdaten.NEUE_SPALTEN_TEIL] + list(lager.NEUE_SPALTEN)
    zeilen = ["-- Neue Spalten in bestehenden Tabellen nachrüsten"]
    for tabelle, name, typ in nachruesten:
        zeilen.append(f"IF OBJECT_ID(N'dbo.{tabelle}') IS NOT NULL AND COL_LENGTH(N'dbo.{tabelle}', N'{name}') IS NULL\n"
                      f"BEGIN\n    ALTER TABLE [dbo].[{tabelle}] ADD [{name}] {typ} NULL;\n"
                      f"    PRINT 'Spalte ergänzt: {tabelle}.{name}';\nEND")
    teile.append("\n".join(zeilen) + "\nGO\n")
    for name, (zweck, sql) in SICHTEN.items():
        teile.append(f"-- Sicht: {zweck}\nIF OBJECT_ID(N'dbo.{name}', N'V') IS NULL\nBEGIN\n"
                     f"    EXEC (N'{sql.replace(chr(39), chr(39) * 2)}');\n"
                     f"    PRINT 'angelegt:  {name}';\nEND\nELSE PRINT 'vorhanden: {name}';\nGO\n")
    teile.append(RECHTE)
    return "\n".join(teile)


if __name__ == "__main__":
    print(skript(), end="")
