-- RAMEX: Proben-Tabelle in der Materialdatenbank statt in der RAMEX-Datenbank.
--
-- Vorher:  EKTB_RAM.dbo.RX_Probe (Tabelle)
-- Nachher: EKTB_Materialdatenbank.dbo.ProbenID (Tabelle, eine Zeile je PID)
--          EKTB_RAM.dbo.RX_Probe = Synonym darauf -> RAMEX liest und schreibt direkt in ProbenID.
--
-- Ausführen in SSMS mit F5 (die Datenbank oben in der Auswahl ist egal, das Skript wechselt selbst).
-- Heißen die Datenbanken oder die Tabelle anders: unten alle Stellen mit EKTB_Materialdatenbank,
-- EKTB_RAM und ProbenID anpassen.
-- Das Skript darf mehrfach laufen. Es bricht ab, ohne etwas zu ändern, wenn EKTB_RAM.dbo.RX_Probe
-- schon Daten enthält oder in ProbenID Spalten fehlen.

------------------------------------------------------------------------------------------------
-- 1. Tabelle ProbenID in der Materialdatenbank prüfen und ergänzen
------------------------------------------------------------------------------------------------
USE [EKTB_Materialdatenbank];
GO
IF OBJECT_ID(N'dbo.ProbenID', N'U') IS NULL
BEGIN
    RAISERROR('Tabelle dbo.ProbenID gibt es in dieser Datenbank nicht.', 16, 1);
    SET NOEXEC ON;
END
GO
DECLARE @fehlend NVARCHAR(400) = N'';
SELECT @fehlend = @fehlend + s.spalte + N' '
FROM (VALUES ('PROBEID'), ('ERSTELLT_AM'), ('ERSTELLT_VON'), ('QUELLE'), ('ANLAGE'), ('TEILENUMMER'),
             ('MATERIAL'), ('VERFAHREN'), ('CHARGE'), ('AUFTRAG'), ('BEARBEITUNGSSTATUS')) AS s(spalte)
WHERE COL_LENGTH(N'dbo.ProbenID', s.spalte) IS NULL;
IF @fehlend <> N''
BEGIN
    RAISERROR('In dbo.ProbenID fehlen Spalten: %s', 16, 1, @fehlend);
    SET NOEXEC ON;
END
GO
-- Jede PID genau einmal: Primärschlüssel (fehlt oft, wenn eine Tabelle kopiert wurde)
IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE parent_object_id = OBJECT_ID(N'dbo.ProbenID') AND type = 'PK')
BEGIN
    IF EXISTS (SELECT PROBEID FROM dbo.ProbenID GROUP BY PROBEID HAVING COUNT(*) > 1 OR PROBEID IS NULL)
    BEGIN
        RAISERROR('dbo.ProbenID enthält doppelte oder leere PROBEID – erst bereinigen.', 16, 1);
        SET NOEXEC ON;
    END
    ELSE
    BEGIN
        ALTER TABLE dbo.ProbenID ALTER COLUMN PROBEID VARCHAR(20) NOT NULL;
        PRINT 'PROBEID auf NOT NULL gesetzt.';
    END
END
GO
IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE parent_object_id = OBJECT_ID(N'dbo.ProbenID') AND type = 'PK')
BEGIN
    ALTER TABLE dbo.ProbenID ADD CONSTRAINT PK_ProbenID PRIMARY KEY (PROBEID);
    PRINT 'Primärschlüssel PK_ProbenID angelegt.';
END
ELSE PRINT 'Primärschlüssel vorhanden.';
GO
-- Anlagezeitpunkt setzt die Datenbank selbst (RAMEX schickt ihn nicht mit)
IF NOT EXISTS (SELECT 1 FROM sys.default_constraints
               WHERE parent_object_id = OBJECT_ID(N'dbo.ProbenID')
                 AND parent_column_id = COLUMNPROPERTY(OBJECT_ID(N'dbo.ProbenID'), 'ERSTELLT_AM', 'ColumnId'))
BEGIN
    ALTER TABLE dbo.ProbenID ADD CONSTRAINT DF_ProbenID_ERSTELLT_AM DEFAULT CURRENT_TIMESTAMP FOR ERSTELLT_AM;
    PRINT 'Standardwert für ERSTELLT_AM angelegt.';
END
ELSE PRINT 'Standardwert für ERSTELLT_AM vorhanden.';
GO

------------------------------------------------------------------------------------------------
-- 2. In EKTB_RAM: leere Tabelle RX_Probe durch ein Synonym auf ProbenID ersetzen
------------------------------------------------------------------------------------------------
USE [EKTB_RAM];
GO
IF OBJECT_ID(N'dbo.RX_Probe', N'U') IS NOT NULL
BEGIN
    DECLARE @n INT;
    EXEC sp_executesql N'SELECT @n = COUNT(*) FROM dbo.RX_Probe', N'@n INT OUTPUT', @n = @n OUTPUT;
    IF @n > 0
    BEGIN
        RAISERROR('EKTB_RAM.dbo.RX_Probe enthält schon Proben – nicht gelöscht. Erst nach ProbenID übernehmen.', 16, 1);
        SET NOEXEC ON;
    END
END
GO
IF OBJECT_ID(N'dbo.RX_Probe', N'U') IS NOT NULL
BEGIN
    -- Fremdschlüssel von RX_Pruefauftrag auf RX_Probe entfernen (über zwei Datenbanken nicht möglich)
    DECLARE @sql NVARCHAR(MAX) = N'';
    SELECT @sql = @sql + N'ALTER TABLE ' + QUOTENAME(OBJECT_SCHEMA_NAME(parent_object_id)) + N'.'
                + QUOTENAME(OBJECT_NAME(parent_object_id)) + N' DROP CONSTRAINT ' + QUOTENAME(name) + N'; '
    FROM sys.foreign_keys WHERE referenced_object_id = OBJECT_ID(N'dbo.RX_Probe');
    EXEC (@sql);
    DROP TABLE dbo.RX_Probe;
    PRINT 'Leere Tabelle EKTB_RAM.dbo.RX_Probe gelöscht.';
END
GO
IF OBJECT_ID(N'dbo.RX_Probe') IS NULL
BEGIN
    CREATE SYNONYM dbo.RX_Probe FOR [EKTB_Materialdatenbank].[dbo].[ProbenID];
    PRINT 'Synonym EKTB_RAM.dbo.RX_Probe -> EKTB_Materialdatenbank.dbo.ProbenID angelegt.';
END
ELSE
BEGIN
    DECLARE @ziel NVARCHAR(1035) = (SELECT base_object_name FROM sys.synonyms WHERE name = 'RX_Probe');
    PRINT 'EKTB_RAM.dbo.RX_Probe ist schon ein Synonym: ' + ISNULL(@ziel, '? (kein Synonym, sondern ein anderes Objekt)');
END
GO
IF OBJECT_ID(N'dbo.RX_V_OffenePruefungen', N'V') IS NOT NULL
    EXEC sp_refreshview N'dbo.RX_V_OffenePruefungen';
GO
-- Kontrolle: muss ohne Fehler eine Zahl liefern
SELECT COUNT(*) AS proben_ueber_synonym FROM dbo.RX_Probe;
GO
PRINT 'Fertig.';
GO
SET NOEXEC OFF;
GO
