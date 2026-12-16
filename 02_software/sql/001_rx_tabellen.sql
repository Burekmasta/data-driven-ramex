-- RAMEX: alle neuen Tabellen (Präfix RX_), Proben-ID-Sequenz und Sichten für den MSSQL-Server.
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

-- Proben-ID-Sequenz: schließt direkt an die bisherigen PIDs an.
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

IF OBJECT_ID(N'dbo.RX_Ablieferung') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Ablieferung] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[DATUM] DATETIME NULL, 
    	[NAME] NVARCHAR(100) NULL, 
    	[TEILLIEFERUNG] BIT NOT NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[FA] NVARCHAR(30) NULL, 
    	[MENGE] FLOAT NULL, 
    	[AUSSCHUSS] FLOAT NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[ROHSTOFF] NVARCHAR(60) NULL, 
    	[SOLL] FLOAT NULL, 
    	[ROHSTOFF_SOLL_KG] FLOAT NULL, 
    	[ROHSTOFF_IST_KG] FLOAT NULL, 
    	[GEWOGEN_KG] FLOAT NULL, 
    	[BEMERKUNG] NVARCHAR(500) NULL, 
    	[QUELLE] VARCHAR(20) NOT NULL, 
    	[ERFASST_AM] DATETIME NOT NULL, 
    	[ERFASST_VON] NVARCHAR(100) NULL, 
    	PRIMARY KEY ([ID])
    );
    CREATE INDEX [ix_RX_Ablieferung_DATUM] ON [dbo].[RX_Ablieferung] ([DATUM]);
    CREATE INDEX [ix_RX_Ablieferung_FA] ON [dbo].[RX_Ablieferung] ([FA]);
    PRINT 'angelegt:  RX_Ablieferung';
END
ELSE PRINT 'vorhanden: RX_Ablieferung';
GO

IF OBJECT_ID(N'dbo.RX_Abteilung') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Abteilung] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[NAME] NVARCHAR(100) NOT NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	UNIQUE ([NAME])
    );
    PRINT 'angelegt:  RX_Abteilung';
END
ELSE PRINT 'vorhanden: RX_Abteilung';
GO

IF OBJECT_ID(N'dbo.RX_Auftrag') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Auftrag] (
    	[FA] NVARCHAR(30) NOT NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[ARBEITSPLATZ] NVARCHAR(20) NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[TERMIN] DATETIME NULL, 
    	[PRIO] INTEGER NOT NULL, 
    	[MENGE] FLOAT NULL, 
    	[WERKZEUG] NVARCHAR(60) NULL, 
    	[ZUSTAENDIG] NVARCHAR(100) NULL, 
    	[ANMERKUNG] NVARCHAR(500) NULL, 
    	[GERUESTET] BIT NOT NULL, 
    	[DRUCK_OFFEN] BIT NOT NULL, 
    	[AP_ANPASSEN] BIT NOT NULL, 
    	[MANUELL] BIT NOT NULL, 
    	[ERLEDIGT_AM] DATETIME NULL, 
    	[ANGELEGT_AM] DATETIME NOT NULL, 
    	[GEAENDERT_AM] DATETIME NULL, 
    	[GEAENDERT_VON] NVARCHAR(100) NULL, 
    	PRIMARY KEY ([FA])
    );
    PRINT 'angelegt:  RX_Auftrag';
END
ELSE PRINT 'vorhanden: RX_Auftrag';
GO

IF OBJECT_ID(N'dbo.RX_Belegung') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Belegung] (
    	[ANLAGE] VARCHAR(30) NOT NULL, 
    	[STATUS] NVARCHAR(40) NULL, 
    	[FA] NVARCHAR(30) NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[ROHSTOFF] NVARCHAR(60) NULL, 
    	[ROHRE] NVARCHAR(40) NULL, 
    	[WERKZEUGMASSE] NVARCHAR(60) NULL, 
    	[ROHR_INFO] NVARCHAR(200) NULL, 
    	[INFO] NVARCHAR(500) NULL, 
    	[FOLGE_FA] NVARCHAR(30) NULL, 
    	[FOLGE_FA_MANUELL] NVARCHAR(100) NULL, 
    	[PRIO] INTEGER NULL, 
    	[STUNDENLEISTUNG] FLOAT NULL, 
    	[GEAENDERT_AM] DATETIME NULL, 
    	[GEAENDERT_VON] NVARCHAR(100) NULL, 
    	PRIMARY KEY ([ANLAGE])
    );
    PRINT 'angelegt:  RX_Belegung';
END
ELSE PRINT 'vorhanden: RX_Belegung';
GO

IF OBJECT_ID(N'dbo.RX_BelegungVerlauf') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_BelegungVerlauf] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[ANLAGE] VARCHAR(30) NOT NULL, 
    	[ZEIT] DATETIME NOT NULL, 
    	[STATUS] NVARCHAR(40) NULL, 
    	[FA] NVARCHAR(30) NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[ROHSTOFF] NVARCHAR(60) NULL, 
    	[ROHRE] NVARCHAR(40) NULL, 
    	[WERKZEUGMASSE] NVARCHAR(60) NULL, 
    	[ROHR_INFO] NVARCHAR(200) NULL, 
    	[INFO] NVARCHAR(500) NULL, 
    	[FOLGE_FA] NVARCHAR(30) NULL, 
    	[FOLGE_FA_MANUELL] NVARCHAR(100) NULL, 
    	[PRIO] INTEGER NULL, 
    	[STUNDENLEISTUNG] FLOAT NULL, 
    	[BENUTZER] NVARCHAR(100) NULL, 
    	[QUELLE] VARCHAR(20) NOT NULL, 
    	PRIMARY KEY ([ID])
    );
    CREATE INDEX [ix_RX_BelegungVerlauf_ANLAGE] ON [dbo].[RX_BelegungVerlauf] ([ANLAGE]);
    PRINT 'angelegt:  RX_BelegungVerlauf';
END
ELSE PRINT 'vorhanden: RX_BelegungVerlauf';
GO

IF OBJECT_ID(N'dbo.RX_Drucker') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Drucker] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[NAME] NVARCHAR(100) NOT NULL, 
    	[ART] VARCHAR(20) NOT NULL, 
    	[HOST] NVARCHAR(100) NULL, 
    	[PORT] INTEGER NOT NULL, 
    	[ORDNER] NVARCHAR(260) NULL, 
    	[BREITE_MM] FLOAT NOT NULL, 
    	[HOEHE_MM] FLOAT NOT NULL, 
    	[DPI] INTEGER NOT NULL, 
    	[STANDORT] NVARCHAR(200) NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	UNIQUE ([NAME])
    );
    PRINT 'angelegt:  RX_Drucker';
END
ELSE PRINT 'vorhanden: RX_Drucker';
GO

IF OBJECT_ID(N'dbo.RX_Labeldruck') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Labeldruck] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[ZEITPUNKT] DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP, 
    	[PROBEID] VARCHAR(20) NOT NULL, 
    	[PRUEFMETHODE] NVARCHAR(40) NULL, 
    	[ANZAHL] INTEGER NOT NULL, 
    	[DRUCKER] NVARCHAR(50) NULL, 
    	[BENUTZER] NVARCHAR(100) NULL, 
    	PRIMARY KEY ([ID])
    );
    PRINT 'angelegt:  RX_Labeldruck';
END
ELSE PRINT 'vorhanden: RX_Labeldruck';
GO

IF OBJECT_ID(N'dbo.RX_Lager') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Lager] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[NAME] NVARCHAR(100) NOT NULL, 
    	[BEREICH_ID] INTEGER NULL, 
    	[REIHEN] INTEGER NOT NULL, 
    	[FAECHER] INTEGER NOT NULL, 
    	[VERSATZ] BIT NOT NULL, 
    	[STANGENLAENGE_M] FLOAT NOT NULL, 
    	[AKTIV] BIT NOT NULL, 
    	[SPALTEN_NAMEN] NVARCHAR(200) NULL, 
    	PRIMARY KEY ([ID]), 
    	UNIQUE ([NAME])
    );
    PRINT 'angelegt:  RX_Lager';
END
ELSE PRINT 'vorhanden: RX_Lager';
GO

IF OBJECT_ID(N'dbo.RX_Lagerartikel') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Lagerartikel] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[NAME] NVARCHAR(60) NOT NULL, 
    	[BESTAND] INTEGER NOT NULL, 
    	[MINDESTBESTAND] INTEGER NOT NULL, 
    	[EINHEIT] NVARCHAR(20) NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	UNIQUE ([NAME])
    );
    PRINT 'angelegt:  RX_Lagerartikel';
END
ELSE PRINT 'vorhanden: RX_Lagerartikel';
GO

IF OBJECT_ID(N'dbo.RX_Messauftrag') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Messauftrag] (
    	[ANLAGE] VARCHAR(30) NOT NULL, 
    	[AUFTRAG] NVARCHAR(30) NOT NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[CHARGE] NVARCHAR(50) NULL, 
    	[TEILEDATEN] NVARCHAR(max) NULL, 
    	[UEBERTRAGUNGEN] INTEGER NOT NULL, 
    	[CPK] NVARCHAR(max) NULL, 
    	[GEAENDERT_AM] DATETIME NULL, 
    	PRIMARY KEY ([ANLAGE])
    );
    PRINT 'angelegt:  RX_Messauftrag';
END
ELSE PRINT 'vorhanden: RX_Messauftrag';
GO

IF OBJECT_ID(N'dbo.RX_Probe') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Probe] (
    	[PROBEID] VARCHAR(20) NOT NULL, 
    	[ERSTELLT_AM] DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP, 
    	[ERSTELLT_VON] NVARCHAR(100) NULL, 
    	[QUELLE] VARCHAR(20) NOT NULL, 
    	[ANLAGE] NVARCHAR(50) NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[MATERIAL] NVARCHAR(100) NULL, 
    	[VERFAHREN] NVARCHAR(50) NULL, 
    	[CHARGE] NVARCHAR(50) NULL, 
    	[AUFTRAG] NVARCHAR(50) NULL, 
    	[BEARBEITUNGSSTATUS] NVARCHAR(30) NOT NULL, 
    	PRIMARY KEY ([PROBEID])
    );
    PRINT 'angelegt:  RX_Probe';
END
ELSE PRINT 'vorhanden: RX_Probe';
GO

IF OBJECT_ID(N'dbo.RX_Rohrtyp') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Rohrtyp] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[MASSE] NVARCHAR(40) NOT NULL, 
    	[GROESSE] NVARCHAR(10) NOT NULL, 
    	[WERKZEUGART] NVARCHAR(10) NOT NULL, 
    	[KARDEX_TABLAR] NVARCHAR(20) NULL, 
    	[STANDZEIT_METER] FLOAT NULL, 
    	[MAX_STRAHLUNGEN] INTEGER NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	CONSTRAINT [UQ_RX_Rohrtyp] UNIQUE ([MASSE], [GROESSE], [WERKZEUGART])
    );
    PRINT 'angelegt:  RX_Rohrtyp';
END
ELSE PRINT 'vorhanden: RX_Rohrtyp';
GO

IF OBJECT_ID(N'dbo.RX_StillstandGrund') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_StillstandGrund] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[ANLAGE] VARCHAR(30) NOT NULL, 
    	[ZEIT] DATETIME NOT NULL, 
    	[GRUND] NVARCHAR(60) NOT NULL, 
    	[BEMERKUNG] NVARCHAR(500) NULL, 
    	[BENUTZER] NVARCHAR(100) NULL, 
    	[ERFASST_AM] DATETIME NOT NULL, 
    	PRIMARY KEY ([ID])
    );
    CREATE INDEX [ix_RX_StillstandGrund_ANLAGE] ON [dbo].[RX_StillstandGrund] ([ANLAGE]);
    PRINT 'angelegt:  RX_StillstandGrund';
END
ELSE PRINT 'vorhanden: RX_StillstandGrund';
GO

IF OBJECT_ID(N'dbo.RX_Transfer') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Transfer] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[ZEITPUNKT] DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP, 
    	[DATEINAME] NVARCHAR(260) NOT NULL, 
    	[DATEI_HASH] VARCHAR(64) NOT NULL, 
    	[PROBEID] VARCHAR(20) NULL, 
    	[PRUEFMETHODE] NVARCHAR(40) NULL, 
    	[MASCHINE] NVARCHAR(20) NULL, 
    	[ERGEBNIS] VARCHAR(30) NOT NULL, 
    	[MELDUNG] NVARCHAR(4000) NULL, 
    	PRIMARY KEY ([ID])
    );
    CREATE INDEX [ix_RX_Transfer_DATEI_HASH] ON [dbo].[RX_Transfer] ([DATEI_HASH]);
    PRINT 'angelegt:  RX_Transfer';
END
ELSE PRINT 'vorhanden: RX_Transfer';
GO

IF OBJECT_ID(N'dbo.RX_Bereich') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Bereich] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[ABTEILUNG_ID] INTEGER NOT NULL, 
    	[NAME] NVARCHAR(100) NOT NULL, 
    	[DRUCKER_ID] INTEGER NULL, 
    	[LK_ABTEILUNG] NVARCHAR(100) NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	CONSTRAINT [UQ_RX_Bereich] UNIQUE ([ABTEILUNG_ID], [NAME]), 
    	FOREIGN KEY([ABTEILUNG_ID]) REFERENCES [dbo].[RX_Abteilung] ([ID]), 
    	FOREIGN KEY([DRUCKER_ID]) REFERENCES [dbo].[RX_Drucker] ([ID])
    );
    PRINT 'angelegt:  RX_Bereich';
END
ELSE PRINT 'vorhanden: RX_Bereich';
GO

IF OBJECT_ID(N'dbo.RX_KardexTablar') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_KardexTablar] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[NUMMER] NVARCHAR(20) NOT NULL, 
    	[GERAET] NVARCHAR(20) NULL, 
    	[FAECHER] INTEGER NOT NULL, 
    	[TYP_ID] INTEGER NULL, 
    	[BEMERKUNG] NVARCHAR(200) NULL, 
    	PRIMARY KEY ([ID]), 
    	UNIQUE ([NUMMER]), 
    	FOREIGN KEY([TYP_ID]) REFERENCES [dbo].[RX_Rohrtyp] ([ID])
    );
    PRINT 'angelegt:  RX_KardexTablar';
END
ELSE PRINT 'vorhanden: RX_KardexTablar';
GO

IF OBJECT_ID(N'dbo.RX_LagerBuchung') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_LagerBuchung] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[LAGER_ID] INTEGER NOT NULL, 
    	[ORT] VARCHAR(20) NOT NULL, 
    	[REIHE] INTEGER NULL, 
    	[SPALTE] INTEGER NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[AUFTRAG] NVARCHAR(30) NULL, 
    	[TEILENUMMER] NVARCHAR(50) NULL, 
    	[CHARGE] NVARCHAR(50) NULL, 
    	[PROBEID] VARCHAR(20) NULL, 
    	[STUECK] INTEGER NOT NULL, 
    	[LAENGE_M] FLOAT NOT NULL, 
    	[EINGELAGERT_AM] DATETIME NOT NULL, 
    	[EINGELAGERT_VON] NVARCHAR(100) NULL, 
    	[QUELLE] VARCHAR(20) NOT NULL, 
    	[ABGANG_AM] DATETIME NULL, 
    	[ABGANG_VON] NVARCHAR(100) NULL, 
    	[ABGANG_GRUND] NVARCHAR(100) NULL, 
    	[BEMERKUNG] NVARCHAR(500) NULL, 
    	[SCHICHT] VARCHAR(1) NULL, 
    	PRIMARY KEY ([ID]), 
    	FOREIGN KEY([LAGER_ID]) REFERENCES [dbo].[RX_Lager] ([ID])
    );
    CREATE INDEX [ix_RX_LagerBuchung_ORT] ON [dbo].[RX_LagerBuchung] ([LAGER_ID], [ORT]);
    PRINT 'angelegt:  RX_LagerBuchung';
END
ELSE PRINT 'vorhanden: RX_LagerBuchung';
GO

IF OBJECT_ID(N'dbo.RX_LagerFach') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_LagerFach] (
    	[LAGER_ID] INTEGER NOT NULL, 
    	[REIHE] INTEGER NOT NULL, 
    	[SPALTE] INTEGER NOT NULL, 
    	[LED_ADRESSE] NVARCHAR(30) NULL, 
    	[KAMERA_BEREICH] NVARCHAR(60) NULL, 
    	[GESPERRT] BIT NOT NULL, 
    	PRIMARY KEY ([LAGER_ID], [REIHE], [SPALTE]), 
    	FOREIGN KEY([LAGER_ID]) REFERENCES [dbo].[RX_Lager] ([ID])
    );
    PRINT 'angelegt:  RX_LagerFach';
END
ELSE PRINT 'vorhanden: RX_LagerFach';
GO

IF OBJECT_ID(N'dbo.RX_LagerReihe') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_LagerReihe] (
    	[LAGER_ID] INTEGER NOT NULL, 
    	[REIHE] INTEGER NOT NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[BEZEICHNUNG] NVARCHAR(60) NULL, 
    	[SCHICHTEN] BIT NULL, 
    	PRIMARY KEY ([LAGER_ID], [REIHE]), 
    	FOREIGN KEY([LAGER_ID]) REFERENCES [dbo].[RX_Lager] ([ID])
    );
    PRINT 'angelegt:  RX_LagerReihe';
END
ELSE PRINT 'vorhanden: RX_LagerReihe';
GO

IF OBJECT_ID(N'dbo.RX_Pruefauftrag') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Pruefauftrag] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[PROBEID] VARCHAR(20) NOT NULL, 
    	[PRUEFMETHODE] NVARCHAR(40) NOT NULL, 
    	[STATUS] NVARCHAR(30) NOT NULL, 
    	[ANGELEGT_AM] DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP, 
    	[ERLEDIGT_AM] DATETIME NULL, 
    	[MASCHINE] NVARCHAR(20) NULL, 
    	[MELDUNG] NVARCHAR(2000) NULL, 
    	PRIMARY KEY ([ID]), 
    	CONSTRAINT [UQ_RX_Pruefauftrag] UNIQUE ([PROBEID], [PRUEFMETHODE]), 
    	FOREIGN KEY([PROBEID]) REFERENCES [dbo].[RX_Probe] ([PROBEID])
    );
    PRINT 'angelegt:  RX_Pruefauftrag';
END
ELSE PRINT 'vorhanden: RX_Pruefauftrag';
GO

IF OBJECT_ID(N'dbo.RX_Anlage') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Anlage] (
    	[KEY] VARCHAR(30) NOT NULL, 
    	[NAME] NVARCHAR(100) NOT NULL, 
    	[BEREICH_ID] INTEGER NOT NULL, 
    	[MASCHINENNR] NVARCHAR(30) NULL, 
    	[SAP_NR] NVARCHAR(30) NULL, 
    	[BEMERKUNG] NVARCHAR(200) NULL, 
    	[ARBEITSPLATZ] NVARCHAR(20) NULL, 
    	[WERKZEUGE] NVARCHAR(60) NULL, 
    	[PRUEFUNGEN] NVARCHAR(200) NOT NULL, 
    	[LABELS_PRO_PRUEFUNG] INTEGER NOT NULL, 
    	[DRUCKER_ID] INTEGER NULL, 
    	[POS_X] INTEGER NULL, 
    	[POS_Y] INTEGER NULL, 
    	[MW_KOMMENTAR_ESP] BIT NOT NULL, 
    	[MW_ZEITSTEMPEL] INTEGER NOT NULL, 
    	[MW_GEMEINSAME_ZEIT] BIT NOT NULL, 
    	[MW_LK_SENDEN] BIT NOT NULL, 
    	[MW_INSEL] NVARCHAR(10) NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([KEY]), 
    	FOREIGN KEY([BEREICH_ID]) REFERENCES [dbo].[RX_Bereich] ([ID]), 
    	FOREIGN KEY([DRUCKER_ID]) REFERENCES [dbo].[RX_Drucker] ([ID])
    );
    PRINT 'angelegt:  RX_Anlage';
END
ELSE PRINT 'vorhanden: RX_Anlage';
GO

IF OBJECT_ID(N'dbo.RX_Rohrsatz') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Rohrsatz] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[BEZEICHNUNG] NVARCHAR(60) NOT NULL, 
    	[TYP_ID] INTEGER NOT NULL, 
    	[SATZ] INTEGER NOT NULL, 
    	[EINGANG] DATETIME NULL, 
    	[ZUSTAND] NVARCHAR(30) NOT NULL, 
    	[ORT] NVARCHAR(60) NOT NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[SANDSTRAHLUNGEN] INTEGER NOT NULL, 
    	[METER_GESAMT] FLOAT NOT NULL, 
    	[METER_ZYKLUS] FLOAT NOT NULL, 
    	[AUFTRAG] NVARCHAR(30) NULL, 
    	[MATERIAL] NVARCHAR(60) NULL, 
    	[EINGEBAUT_AM] DATETIME NULL, 
    	[ENTSORGT_AM] DATETIME NULL, 
    	[ENTSORGUNGSGRUND] NVARCHAR(60) NULL, 
    	[BEMERKUNG] NVARCHAR(1000) NULL, 
    	[ALT_ID] INTEGER NULL, 
    	[TABLAR_ID] INTEGER NULL, 
    	[FACH] INTEGER NULL, 
    	PRIMARY KEY ([ID]), 
    	FOREIGN KEY([TYP_ID]) REFERENCES [dbo].[RX_Rohrtyp] ([ID]), 
    	FOREIGN KEY([TABLAR_ID]) REFERENCES [dbo].[RX_KardexTablar] ([ID])
    );
    PRINT 'angelegt:  RX_Rohrsatz';
END
ELSE PRINT 'vorhanden: RX_Rohrsatz';
GO

IF OBJECT_ID(N'dbo.RX_Teil') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_Teil] (
    	[TEILENUMMER] NVARCHAR(50) NOT NULL, 
    	[BEZEICHNUNG] NVARCHAR(200) NULL, 
    	[MATERIAL] NVARCHAR(100) NULL, 
    	[VERFAHREN] NVARCHAR(50) NULL, 
    	[BEREICH_ID] INTEGER NULL, 
    	[PRUEF_INTERVALL_H] FLOAT NULL, 
    	[KUNDE] NVARCHAR(60) NULL, 
    	[EXTRUDER] NVARCHAR(60) NULL, 
    	[WERKZEUG] NVARCHAR(60) NULL, 
    	[ROHRE] NVARCHAR(40) NULL, 
    	[STUNDENLEISTUNG] FLOAT NULL, 
    	[STANGENLAENGE_M] FLOAT NULL, 
    	[AKTIV] BIT NOT NULL, 
    	PRIMARY KEY ([TEILENUMMER]), 
    	FOREIGN KEY([BEREICH_ID]) REFERENCES [dbo].[RX_Bereich] ([ID])
    );
    PRINT 'angelegt:  RX_Teil';
END
ELSE PRINT 'vorhanden: RX_Teil';
GO

IF OBJECT_ID(N'dbo.RX_RohrEreignis') IS NULL
BEGIN
    CREATE TABLE [dbo].[RX_RohrEreignis] (
    	[ID] INTEGER NOT NULL IDENTITY, 
    	[SATZ_ID] INTEGER NOT NULL, 
    	[ZEIT] DATETIME NOT NULL, 
    	[ART] VARCHAR(30) NOT NULL, 
    	[ANLAGE] VARCHAR(30) NULL, 
    	[AUFTRAG] NVARCHAR(30) NULL, 
    	[MATERIAL] NVARCHAR(60) NULL, 
    	[METER] FLOAT NULL, 
    	[ORT] NVARCHAR(60) NULL, 
    	[GRUND] NVARCHAR(60) NULL, 
    	[BEMERKUNG] NVARCHAR(1000) NULL, 
    	[BENUTZER] NVARCHAR(100) NULL, 
    	[QUELLE] VARCHAR(20) NOT NULL, 
    	PRIMARY KEY ([ID]), 
    	FOREIGN KEY([SATZ_ID]) REFERENCES [dbo].[RX_Rohrsatz] ([ID])
    );
    CREATE INDEX [ix_RX_RohrEreignis_SATZ_ID] ON [dbo].[RX_RohrEreignis] ([SATZ_ID]);
    PRINT 'angelegt:  RX_RohrEreignis';
END
ELSE PRINT 'vorhanden: RX_RohrEreignis';
GO

-- Neue Spalten in bestehenden Tabellen nachrüsten
IF OBJECT_ID(N'dbo.RX_Anlage') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Anlage', N'SAP_NR') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Anlage] ADD [SAP_NR] NVARCHAR(30) NULL;
    PRINT 'Spalte ergänzt: RX_Anlage.SAP_NR';
END
IF OBJECT_ID(N'dbo.RX_Anlage') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Anlage', N'BEMERKUNG') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Anlage] ADD [BEMERKUNG] NVARCHAR(200) NULL;
    PRINT 'Spalte ergänzt: RX_Anlage.BEMERKUNG';
END
IF OBJECT_ID(N'dbo.RX_Anlage') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Anlage', N'ARBEITSPLATZ') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Anlage] ADD [ARBEITSPLATZ] NVARCHAR(20) NULL;
    PRINT 'Spalte ergänzt: RX_Anlage.ARBEITSPLATZ';
END
IF OBJECT_ID(N'dbo.RX_Anlage') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Anlage', N'WERKZEUGE') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Anlage] ADD [WERKZEUGE] NVARCHAR(60) NULL;
    PRINT 'Spalte ergänzt: RX_Anlage.WERKZEUGE';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'KUNDE') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [KUNDE] NVARCHAR(60) NULL;
    PRINT 'Spalte ergänzt: RX_Teil.KUNDE';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'EXTRUDER') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [EXTRUDER] NVARCHAR(60) NULL;
    PRINT 'Spalte ergänzt: RX_Teil.EXTRUDER';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'WERKZEUG') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [WERKZEUG] NVARCHAR(60) NULL;
    PRINT 'Spalte ergänzt: RX_Teil.WERKZEUG';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'STUNDENLEISTUNG') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [STUNDENLEISTUNG] FLOAT NULL;
    PRINT 'Spalte ergänzt: RX_Teil.STUNDENLEISTUNG';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'STANGENLAENGE_M') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [STANGENLAENGE_M] FLOAT NULL;
    PRINT 'Spalte ergänzt: RX_Teil.STANGENLAENGE_M';
END
IF OBJECT_ID(N'dbo.RX_Teil') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Teil', N'ROHRE') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Teil] ADD [ROHRE] NVARCHAR(40) NULL;
    PRINT 'Spalte ergänzt: RX_Teil.ROHRE';
END
IF OBJECT_ID(N'dbo.RX_Lager') IS NOT NULL AND COL_LENGTH(N'dbo.RX_Lager', N'SPALTEN_NAMEN') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_Lager] ADD [SPALTEN_NAMEN] NVARCHAR(200) NULL;
    PRINT 'Spalte ergänzt: RX_Lager.SPALTEN_NAMEN';
END
IF OBJECT_ID(N'dbo.RX_LagerReihe') IS NOT NULL AND COL_LENGTH(N'dbo.RX_LagerReihe', N'SCHICHTEN') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_LagerReihe] ADD [SCHICHTEN] BIT NULL;
    PRINT 'Spalte ergänzt: RX_LagerReihe.SCHICHTEN';
END
IF OBJECT_ID(N'dbo.RX_LagerBuchung') IS NOT NULL AND COL_LENGTH(N'dbo.RX_LagerBuchung', N'SCHICHT') IS NULL
BEGIN
    ALTER TABLE [dbo].[RX_LagerBuchung] ADD [SCHICHT] VARCHAR(1) NULL;
    PRINT 'Spalte ergänzt: RX_LagerBuchung.SCHICHT';
END
GO

-- Sicht: Produktion / Dashboard / Power BI: was fehlt noch je Charge?
IF OBJECT_ID(N'dbo.RX_V_OffenePruefungen', N'V') IS NULL
BEGIN
    EXEC (N'CREATE VIEW dbo.RX_V_OffenePruefungen AS
SELECT p.PROBEID, p.ANLAGE, p.TEILENUMMER, p.MATERIAL, p.CHARGE, p.AUFTRAG,
       a.PRUEFMETHODE, a.STATUS, a.ANGELEGT_AM,
       DATEDIFF(HOUR, a.ANGELEGT_AM, CURRENT_TIMESTAMP) AS OFFEN_SEIT_STUNDEN
FROM dbo.RX_Pruefauftrag a
JOIN dbo.RX_Probe p ON p.PROBEID = a.PROBEID
WHERE a.STATUS IN (''offen'', ''wartet_auf_werte'')');
    PRINT 'angelegt:  RX_V_OffenePruefungen';
END
ELSE PRINT 'vorhanden: RX_V_OffenePruefungen';
GO

-- Sicht: Rohrsätze im Einsatz mit Standzeit-Grenze
IF OBJECT_ID(N'dbo.RX_V_RohreImEinsatz', N'V') IS NULL
BEGIN
    EXEC (N'CREATE VIEW dbo.RX_V_RohreImEinsatz AS
SELECT s.ANLAGE, s.BEZEICHNUNG, t.MASSE, t.GROESSE, s.SANDSTRAHLUNGEN, s.METER_ZYKLUS, t.STANDZEIT_METER,
       CASE WHEN t.STANDZEIT_METER > 0 THEN 100.0 * s.METER_ZYKLUS / t.STANDZEIT_METER END AS STANDZEIT_PROZENT,
       s.AUFTRAG, s.MATERIAL, s.EINGEBAUT_AM
FROM dbo.RX_Rohrsatz s
JOIN dbo.RX_Rohrtyp t ON t.ID = s.TYP_ID
WHERE s.ZUSTAND = ''aktiv''');
    PRINT 'angelegt:  RX_V_RohreImEinsatz';
END
ELSE PRINT 'vorhanden: RX_V_RohreImEinsatz';
GO

-- Rechte für das Konto, unter dem RAMEX läuft (Benutzer bzw. später Dienstkonto).
-- Platzhalter ersetzen, Kommentarzeichen entfernen und diesen Block markieren und ausführen.
-- Gibt es das Konto in der Datenbank noch nicht:  CREATE USER [DOMÄNE\konto] FOR LOGIN [DOMÄNE\konto];
-- ALTER ROLE db_datareader ADD MEMBER [DOMÄNE\konto];          -- lesen (Messungen_*, Stamm_*, RX_*)
-- ALTER ROLE db_datawriter ADD MEMBER [DOMÄNE\konto];          -- schreiben (Messungen_* beim Transfer, RX_*)
-- GRANT UPDATE ON OBJECT::dbo.RX_ProbeID_Seq TO [DOMÄNE\konto]; -- neue PIDs ziehen; nur nötig, wenn das Konto NICHT in db_datawriter ist

PRINT 'Fertig.';
GO
SET NOEXEC OFF;
GO
