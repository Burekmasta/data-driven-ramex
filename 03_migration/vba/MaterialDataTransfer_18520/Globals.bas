' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Globals
' Zweck       : Konstanten: Servername, Verbindungszeichenfolge, Kugel-Kommentar.
' Ersetzt durch: 02_software/src/ramex/config.py (ramex.toml, Passwörter nur als Umgebungsvariable)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Public con As New ADODB.Connection
Public Result As New ADODB.Recordset
Public Const Servername As String = "<entfernt>"
Public Const ServerTimeout As String = "4"
Public Const DBName As String = "EKTB_Materialdatenbank"
'Public Const DBName As String = "EKTB_Materialdatenbank_TEST_MR"
Public Const DBConStr As String = "PROVIDER=SQLOLEDB; Data Source=" & Servername & ";Initial Catalog=" & DBName & ";Trusted_Connection=yes;Timeout=" & ServerTimeout & ";"
Public befehl As String
Public KugelKommentar As Boolean
Public Const KugelKomemntar1 = "Eine normgerechte Messung der Kugeleindruckhärte ist nicht möglich, da die Probe eine Messung 10 mm vom Rand des Probekörpers entfernt nicht zulässt."


Public Const ExcelExportPath = "K:\QS\2KFQ\Qualitätsprüfungen\01 Werkstoffprüfung\00 EXCEL EXPORT AUTO\"
Public Const LogPath As String = "K:\QS\2KFQ\Qualitätsprüfungen\01 Werkstoffprüfung\00 EXCEL EXPORT AUTO\LOG\"
Public Const DscImportPath = "K:\QS\2KFQ\Qualitätsprüfungen\01 Werkstoffprüfung\03 DSC"

'Public Const DBName As String = "EKTB_TEST"
'Public Const ExcelExportPath = "C:\Ringzug-Rückstellverhalten-Matviewer\"
'Public Const ExcelExportPath = "C:\Datenexportversuche 2022-04-22\"
'Public Const DscImportPath = "K:\QS\2KFQ\Qualitätsprüfungen\01 Werkstoffprüfung\03 DSC"
'Public Const ExcelExportPath = "C:\Users\MAR7273\OneDrive - ElringKlinger AG\P\Entwicklung\Materialprüfung\Transfer\2023-04-21 V5.50 DSC\Ringzug-Rückstellverhalten-Matviewer\"
