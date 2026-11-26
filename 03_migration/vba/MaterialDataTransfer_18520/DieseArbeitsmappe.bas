' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : DieseArbeitsmappe
' Zweck       : Startet beim Öffnen der Arbeitsmappe das Hauptmenü.
' Ersetzt durch: 02_software/src/ramex/cli.py (`python -m ramex watch` bzw. `web`)
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub Workbook_Open()

    Call modStartup.ApplicationStart

End Sub
