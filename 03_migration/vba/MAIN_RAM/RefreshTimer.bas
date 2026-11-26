' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : RefreshTimer
' Zweck       : Aktualisiert die Ansicht zyklisch per Application.OnTime.
' Ersetzt durch: 02_software/src/ramex/web/templates/halle.html – Aktualisierung ohne Neuladen (ramex.toml
'                [hallenplan] aktualisierung_sekunden)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Public fireTime As Date

' >>> Python: halle.html: setInterval/fetch
Sub RefreshViewTimer()
fireTime = Now() + TimeValue("00:00:30")
Call Database.Ansicht_aktualisieren
Tabelle1.Range("BA22").Value = "letzte aktualisierung: " & Format(Now, "yyyy-mm-dd hh:mm:ss")
'Erneuter Aufruf dieses Makros in ... Minuten
Application.OnTime EarliestTime:=fireTime, Procedure:="RefreshViewTimer", Schedule:=True

End Sub

' >>> Python: entfällt
Public Sub StopTimer()
    On Error Resume Next
    Application.OnTime EarliestTime:=fireTime, Procedure:="RefreshViewTimer", Schedule:=False
End Sub
