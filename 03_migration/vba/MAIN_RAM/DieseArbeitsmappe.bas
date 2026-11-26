' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : DieseArbeitsmappe
' Zweck       : Startet beim Öffnen Ansicht und Timer.
' Ersetzt durch: Webseite /halle
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

Private Sub Workbook_Open()
    With ActiveWindow
        .DisplayHorizontalScrollBar = False
        .DisplayVerticalScrollBar = False
    End With

    Call Database.Ansicht_aktualisieren
    Call RefreshTimer.RefreshViewTimer

End Sub
