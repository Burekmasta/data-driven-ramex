' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : StartVerbesserung
' Zweck       : Verbesserungsvorschläge: Liste/Einreichen.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmdAnzeigen_Click()
    Unload Verbesserungsvorschlag
    Unload StartVerbesserung
    Call Verbesserung_anlegen.anlegen
    
    Startseite.cbErl.Visible = True
End Sub

Private Sub cmdEinreichen_Click()
    Verbesserungsvorschlag.Show
End Sub


Private Sub UserForm_Click()

End Sub
