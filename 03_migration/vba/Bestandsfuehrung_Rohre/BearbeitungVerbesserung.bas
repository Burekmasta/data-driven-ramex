' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : BearbeitungVerbesserung
' Zweck       : Dialog: Verbesserungsvorschlag bearbeiten.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmdBestätigen_Click()
    Call Verbesserung_Bearbeitung.Verbesserung_Bearbeitung
    Call Verbesserung_anlegen.anlegen
End Sub


Private Sub UserForm_Initialize()
 Call Verbesserung_Bearbeitung.Initilize
End Sub
