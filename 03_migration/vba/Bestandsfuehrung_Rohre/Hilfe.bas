' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Hilfe
' Zweck       : Hilfetext.
' Ersetzt durch: Hinweise direkt in der Weboberfläche
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub UserForm_Initialize()
    Call Initilize.BildschirmgrößeFilter
    
    Me.MP1.Value = 0
End Sub
