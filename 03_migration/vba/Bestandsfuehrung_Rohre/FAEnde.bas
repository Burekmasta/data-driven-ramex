' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : FAEnde
' Zweck       : Dialog am Auftragsende.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.aktion()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmdAusbau_Click()
    Call Fertigungsauftrag.Ausbau
End Sub

Private Sub cmdWeiter_Click()
     Call Fertigungsauftrag.Weiter
End Sub
