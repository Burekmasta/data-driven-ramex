' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Erweitert
' Zweck       : Dialog: erweiterte Bearbeitung (Felder direkt ändern).
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.korrektur()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
    Call erweiterte_Bearbeitung.erweiterte_Bearbeitung
    Startseite.ListView1.ListItems.Clear
    Call Database.load_list
End Sub

Private Sub UserForm_Initialize()
    With Startseite.ListView1.selectedItem
        tbBezeichnung.Value = .Text
        tbEingangsdatum.Value = .SubItems(1)
        tbZustand.Value = .SubItems(2)
        tbOrt.Value = .SubItems(3)
        tbSand.Value = .SubItems(4)
        tbStrahlungsdatum.Value = .SubItems(5)
        tbEinbau.Value = .SubItems(6)
        tbAusbau.Value = .SubItems(7)
        tbMeter.Value = .SubItems(8)
        tbAuftragsnummer.Value = .SubItems(9)
        tbMaterial.Value = .SubItems(10)
        tbBemerkung.Value = .SubItems(11)
    End With
    
    Call Initilize.BildschirmgrößeErweitert
End Sub
