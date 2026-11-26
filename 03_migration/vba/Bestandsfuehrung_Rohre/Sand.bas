' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Sand
' Zweck       : Dialog: Anzahl Sandsäcke ändern.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.artikel_buchen()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmdBestätigen_Click()
    anzahl = CInt(Sand.lbAnzahl.Caption) ' Aktualisiere den Wert der Variable "anzahl"
    Call UpdateLabelValue ' Wert des Labels aktualisieren
    
    ' Verbinde mit der Datenbank und aktualisiere den Wert
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    ' Aktualisiere den Wert in der Datenbank
    db.Execute "UPDATE Tabelle1 SET Anzahl = " & anzahl & " WHERE Bezeichnung = 'Sand'"
    
    db.Close
    Set db = Nothing
    
    Call Sandbearbeitung.Nachbestellen
    Startseite.ListView1.ListItems.Clear
    Call Database.load_list
    Unload Sand
End Sub

Private Sub cmdPlus_Click()
    Dim neuerWert As Integer
    neuerWert = CInt(Sand.lbAnzahl.Caption) + 1
    Sand.lbAnzahl.Caption = CStr(neuerWert)
    UpdateAnzahl neuerWert
End Sub

Private Sub cmdMinus_Click()
    Dim neuerWert As Integer
    If CInt(Sand.lbAnzahl.Caption) > 0 Then
        neuerWert = CInt(Sand.lbAnzahl.Caption) - 1
        Sand.lbAnzahl.Caption = CStr(neuerWert)
        UpdateAnzahl neuerWert
    End If
End Sub

Private Sub UpdateAnzahl(neuerWert As Integer)
    anzahl = neuerWert ' Wert in die Variable anzahl übernehmen
End Sub

Private Sub UserForm_Initialize()
    Call Initilize.BildschirmgrößeFilter
    Call Sandbearbeitung.Sandbearbeitung
    UpdateAnzahl CInt(Sand.lbAnzahl.Caption) ' aktuellen Wert in die Variable anzahl übernehmen
End Sub
