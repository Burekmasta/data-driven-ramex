' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : erweiterte_Bearbeitung
' Zweck       : Schreibt die erweiterte Bearbeitung nach Access.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.korrektur()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.korrektur()
Sub erweiterte_Bearbeitung()
    'Verbinung mit der Access Datenbank
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    
    Set wsp = DBEngine(0)
    
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung ='" & Bearbeiten.Label3.Caption & "'")
    

'Bearbeiten der Datenbank
    With rs
        .Edit
        
        .Fields("Bezeichnung").Value = Erweitert.tbBezeichnung.Value
        .Fields("Eingangsdatum").Value = Erweitert.tbEingangsdatum.Value
        .Fields("Zustand").Value = Erweitert.tbZustand.Value
        .Fields("Ort").Value = Erweitert.tbOrt.Value
        .Fields("Sand").Value = Erweitert.tbSand.Value
        .Fields("StrahlungsDatum").Value = Erweitert.tbStrahlungsdatum.Value
        .Fields("Einbau").Value = Erweitert.tbEinbau.Value
        .Fields("Ausbau").Value = Erweitert.tbAusbau.Value
        .Fields("Meter1").Value = Erweitert.tbMeter.Value
        .Fields("Auftragsnummer").Value = Erweitert.tbAuftragsnummer.Value
        .Fields("Material").Value = Erweitert.tbMaterial.Value
        .Fields("Bemerkung").Value = Erweitert.tbBemerkung.Value

        
   
        
        
        MsgBox "Update erfolgreich."
        Unload Erweitert
        .Update
    
    End With
    
    wsp.Close
    
    
Set wsp = Nothing
Set db = Nothing
Set rs = Nothing
    
End Sub
