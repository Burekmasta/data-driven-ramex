' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Verbesserung_Bearbeitung
' Zweck       : Verbesserungsvorschläge bearbeiten.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Sub Tabelle_aufrufen()
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim strSQL As String

    
    ' Dateipfad der Access-Datenbank angeben
    Dim dbPath As String
    
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Verbesserungsvorschläge\Verbesserungsvorschläge.accdb" ' Ersetzen Sie dies durch den Pfad zu Ihrer Access-Datenbank
    
    ' Verbindung zur Access-Datenbank herstellen
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Thema ='" & Startseite.ListView1.selectedItem.Text & "'")
    
End Sub

Sub Verbesserung_Bearbeitung()
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim strSQL As String

    
    ' Dateipfad der Access-Datenbank angeben
    Dim dbPath As String
    
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Verbesserungsvorschläge\Verbesserungsvorschläge.accdb" ' Ersetzen Sie dies durch den Pfad zu Ihrer Access-Datenbank
    
    ' Verbindung zur Access-Datenbank herstellen
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Thema ='" & Startseite.ListView1.selectedItem.Text & "'")
    

    
    With rs
        .Edit
        .Fields("Thema").Value = BearbeitungVerbesserung.tbThema
        .Fields("Potenzial").Value = BearbeitungVerbesserung.tbVerbesserungsvorschlag
            
        If BearbeitungVerbesserung.ob1.Value = True Then
            .Fields("Prio").Value = "1"
            
        ElseIf BearbeitungVerbesserung.ob2.Value = True Then
            .Fields("Prio").Value = "2"
            
        ElseIf BearbeitungVerbesserung.ob3.Value = True Then
            .Fields("Prio").Value = "3"
        End If
            
        
        If BearbeitungVerbesserung.ob0.Value = True Then
            .Fields("Status").Value = "0"
        
        ElseIf BearbeitungVerbesserung.ob25.Value = True Then
            .Fields("Status").Value = "25"
            
        ElseIf BearbeitungVerbesserung.ob50.Value = True Then
            .Fields("Status").Value = "50"
            
        ElseIf BearbeitungVerbesserung.ob75.Value = True Then
            .Fields("Status").Value = "75"
            
        ElseIf BearbeitungVerbesserung.ob100.Value = True Then
            .Fields("Status").Value = "100"
        
        End If
        MsgBox "Update erfolgreich.", vbInformation
        Unload BearbeitungVerbesserung
        
        .Update
    End With
    
    wsp.Close
    
    
Set wsp = Nothing
Set db = Nothing
Set rs = Nothing
    
End Sub


Sub Initilize()
    
    BearbeitungVerbesserung.ob0.GroupName = "Prozent"
    BearbeitungVerbesserung.ob25.GroupName = "Prozent"
    BearbeitungVerbesserung.ob50.GroupName = "Prozent"
    BearbeitungVerbesserung.ob75.GroupName = "Prozent"
    BearbeitungVerbesserung.ob100.GroupName = "Prozent"
    
    BearbeitungVerbesserung.ob1.GroupName = "Prio"
    BearbeitungVerbesserung.ob2.GroupName = "Prio"
    BearbeitungVerbesserung.ob3.GroupName = "Prio"
    
        
    BearbeitungVerbesserung.tbThema.Value = Startseite.ListView1.selectedItem.Text
    BearbeitungVerbesserung.tbVerbesserungsvorschlag.Value = Startseite.ListView1.selectedItem.SubItems(1)
    
    
    With Startseite.ListView1.selectedItem
    
        If .SubItems(2) = "1" Then
            BearbeitungVerbesserung.ob1.Value = True
        
        ElseIf .SubItems(2) = "2" Then
            BearbeitungVerbesserung.ob2.Value = True
            
        ElseIf .SubItems(2) = "3" Then
            BearbeitungVerbesserung.ob3.Value = True
        End If
        
        
        If .SubItems(3) = "0" Then
            BearbeitungVerbesserung.ob0.Value = True
        
        ElseIf .SubItems(3) = "25" Then
            BearbeitungVerbesserung.ob25.Value = True
            
        ElseIf .SubItems(3) = "50" Then
            BearbeitungVerbesserung.ob50.Value = True
            
        ElseIf .SubItems(3) = "75" Then
            BearbeitungVerbesserung.ob75.Value = True
            
        ElseIf .SubItems(3) = "100" Then
            BearbeitungVerbesserung.ob100.Value = True
        End If
    
    End With
    
End Sub
