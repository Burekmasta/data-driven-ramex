' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Fertigungsauftrag
' Zweck       : Ausbau am Auftragsende, weiter verwenden.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.aktion('ausbauen' …)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Modul für die Abfrage, wie viele Meter mit dem aktuellen Werkzeug produziert wurden

Sub Ausbau()
'Hier wird die Datenbank verknüpft
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    
    Set wsp = DBEngine(0)
    
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung ='" & Bearbeiten.Label3.Caption & "'")
    
'Hier wird die Datenbank überschrieben
    With rs
        .Edit
        
        If IsNull(.Fields("Ausbau").Value) Then
            .Fields("Ausbau").Value = Date
        Else
            .Fields("Ausbau").Value = .Fields("Ausbau").Value & " & " & Date
        End If
        
        .Fields("Ort").Value = "Ramex"
        .Fields("Zustand") = "Bereit zum Sandstrahlen"
        Unload FAEnde
        .Update
    End With

End Sub

Sub Weiter()
'Hier wird die Datenbank verknüpft
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    
    Set wsp = DBEngine(0)
    
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung ='" & Bearbeiten.Label3.Caption & "'")
    
'Hier wird die Datenbank überschrieben
    With rs
        .Edit
        .Fields("Einbau").Value = Date
        Unload FAEnde
        .Update
    End With
End Sub
