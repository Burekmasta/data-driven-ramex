' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : produzierte_Meter
' Zweck       : Meter in Access schreiben.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.meter_fuer_anlage() – auch per API für PM Quality Live
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.meter_fuer_anlage()
Sub produzierte_Meter()

    'Hier wird die Datenbank verknüpft
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung ='" & Bearbeiten.Label3.Caption & "'")
    
    
    'Hier wird die Datenbank überschrieben
    Dim fieldName As String
    Dim Sand As Integer
    Dim meterValue As Long
    
    With rs
        Sand = .Fields("Sand").Value
        fieldName = "Meter" & Sand
        meterValue = Laufzeit.TextBox1.Value
        
        If IsNull(.Fields(fieldName).Value) Then
            .Edit
            .Fields(fieldName).Value = meterValue
            .Update
        Else
            .Edit
            .Fields(fieldName).Value = .Fields(fieldName).Value + meterValue
            .Update
        End If
        
        If Bearbeiten.ComboBox1.Value = "Entsorgen" Then
            .Edit
            .Fields("Ort").Value = "-"
            .Fields("Zustand").Value = "entsorgt"
            
            If IsNull(.Fields("Ausbau").Value) Then
                .Fields("Ausbau").Value = Date
            Else
                .Fields("Ausbau").Value = .Fields("Einbau").Value & " & " & Date
            End If
            .Fields("Bezeichnung").Value = .Fields("Bezeichnung").Value & "-e"
            .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
            MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " befindet sich im: " & Startseite.ListView1.selectedItem.SubItems(3), vbInformation
            Unload Laufzeit
            Unload Bearbeiten
            .Update
        Else
'            FAEnde.Show
            Unload Laufzeit
        End If
    End With
    
    wsp.Close
    Set wsp = Nothing
    Set db = Nothing
    Set rs = Nothing
End Sub
