' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : anlegen
' Zweck       : Neue Sätze anlegen, nächste freie Nummer.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.anlegen()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.anlegen()
Sub Database_write()

Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
Dim satzArray() As Variant
   
Set wsp = DBEngine(0)

dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"

Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
'Überprüfen, ob ein OptionButton und alle ComboBoxen ausgefüllt sind
With Neues_Werkzeug
    If .ComboBox1.Value = "" Or .ComboBox2.Value = "" Or .ComboBox3.Value = "" Then
        MsgBox "Fehler: Alle Comboboxen müssen ausgefüllt sein!", vbCritical
    Else
        If Neues_Werkzeug.OptionButton1.Value = True Then
            Werkzeug = "Kern"
            Art = "K"
        ElseIf Neues_Werkzeug.OptionButton2.Value = True Then
            Werkzeug = "Rohr"
            Art = "R"
        Else
            MsgBox "Fehler: Bitte wählen Sie eine Option aus.", vbCritical
        End If

        Dim i As Integer
        Dim numEntries As Integer
        numEntries = Neues_Werkzeug.ComboBox3.Value

        ' Suche nach vorhandenen Daten und speichere die vorhandenen Satz-Nummern in einem Array
        Set rs = db.OpenRecordset("SELECT Satz FROM Tabelle1 WHERE Maße = '" & Neues_Werkzeug.ComboBox1 & "' AND Werkzeuggröße = '" & Neues_Werkzeug.ComboBox2 & "' AND Ort <> '-'")
        If Not rs.EOF Then
            rs.MoveLast
            rs.MoveFirst
            satzArray = rs.GetRows(rs.RecordCount)
        End If
        rs.Close
        
        ' Finde die erste verfügbare Satz-Nummer
        Dim availableSatz As Integer
        availableSatz = 1

        ' In Abhängigkeit der Satzanzahl
        For i = 0 To numEntries - 1
            ' Suche nach der nächsten verfügbaren Satz-Nummer
            If Not IsEmpty(satzArray) Then
                Do While IsInArray(satzArray, availableSatz)
                    availableSatz = availableSatz + 1
                Loop
            End If

            ' Verwende die gefundene verfügbare Satz-Nummer
            With db.OpenRecordset("Tabelle1")
                .AddNew
                .Fields("Maße") = Neues_Werkzeug.ComboBox1.Value
                .Fields("Werkzeuggröße") = Neues_Werkzeug.ComboBox2.Value
                .Fields("Bezeichnung") = Neues_Werkzeug.ComboBox1.Value & Art & Neues_Werkzeug.ComboBox2.Value & "S" & availableSatz
                .Fields("Eingangsdatum") = Date
                .Fields("Zustand") = "neu"
                .Fields("Ort") = "Ramex"
                .Fields("Sand") = "0"
                .Fields("Werkzeugart") = Werkzeug
                .Fields("Satz") = availableSatz
                .Fields("Bemerkung") = Neues_Werkzeug.TextBox1.Value
                .Update
            End With
            
            ' Suche nach der nächsten verfügbaren Satz-Nummer
            availableSatz = availableSatz + 1
        Next i

        MsgBox "Anlegen erfolgreich. Die Werkzeuge befinden sich in der Ramex. Bitte in den Kardex anlegen.", vbInformation

        wsp.Close
    End If
End With
Set wsp = Nothing
Set db = Nothing
Set rs = Nothing

End Sub


' >>> Python: entfällt
Function IsInArray(arr() As Variant, val As Variant) As Boolean
    Dim i As Integer
    If Not IsEmpty(arr) Then
        On Error Resume Next
        Dim ub As Integer
        ub = UBound(arr, 2)
        If Err.Number = 0 Then
            For i = LBound(arr, 2) To ub
                If arr(0, i) = val Then
                    IsInArray = True
                    Exit Function
                End If
            Next i
        End If
        On Error GoTo 0
    End If
End Function
