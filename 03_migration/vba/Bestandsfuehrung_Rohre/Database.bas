' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Database
' Zweck       : Liest die Access-Tabelle in die Liste.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.saetze()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Definition der Datengrundlage

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.saetze()
Sub load_list()


Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
Dim Select_Befehl As String


Set wsp = DBEngine(0)
 
    
dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"

Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
 

    DBEngine.BeginTrans
    
    
'Abfrage, was gefiltert werden soll

    If Filter.obVerworfene.Value = True Then
        If Filter.checkMaße.Value = True Then
            If Startseite.ComboBox1.ListIndex <> -1 Then
                Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand = 'entsorgt' AND Maße = '" & Filter.cbMaße & "' AND Werkzeuggröße = '" & Startseite.ComboBox1 & "'"
            Else
                Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand = 'entsorgt' AND Maße = '" & Filter.cbMaße & "'"
                Startseite.Label4.Visible = False
                Startseite.Label5.Visible = False
            End If
        Else
            If Startseite.ComboBox1.ListIndex <> -1 Then
                Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand = 'entsorgt' AND Werkzeuggröße = '" & Startseite.ComboBox1 & "'"
            Else
                Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand= 'entsorgt'"
                Startseite.Label4.Visible = False
                Startseite.Label5.Visible = False
            End If
        End If
        
   ElseIf Filter.obAktive.Value = True Then
            Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand = '" & "aktiv" & "'"
            With Startseite.ListView1
                .Sorted = False
                .SortKey = 3
                .SortOrder = lvwAscending
                .Sorted = True
            End With
            Startseite.Label4.Visible = False
            Startseite.Label5.Visible = False
            
    ElseIf Filter.checkMaße.Value = True Then
            Select_Befehl = "SELECT * FROM Tabelle1 WHERE Zustand <> '" & "entsorgt" & "' AND Maße = '" & Filter.cbMaße & "'"
            Startseite.Label4.Visible = False
            Startseite.Label5.Visible = False
        
        
    ElseIf Filter.obKardex.Value = True Then
        Select_Befehl = "SELECT * FROM Tabelle1 WHERE Werkzeugart = 'Rohr' AND Ort = 'Kardex " & Filter.cbKardex & "'"
        Startseite.Label4.Visible = True
        Startseite.Label5.Visible = True
        
    ElseIf Startseite.cbWerkzeugart.Value = "Sand" Then
        Select_Befehl = "SELECT * FROM Tabelle1 WHERE Bezeichnung = '" & "Sand" & "'"
        
    ElseIf Startseite.cbWerkzeugart.Value = "Rohr" Then
        Select_Befehl = "SELECT * FROM Tabelle1 WHERE Werkzeuggröße= '" & Startseite.ComboBox1 & "' AND Werkzeugart = '" & Startseite.cbWerkzeugart & "' AND Zustand <> '" & "entsorgt" & "'"
         With Startseite.ListView1
                 .Sorted = False
                 .SortKey = 0
                 .SortOrder = lvwAscending
                 .Sorted = True
             End With
        Startseite.Label4.Visible = False
        Startseite.Label5.Visible = False
    Else
        MsgBox "Fehler: Bitte wähle eine Werkzeugart aus!", vbCritical
    End If


If Select_Befehl <> "" Then
'Definition womit die ListView gefüllt werden soll
    Set Result = db.OpenRecordset(Select_Befehl, dbOpenDynaset)

    Do While Not Result.EOF
    With Startseite.ListView1
       Select Case Startseite.cbWerkzeugart.Value
            Case "Sand"
                Set li = .ListItems.Add(, , Result(1))
                li.ListSubItems.Add , , Result(19)
                li.ListSubItems.Add , , Result(20) & " kg"
                
                If Not IsNull(Result(18)) Then
                    li.ListSubItems.Add , , Result(18)
                Else
                    li.ListSubItems.Add , , ""
                End If
       
            Case Else
                Set li = .ListItems.Add(, , Result(1))
                li.ListSubItems.Add , , Result(2)
                li.ListSubItems.Add , , Result(3)
                li.ListSubItems.Add , , Result(4)
                
                Dim p As Integer
                Dim header As String
                Dim o As Integer
                
                ' Durchlaufen Sie alle Spalten und suchen Sie nach dem Header "Entsorgungsdatum"
                For p = 1 To .ColumnHeaders.Count
                    header = .ColumnHeaders(p).Text
                    If header = "Entsorgungsdatum" Then
                        ' Überprüfen Sie, ob der Header sichtbar ist
                        If .ColumnHeaders(p).Width > 0 Then
                            If Not IsNull(Result(21)) Then
                                li.ListSubItems.Add , , Result(21)
                            Else
                                li.ListSubItems.Add , , ""
                            End If
                        End If
                        Exit For
                    End If
                Next p


                For o = 1 To .ColumnHeaders.Count
                    header = .ColumnHeaders(o).Text
                    If header = "Entsorgungsgrund" Then
                        ' Überprüfen Sie, ob der Header sichtbar ist
                        If .ColumnHeaders(o).Width > 0 Then
                            If Not IsNull(Result(24)) Then
                                li.ListSubItems.Add , , Result(24)
                            Else
                                li.ListSubItems.Add , , ""
                            End If
                        End If
                        Exit For
                    End If
                Next o
                
                li.ListSubItems.Add , , Result(5)
                
                If Not IsNull(Result(25)) Then
                    li.ListSubItems.Add , , Result(25)
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                If Not IsNull(Result(6)) Then
                    li.ListSubItems.Add , , Result(6)
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                If Not IsNull(Result(7)) Then
                    li.ListSubItems.Add , , Result(7)
                Else
                    li.ListSubItems.Add , , ""
                End If
        
                
                If Result(12).Value Then
                    If Result(16).Value Then
                        li.ListSubItems.Add , , Result(12) & " + " & Result(13) & " + " & Result(14) & " + " & Result(15) & " + " & Result(16) & " = " & Result(12) + Result(13) + Result(14) + Result(15) + Result(16)
                    ElseIf Result(15).Value Then
                        li.ListSubItems.Add , , Result(12) & " + " & Result(13) & " + " & Result(14) & " + " & Result(15) & " = " & Result(12) + Result(13) + Result(14) + Result(15)
                    ElseIf Result(14).Value Then
                        li.ListSubItems.Add , , Result(12) & " + " & Result(13) & " + " & Result(14) & " = " & Result(12) + Result(13) + Result(14)
                    ElseIf Result(13).Value Then
                        li.ListSubItems.Add , , Result(12) & " + " & Result(13) & " = " & Result(12) + Result(13)
                    Else
                        li.ListSubItems.Add , , Result(12)
                    End If
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                If Not IsNull(Result(22)) Then
                    li.ListSubItems.Add , , Result(22)
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                If Not IsNull(Result(26)) Then
                    li.ListSubItems.Add , , Result(26)
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                If Not IsNull(Result(18)) Then
                    li.ListSubItems.Add , , Result(18)
                Else
                    li.ListSubItems.Add , , ""
                End If
                
                
                
        End Select
    End With
   
    Result.MoveNext
    Loop

    DBEngine.CommitTrans


    'alle aktiven Werkzeuge farbig markieren
If Startseite.cbWerkzeugart.Value <> "Sand" Then
    Dim lvwItem As ListItem
    Dim i As Integer
    
    For Each lvwItem In Startseite.ListView1.ListItems
        If lvwItem.SubItems(3) Like "Extruder*" Then
            lvwItem.ForeColor = 4245278
            For i = 1 To lvwItem.ListSubItems.Count
                lvwItem.ListSubItems(i).ForeColor = 4245278
            Next i
        End If
            
        If lvwItem.SubItems(11) <> "" Then
            lvwItem.ForeColor = 8388736
            For Z = 1 To lvwItem.ListSubItems.Count
                lvwItem.ListSubItems(Z).ForeColor = 8388736
            Next Z
        End If
    Next lvwItem
        
    Else
            Exit Sub
    End If
End If


''Die Summen der produzierten Meter fett machen
'Dim n As Integer, j As Integer
'Dim str As String, index As Integer
'
'' Loop-Schleife durch die gesamte ListView
'For n = 1 To Startseite.ListView1.ListItems.Count
'
'        str = Startseite.ListView1.ListItems(n).ListSubItems(8)
'
'        ' Position des = Zeichens finden
'        index = InStr(str, "=")
'
'        ' Wenn da eins ist, sollen die Zeichen davor nicht dick sein und das danach dick
'        If index > 0 Then
'            With Startseite.ListView1.ListItems(n).ListSubItems(8)
'                .Bold = True
'            End With
'        Else
'            Startseite.ListView1.ListItems(n).ListSubItems(8).Bold = True
'        End If
'Next n


wsp.Close
Set wsp = Nothing
Set db = Nothing
Set Result = Nothing
Set rs = Nothing


End Sub
