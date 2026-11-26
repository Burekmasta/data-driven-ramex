' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Chart
' Zweck       : Diagramme der Auswertung.
' Ersetzt durch: 02_software/src/ramex/web/templates/rohre_auswertung.html
' Status      : teilweise übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/web/templates/rohre_auswertung.html
Sub Chartanzeige()

    'Export des Charts
    Set CurrentChart = Sheets("Auswertung").ChartObjects(1).Chart
    
    Fname = ThisWorkbook.Path & "\Auswertung.gif"
    
    CurrentChart.Export Filename:=Fname, FilterName:="GIF"
    
    
    'Aufrufen des Charts
    Dim Path As String
    
    Path = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Auswertung.gif"
    
    Auswertung.Image1.Picture = LoadPicture(Path)
    
End Sub

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.auswertung()
Sub Datenimport()
    
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim Select_Befehl As String
    Dim xlBook As Workbook
    Dim xlSheet As Worksheet
    Dim recCount As Long
    
    Set xlBook = ActiveWorkbook
    Set xlSheet = xlBook.Worksheets("Auswertung")
    
    'Löschen der alten Einträge
    xlSheet.Range("J1:J1000").ClearContents
    xlSheet.Range("I1:I1000").ClearContents
       
    ' Überprüfen Sie, ob die ComboBoxen Werte enthalten
    If Auswertung.cbKavität = "" Or Auswertung.cbMaße = "" Then
        MsgBox "Bitte füllen Sie beide ComboBoxen aus.", vbCritical
        Exit Sub
    Else
    
        Set wsp = DBEngine(0)
         
            
        dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
        
        Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
         
        DBEngine.BeginTrans
            
        If Auswertung.cbMaterial.Value = "" Then
            Select_Befehl = "SELECT * FROM Tabelle1 WHERE Werkzeuggröße= '" & Auswertung.cbKavität & "' AND Werkzeugart = '" & "Rohr" & "' AND Zustand = '" & "entsorgt" & "' AND Maße = '" & Auswertung.cbMaße & "'"
        Else
            Select_Befehl = "SELECT * FROM Tabelle1 WHERE Werkzeuggröße= '" & Auswertung.cbKavität & "' AND Werkzeugart = '" & "Rohr" & "' AND Zustand = '" & "entsorgt" & "' AND Maße = '" & Auswertung.cbMaße & "' AND Material = '" & Auswertung.cbMaterial & "'"
        End If
        
        If Auswertung.cbGrund.Value <> "" Then
            Select_Befehl = Select_Befehl & " AND Entsorgungsgrund = '" & Auswertung.cbGrund & "'"
        End If
        
        If Select_Befehl <> "" Then
         
            Set rs = db.OpenRecordset(Select_Befehl, dbOpenDynaset)
            
            ' Überprüfen Sie, ob der Recordset leer ist
            If rs.EOF And rs.BOF Then
                MsgBox "Keine Daten gefunden, die den eingegebenen Kriterien entsprechen.", vbCritical
                Exit Sub
            End If
            
            Do While Not rs.EOF
                Select Case Auswertung.cbSandstrahlung.Value
                Case 1
                    xlSheet.Range("J" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(12)
                    xlSheet.Range("I" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(2)
                Case 2
                    xlSheet.Range("J" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(13)
                Case 3
                    xlSheet.Range("J" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(14)
                Case 4
                    xlSheet.Range("J" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(15)
                Case 5
                    xlSheet.Range("J" & xlSheet.Rows.Count).End(xlUp).Offset(1, 0).Value = rs(16)
                End Select
                
                'Befüllung der ListView in AuswertungDetails
                With AuswertungDetails.ListView1
                    .ColumnHeaders.Clear
                    .View = lvwReport
                    .Gridlines = True
                    .FullRowSelect = True
                    
                    Dim columnWidth As Integer
                    columnWidth = .Width / 13
                    
                    .ColumnHeaders.Add , , "Bezeichnung", columnWidth
                    .ColumnHeaders.Add , , "Eingangsdatum", columnWidth
                    .ColumnHeaders.Add , , "Entsorgungsdatum", columnWidth
                    .ColumnHeaders.Add , , "Entsorgungsgrund", columnWidth * 1.5
                    .ColumnHeaders.Add , , "Anzahl Sandstrahlungen", columnWidth
                    .ColumnHeaders.Add , , "Strahlungsdatum", columnWidth
                    .ColumnHeaders.Add , , "Einbau", columnWidth
                    .ColumnHeaders.Add , , "Ausbau", columnWidth
                    .ColumnHeaders.Add , , "Produzierte Meter", columnWidth * 1.5
                    .ColumnHeaders.Add , , "Auftragsnummer", columnWidth
                    .ColumnHeaders.Add , , "Material", columnWidth
                    .ColumnHeaders.Add , , "Bemerkung", columnWidth
                    
                
                    Set li = .ListItems.Add(, , rs(1))
                    li.ListSubItems.Add , , rs(2)
                    Dim f As Integer
                    
                    For Each item In AuswertungDetails.ListView1.ListItems
                        If rs(2) = "27.02.2023" Then
                            item.ForeColor = RGB(255, 0, 0)
                                For f = 1 To item.ListSubItems.Count
                                    item.ListSubItems(f).ForeColor = RGB(255, 0, 0)
                                Next f
                        End If
                    Next item
                    
                    
                    Dim p As Integer
                    Dim header As String
                    Dim o As Integer
                    
                    ' Durchlaufen Sie alle Spalten und suchen Sie nach dem Header "Entsorgungsdatum"
                    For p = 1 To .ColumnHeaders.Count
                        header = .ColumnHeaders(p).Text
                        If header = "Entsorgungsdatum" Then
                            ' Überprüfen Sie, ob der Header sichtbar ist
                            If .ColumnHeaders(p).Width > 0 Then
                                If Not IsNull(rs(21)) Then
                                    li.ListSubItems.Add , , rs(21)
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
                                If Not IsNull(rs(24)) Then
                                    li.ListSubItems.Add , , rs(24)
                                Else
                                    li.ListSubItems.Add , , ""
                                End If
                            End If
                            Exit For
                        End If
                    Next o
                    
                    li.ListSubItems.Add , , rs(5)
                    
                    If Not IsNull(rs(25)) Then
                        li.ListSubItems.Add , , rs(25)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                    
                    If Not IsNull(rs(6)) Then
                        li.ListSubItems.Add , , rs(6)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                    
                    If Not IsNull(rs(7)) Then
                        li.ListSubItems.Add , , rs(7)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
            
                    
                    If rs(12).Value Then
                        If rs(16).Value Then
                            li.ListSubItems.Add , , rs(12) & " + " & rs(13) & " + " & rs(14) & " + " & rs(15) & " + " & rs(16) & " = " & rs(12) + rs(13) + rs(14) + rs(15) + rs(16)
                        ElseIf rs(15).Value Then
                            li.ListSubItems.Add , , rs(12) & " + " & rs(13) & " + " & rs(14) & " + " & rs(15) & " = " & rs(12) + rs(13) + rs(14) + rs(15)
                        ElseIf rs(14).Value Then
                            li.ListSubItems.Add , , rs(12) & " + " & rs(13) & " + " & rs(14) & " = " & rs(12) + rs(13) + rs(14)
                        ElseIf rs(13).Value Then
                            li.ListSubItems.Add , , rs(12) & " + " & rs(13) & " = " & rs(12) + rs(13)
                        Else
                            li.ListSubItems.Add , , rs(12)
                        End If
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                    
                    If Not IsNull(rs(22)) Then
                        li.ListSubItems.Add , , rs(22)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                    
                    If Not IsNull(rs(26)) Then
                        li.ListSubItems.Add , , rs(26)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                    
                    If Not IsNull(rs(18)) Then
                        li.ListSubItems.Add , , rs(18)
                    Else
                        li.ListSubItems.Add , , ""
                    End If
                            
                End With
                
                
                rs.MoveNext
            Loop
    
            DBEngine.CommitTrans
            
            With Auswertung
                'Eintragen des Mittelwerts, Median und Standardabweichung in die Labels
                If xlSheet.Range("L2").Value = "0,00" Then
                    .lbMW.Caption = "0"
                Else
                    .lbMW.Caption = xlSheet.Range("L2") & " m"
                End If
                
                If xlSheet.Range("L3").Value = "0" Then
                    .lbMW.Caption = "0"
                Else
                    .lbMD.Caption = xlSheet.Range("L3") & " m"
                End If
                
                If xlSheet.Range("L4").Value = "0,00" Then
                    .lbMW.Caption = "0"
                Else
                    .lbSA.Caption = xlSheet.Range("L4") & " m"
                End If
                
                'Anzahl Daten
                Set rng = xlSheet.Range("J1:J" & xlSheet.Cells(xlSheet.Rows.Count, "J").End(xlUp).Row)
                Count = Application.WorksheetFunction.CountA(rng)
                Auswertung.lbAnzahlDaten.Caption = Count
                
                'Sichtbar machen
                .lbMW.Visible = True
                .lbMD.Visible = True
                .lbSA.Visible = True
                .lbAnzahlDaten.Visible = True
                .cbSandstrahlung.Visible = True
                .lbSandstrahlung.Visible = True
                .cbGrund.Visible = True
                .lbGrund.Visible = True
                .checkAusreißer.Visible = True
                .lbInfo.Visible = True
                .lbMaterial.Visible = True
                .cbMaterial.Visible = True
                .cmdDetails.Visible = True
            End With
            
            AuswertungDetails.lbMaßWert.Caption = Auswertung.cbMaße.Value
            AuswertungDetails.lbMedianWert.Caption = Auswertung.lbMD.Caption
        End If
    End If
    
    
    wsp.Close
    Set wsp = Nothing
    Set db = Nothing
    Set Result = Nothing
    Set rs = Nothing
   
End Sub

Sub Befüllung_cbMaterial()
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim query As String
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    query = "SELECT Material FROM Tabelle1 WHERE Maße = '" & Auswertung.cbMaße.Value & "' AND Zustand = 'entsorgt'"
    
    If query <> "" Then
        Auswertung.cbMaterial.Clear
        Set rs = db.OpenRecordset(query, dbOpenDynaset)
        
        If rs.BOF And rs.EOF Then
            
        Else
            ' Erstellen Sie eine neue Sammlung
            Dim coll As New Collection
            
            ' Versuchen Sie, jedes Element zur Sammlung hinzuzufügen
            On Error Resume Next
            Do While Not rs.EOF
                If Not IsNull(rs.Fields("Material").Value) Then
                    coll.Add rs.Fields("Material").Value, CStr(rs.Fields("Material").Value)
                End If
                rs.MoveNext
            Loop
            On Error GoTo 0
            
            ' Fügen Sie die eindeutigen Elemente zur ComboBox hinzu
            Dim item As Variant
            For Each item In coll
                Auswertung.cbMaterial.AddItem item
            Next item
        End If
    
    rs.Close
    Set rs = Nothing
    
    End If
End Sub

Sub Check()

    Dim xlSheet As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim median As Double
    Dim dateCell As Range
    Dim valueCell As Range
    
    Set xlSheet = ActiveWorkbook.Worksheets("Auswertung")
    Set rng = xlSheet.Range("J1:J" & xlSheet.Cells(xlSheet.Rows.Count, "J").End(xlUp).Row)
    
    median = xlSheet.Range("L3").Value
    
    ' Wenn die Checkbox ausgewählt ist
    If Auswertung.checkAusreißer.Value = True Then
        For Each cell In rng
            Set dateCell = xlSheet.Cells(cell.Row, "I")
            Set valueCell = xlSheet.Cells(cell.Row, "J")
            
'            ' Wenn der Zellwert mehr als 30% vom Median abweicht
'            If Abs(cell.Value - median) / median > 0.3 Then
'                cell.ClearContents
'                dateCell.ClearContents
'            End If
            
            ' Wenn der Wert in Spalte I 27.02.2023 ist
            If dateCell.Value = DateValue("27.02.2023") Then
                dateCell.ClearContents
                cell.ClearContents
            End If
            
            With Auswertung
                'Eintragen des Mittelwerts, Median und Standardabweichung in die Labels
                .lbMW.Caption = xlSheet.Range("L2") & " m"
                .lbMD.Caption = xlSheet.Range("L3") & " m"
                .lbSA.Caption = xlSheet.Range("L4") & " m"
                
                'Anzahl Daten
                Set rng = xlSheet.Range("J1:J" & xlSheet.Cells(xlSheet.Rows.Count, "J").End(xlUp).Row)
                Count = Application.WorksheetFunction.CountA(rng)
                Auswertung.lbAnzahlDaten.Caption = Count
            End With
            
        Next cell
    Else
        Datenimport
    End If
    
End Sub



Sub Befüllung_cbGrund()
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim query As String
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    query = "SELECT Entsorgungsgrund FROM Tabelle1 WHERE Maße = '" & Auswertung.cbMaße.Value & "' AND Zustand = 'entsorgt'"
    
    If query <> "" Then
        Auswertung.cbGrund.Clear
        Set rs = db.OpenRecordset(query, dbOpenDynaset)
        
        If rs.BOF And rs.EOF Then
            
        Else
            ' Erstellen Sie eine neue Sammlung
            Dim coll As New Collection
            
            ' Versuchen Sie, jedes Element zur Sammlung hinzuzufügen
            On Error Resume Next
            Do While Not rs.EOF
                If Not IsNull(rs.Fields("Entsorgungsgrund").Value) Then
                    coll.Add rs.Fields("Entsorgungsgrund").Value, CStr(rs.Fields("Entsorgungsgrund").Value)
                End If
                rs.MoveNext
            Loop
            On Error GoTo 0
            
            ' Fügen Sie die eindeutigen Elemente zur ComboBox hinzu
            Dim item As Variant
            For Each item In coll
                Auswertung.cbGrund.AddItem item
            Next item
        End If
    
    rs.Close
    Set rs = Nothing
    
    End If
End Sub
