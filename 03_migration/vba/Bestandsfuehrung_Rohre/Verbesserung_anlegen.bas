' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Verbesserung_anlegen
' Zweck       : Verbesserungsvorschlag speichern.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Sub anlegen()
    
    With Startseite.ListView1
        .ListItems.Clear

        Dim columnWidth As Integer
        columnWidth = .Width / 3
        
        .ColumnHeaders.Clear
        
        .ColumnHeaders.Add , , "Thema", columnWidth / 3.5
        .ColumnHeaders.Add , , "Verbesserungsvorschlag", columnWidth * 2
        .ColumnHeaders.Add , , "Prio", columnWidth / 4
        .ColumnHeaders.Add , , "Status", columnWidth / 4
        .ColumnHeaders.Add , , "Datum", columnWidth / 4
        
    
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim Select_Befehl As String

    If Startseite.cbErl.Value = True Then
        Select_Befehl = "SELECT * FROM Tabelle1 WHERE Status = '" & "100" & "'"
    Else
        Select_Befehl = "SELECT * FROM Tabelle1 WHERE Status <> '" & "100" & "'"
    End If
    
    Set wsp = DBEngine(0)
     
        
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Verbesserungsvorschläge\Verbesserungsvorschläge.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
 

    DBEngine.BeginTrans
    
    Set Result = db.OpenRecordset(Select_Befehl, dbOpenDynaset)

    Do While Not Result.EOF
    
    Set li = .ListItems.Add(, , Result(5))
                li.ListSubItems.Add , , Result(1)
                li.ListSubItems.Add , , Result(2)
                
            If Result(3).Value Then
                li.ListSubItems.Add , , Result(3)
            Else
                li.ListSubItems.Add , , "0"
            End If
            
            If Result(4).Value Then
                li.ListSubItems.Add , , Result(4)
            End If
    
    Result.MoveNext
    Loop

    DBEngine.CommitTrans
    
    
    wsp.Close
    Set wsp = Nothing
    Set db = Nothing
    Set Result = Nothing
    Set rs = Nothing
    
    
    

    Dim lvwItem As ListItem
    Dim i As Integer
    
    For Each lvwItem In Startseite.ListView1.ListItems
        If lvwItem.SubItems(2) = 1 Then
            
            If lvwItem.SubItems(3) = "100" Then
                lvwItem.ForeColor = RGB(192, 192, 192)
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = RGB(192, 192, 192)
                Next i
            
            Else
                lvwItem.ForeColor = RGB(255, 0, 0)
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = RGB(255, 0, 0)
                Next i
            
            End If
            
        ElseIf lvwItem.SubItems(2) = 2 Then
            
            If lvwItem.SubItems(3) = "100" Then
                lvwItem.ForeColor = RGB(192, 192, 192)
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = RGB(192, 192, 192)
                Next i
                
            Else
                lvwItem.ForeColor = RGB(255, 165, 0)
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = RGB(255, 165, 0)
                Next i
            End If
            
        ElseIf lvwItem.SubItems(2) = 3 Then
        
            If lvwItem.SubItems(3) = "100" Then
                lvwItem.ForeColor = RGB(192, 192, 192)
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = RGB(192, 192, 192)
                Next i
                
            Else
                lvwItem.ForeColor = 4245278
                For i = 1 To lvwItem.ListSubItems.Count
                    lvwItem.ListSubItems(i).ForeColor = 4245278
                Next i
                
            End If
            
        End If
        

    Next lvwItem
    
    
    .Sorted = False
    .SortKey = 2
    .SortOrder = lvwAscending
    .Sorted = True
    
    End With
    
    With Startseite
        .Label2.Caption = "Verbesserungsvorschläge: "
        If .ListView1.ListItems.Count = 0 Then
            .Label3.Caption = "0"
        Else
            .Label3.Caption = .ListView1.ListItems.Count
        End If
    End With
    
    
End Sub
