' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : Tools
' Zweck       : (leer)
' Ersetzt durch: –
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Public Sub SetMaschinenstillstand()
'
'Maschinenstillstand.ListView1.ListItems.Clear
'Maschinenstillstand.ListView1.ColumnHeaders.Clear
'
'     Dim lngIndex As Long
'     lngIndex = 1
'     Dim intIndex As Integer
'     Dim objListItem As ListItem
'     With Maschinenstillstand.ListView1
'         .View = lvwReport
'         .FullRowSelect = True
'         .Gridlines = True
'         .LabelEdit = lvwManual
'         .MultiSelect = False
'         .ColumnHeaders.Add Text:="Extrudernummer", Width:=330, Alignment:=lvwColumnLeft
''         .ColumnHeaders.Add Text:="Wert_1", Width:=70, Alignment:=lvwColumnLeft
''         .ColumnHeaders.Add Text:="Wert_2", Width:=70, Alignment:=lvwColumnLeft
''         .ColumnHeaders.Add Text:="Wert_3", Width:=70, Alignment:=lvwColumnLeft+
'
'            Dim shp As Shape
'
'            'Loop durch alle Maschinenelemente
'            For Each shp In ActiveSheet.Shapes
'
'                If Left(shp.Name, 2) = "EX" And Right(shp.Name, 1) <> "T" And Right(shp.Name, 3) <> "BSP" Then
'
'                'If Left(shp.Name, 2) = "EX" Then
'                    Set objListItem = .ListItems.Add(CStr(lngIndex), Text:=CStr(shp.Name))
'                    lngIndex = lngIndex + 1
'
'                End If
'
'            Next shp
'
'     End With
'
'     Maschinenstillstand.Show
'End Sub
