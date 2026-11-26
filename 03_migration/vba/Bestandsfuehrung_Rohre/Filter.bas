' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Filter
' Zweck       : Filterdialog (aktiv, Kardex, verworfen, Maße).
' Ersetzt durch: 02_software/src/ramex/web/rohre.py: GET /rohre?zustand=…
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Hier wird der Filter aufgerufen

Private Sub cbKardex_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbKardex.DropDown
End Sub

Private Sub cbMaße_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbMaße.DropDown
End Sub



Private Sub checkMaße_Click()
    If checkMaße.Value = True Then
        Me.cbKardex.Value = False
        Me.cbMaße.Visible = True
        Me.obAktive.Value = False
        
    Else
        Me.cbMaße.Visible = False
    End If
End Sub

Private Sub cmdFiltern_Click()
    With Startseite.ListView1
        .ListItems.Clear
        .ColumnHeaders.Clear
        Dim columnWidth As Integer
        columnWidth = .Width / 13
    
        .ColumnHeaders.Add , , "Bezeichnung", columnWidth * 1
        .ColumnHeaders.Add , , "Eingangsdatum", columnWidth * 0.9
        .ColumnHeaders.Add , , "Zustand", columnWidth * 0.8
        .ColumnHeaders.Add , , "Ort", columnWidth * 1.2
        
        If Me.obVerworfene.Value = True Then
            .ColumnHeaders.Add , , "Entsorgungsdatum", columnWidth
            .ColumnHeaders.Add , , "Entsorgungsgrund", columnWidth
        End If
        
        .ColumnHeaders.Add , , "Anzahl Sandstrahlungen", columnWidth * 0.75
        .ColumnHeaders.Add , , "Strahlungsdatum", columnWidth
        .ColumnHeaders.Add , , "Einbau", columnWidth
        .ColumnHeaders.Add , , "Ausbau", columnWidth
        .ColumnHeaders.Add , , "Produzierte Meter", columnWidth
        .ColumnHeaders.Add , , "Auftragsnummer", columnWidth
        .ColumnHeaders.Add , , "Material", columnWidth * 0.6
        .ColumnHeaders.Add , , "Bemerkung", columnWidth * 3
        
        
        
    End With
    Call Database.load_list
    Call Initilize.UpdateLabel
    Unload Filter
    
    With Startseite
        .Label2.Caption = "Anzahl Sätze: "
    End With
End Sub

Private Sub obAktive_Click()
    Me.cbMaße.Visible = False
    Me.cbKardex.Visible = False
    Me.checkMaße.Value = False
End Sub

Private Sub obKardex_Click()
    Me.cbKardex.Visible = True
    Me.cbMaße.Visible = False
    Me.checkMaße.Value = False
End Sub



Private Sub obVerworfene_Click()
    Me.cbMaße.Visible = False
    Me.cbKardex.Visible = False
End Sub

Private Sub UserForm_Initialize()
    Call Initilize.OptionButton2_10
    Call Initilize.BildschirmgrößeFilter
    Me.cbMaße.Visible = False
    Me.cbKardex.Visible = False
    
    
End Sub
