' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Startseite
' Zweck       : Liste aller Sätze mit Filter, Doppelklick zum Bearbeiten.
' Ersetzt durch: 02_software/src/ramex/web/rohre.py: GET /rohre
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

#If VBA7 Then
    Private Declare PtrSafe Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
#Else
    Private Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
#End If
Private Sub CheckBox1_Click()
    Me.ListView1.ListItems.Clear
End Sub

Private Sub cbErl_Click()
    Call Verbesserung_anlegen.anlegen
End Sub

Private Sub cbWerkzeugart_Change()
    Select Case Me.cbWerkzeugart.Value
        Case "Sand"
            Me.lbWerkzeugkavität.Visible = False
            Me.ComboBox1.Visible = False
        
        Case Else
            Me.lbWerkzeugkavität.Visible = True
            Me.ComboBox1.Visible = True
    End Select
End Sub

Private Sub cbWerkzeugart_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbWerkzeugart.DropDown
End Sub

Private Sub cmdHilfe_Click()
    Hilfe.Show
End Sub

Private Sub cmdVerbesserung_Click()
    StartVerbesserung.Show
End Sub

Private Sub ComboBox1_Change()
    If Startseite.ComboBox1.Value = True Then
        Filter.cbMaße.Visible = False
        Filter.checkMaße.Visible = False
    Else
        Filter.cbMaße.Visible = False
        Filter.checkMaße.Visible = True
    End If
End Sub


Private Sub ComboBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox1.DropDown
End Sub

Private Sub CommandButton1_Click()
    ListView1.ListItems.Clear
    Call Initilize.HeaderListView
    Call Database.load_list
    Call Initilize.UpdateLabel

    With Startseite.ListView1
        .Sorted = False
        .SortKey = 0
        .SortOrder = lvwAscending
        .Sorted = True
    End With
    
    With Startseite
        .Label2.Caption = "Anzahl Sätze: "
    End With
    
    Me.cbErl.Visible = False
End Sub

Private Sub CommandButton2_Click()
    Neues_Werkzeug.Show
End Sub

Private Sub CommandButton3_Click()
    Filter.Show
End Sub


Private Sub CommandButton4_Click()
    Auswertung.Show
End Sub

Private Sub ListView1_DblClick()
    Call Doppelklick.listview_dblclick
End Sub


Private Sub UserForm_Initialize()
    Call Initilize.initilize1
    Call Initilize.Bildschirmgröße2
    
    ' Computername abrufen
    Dim computerName As String
    computerName = Environ("COMPUTERNAME")
    
    ' Überprüfen, ob der Computername dem gewünschten Gerätenamen entspricht
    If StrComp(computerName, "BIETB0040", vbTextCompare) = 0 Then
        With Me.ListView1
            .Height = Me.Height * 0.65
            .Width = Me.Width * 0.97
            .Left = (Me.Width - .Width) / 2 - 5
            .Appearance = cc3D
        End With
        
    ElseIf StrComp(computerName, "BIENB0175", vbTextCompare) = 0 Then
        With Me.ListView1
            .Height = Me.Height * 0.7
            .Width = Me.Width * 0.95
            .Left = (Me.Width - .Width) / 2
            .Appearance = cc3D
        End With
        
    Else
        With Me.ListView1
            .Height = Me.Height * 0.75
            .Width = Me.Width * 0.95
            .Left = (Me.Width - .Width) / 2
            .Appearance = cc3D
        End With
    End If
    
    Label2.Caption = "Anzahl Sätze: "
    Label3.Caption = "0"
    Label2.Top = ListView1.Top + ListView1.Height + 1
    Label3.Top = ListView1.Top + ListView1.Height + 1
    Label4.Caption = "0"
    Label4.Top = ListView1.Top + ListView1.Height + 1
    Label5.Top = ListView1.Top + ListView1.Height + 1

    Me.cbErl.Visible = False

End Sub
