' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Bearbeiten
' Zweck       : Dialog: Aktion für einen Satz (einbauen, ausbauen, strahlen, entsorgen …).
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.aktion(), 02_software/src/ramex/web/rohre.py: POST
'                /rohre/<Satz>/aktion
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmdDataViewer_Click()
    'AN in die Zwischenablage kopieren
    Dim DataObj As Object
    Set DataObj = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    DataObj.SetText Me.lbANWert.Caption
    DataObj.PutInClipboard
    Set DataObj = Nothing
    
    Unload Bearbeiten
    Unload Startseite
    
    'DataViewer öffnen
    Dim strPath As String
    strPath = "K:\QS\2KFQ\Q-Tools\DataViewer.xlsm"
    Workbooks.Open strPath
End Sub

Private Sub ComboBox1_Change()
    Call Initilize.cbVisible
End Sub

Private Sub ComboBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox1.DropDown
End Sub

Private Sub ComboBox2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox2.DropDown
End Sub

Private Sub CommandButton1_Click()
    Call Update.update_access
    Startseite.ListView1.ListItems.Clear
    Call Database.load_list
End Sub


Private Sub CommandButton2_Click()
    Unload Me
    Passwort.Show
End Sub



Private Sub UserForm_Initialize()

    With Startseite.ListView1.selectedItem
        TextBox1.Value = .SubItems(11)
        
        If .SubItems(9) <> "" Then
'            lbAN.Visible = True
'            lbANWert.Visible = True
            lbANWert.Caption = .SubItems(9)
            cmdDataViewer.Visible = True
            
        Else
            lbAN.Visible = False
            lbANWert.Visible = False
            cmdDataViewer.Visible = False
        End If
    End With
    
    ComboBox2.Visible = False
    Label4.Visible = False
    
    tbAuftrag.Visible = False
    lbAuftrag.Visible = False
    
    lbMaterial.Visible = False
    tbMaterial.Visible = False
    
    
'    Call Initilize.Bildschirmgröße4
    
    Label3.Caption = Startseite.ListView1.selectedItem.Text
    Label6.Caption = Startseite.ListView1.selectedItem.SubItems(2)
    Label7.Caption = Startseite.ListView1.selectedItem.SubItems(4)
    
    Call Initilize.Initilize_cbBearbeiten
End Sub
