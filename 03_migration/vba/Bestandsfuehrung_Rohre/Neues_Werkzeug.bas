' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Neues_Werkzeug
' Zweck       : Dialog: neuen Satz/Rohrtyp anlegen.
' Ersetzt durch: 02_software/src/ramex/web/rohre.py: GET/POST /rohre/neu
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub ComboBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox1.DropDown
End Sub

Private Sub ComboBox2_Change()
    Call Initilize.Werkzeugmaße
End Sub

Private Sub ComboBox2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox2.DropDown
End Sub

Private Sub ComboBox3_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.ComboBox3.DropDown
End Sub

Private Sub CommandButton1_Click()
    Call anlegen.Database_write
    Startseite.ListView1.ListItems.Clear
    Call Database.load_list
    Call Initilize.UpdateLabel
    Unload Neues_Werkzeug
End Sub


Private Sub OptionButton2_Click()
    Call Initilize.OptionButton2_10
End Sub

Private Sub UserForm_Initialize()
    Call Initilize.initilize2
    Call Initilize.BildschirmgrößeFilter
End Sub
