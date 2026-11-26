' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Auswertung
' Zweck       : Auswertungsdialog: Standzeiten je Material/Grund/Kavität.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.auswertung(), 02_software/src/ramex/web/rohre.py: GET
'                /rohre/auswertung
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Dim IsInitializing As Boolean

Private Sub cbGrund_Change()
    Call Chart.Datenimport
    Call Chart.Chartanzeige
End Sub

Private Sub cbGrund_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbGrund.DropDown
End Sub

Private Sub cbKavität_Change()
    Call Initilize.initilize_Auswertung2
End Sub

Private Sub cbKavität_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbKavität.DropDown
End Sub

Private Sub cbMaße_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbMaße.DropDown
End Sub

Private Sub cbMaterial_Change()
    Call Chart.Datenimport
    Call Chart.Chartanzeige
End Sub

Private Sub cbMaterial_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbMaterial.DropDown
End Sub

Private Sub cbSandstrahlung_Change()
    If Not IsInitializing Then
        Call Chart.Datenimport
        Call Chart.Chartanzeige
    End If
End Sub

Private Sub cbSandstrahlung_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Me.cbSandstrahlung.DropDown
End Sub

Private Sub checkAusreißer_Click()
    Call Chart.Check
    Call Chart.Chartanzeige
End Sub


Private Sub cmdAnzeigen_Click()
    Call Chart.Datenimport
    Call Chart.Chartanzeige
    Call Chart.Befüllung_cbMaterial
    Call Chart.Befüllung_cbGrund
End Sub

Private Sub cmdDetails_Click()
    AuswertungDetails.ListView1.ListItems.Clear
    Call Initilize.HeaderListView
    Call Chart.Datenimport
    AuswertungDetails.Show
End Sub

Private Sub lbInfo_Click()
    MsgBox "Ausreißer: Alle Werkzeuge, die vor Einsatz des Systems bereits vorhanden waren (Eingangsdatum: 27.02.2023)!", vbInformation
End Sub

Private Sub UserForm_Initialize()
    IsInitializing = True
    Call Initilize.initilize_Auswertung1
    Call Initilize.BildschirmgrößeFilter
    IsInitializing = False
End Sub
