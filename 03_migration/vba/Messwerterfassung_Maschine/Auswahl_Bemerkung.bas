' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Auswahl_Bemerkung
' Zweck       : Dialog: Grund der Erststückprüfung (ESP).
' Ersetzt durch: 02_software/src/ramex/messplatz.py: Entscheidung.esp_kommentar,
'                02_software/src/ramex/messwerterfassung.py: SpcRepo.kommentare_esp()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit
Private Sub BT_Abbrechen_Click()
Abbruch = True
Unload Me
End Sub
Private Sub BT_1_Click()

If Left(Auswahl_Bemerkung.LA_1.Caption, 5) = "Bitte" Then
    Remark_ESP = Tabelle6.Cells(2, 8).Value
Else
    Remark_Zeit = Tabelle6.Cells(2, 7).Value
End If

Unload Me
End Sub
Private Sub BT_2_Click()

If Left(Auswahl_Bemerkung.LA_1.Caption, 5) = "Bitte" Then
    Remark_ESP = Tabelle6.Cells(3, 8).Value
Else
    Remark_Zeit = Tabelle6.Cells(3, 7).Value
End If

Unload Me
End Sub
Private Sub BT_3_Click()

If Left(Auswahl_Bemerkung.LA_1.Caption, 5) = "Bitte" Then
    Remark_ESP = Tabelle6.Cells(4, 8).Value
Else
    Remark_Zeit = Tabelle6.Cells(4, 7).Value
End If

Unload Me
End Sub
Private Sub BT_4_Click()

If Left(Auswahl_Bemerkung.LA_1.Caption, 5) = "Bitte" Then
    Remark_ESP = Tabelle6.Cells(5, 8).Value
Else
    Remark_Zeit = Tabelle6.Cells(5, 7).Value
End If

Unload Me
End Sub
Private Sub BT_5_Click()

If Left(Auswahl_Bemerkung.LA_1.Caption, 5) = "Bitte" Then
    Remark_ESP = Tabelle6.Cells(6, 8).Value
Else
    Remark_Zeit = Tabelle6.Cells(6, 7).Value
End If

Unload Me
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
If CloseMode = 0 Then
    'Verhindert das schliessen
    Cancel = True
    MsgBox "Dies ist nicht erlaubt.", vbOKOnly + vbInformation, "Error."
    'Unload Me
End If
End Sub
