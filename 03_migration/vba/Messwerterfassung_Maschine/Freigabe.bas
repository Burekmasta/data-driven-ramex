' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Freigabe
' Zweck       : Dialog: Freigabe nach n.i.O. mit Maßnahme.
' Ersetzt durch: 02_software/src/ramex/messplatz.py: Entscheidung (Freigabe auf der Prüfseite)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton3_Click()
Abbruch = True
Unload Me
End Sub
Private Sub CommandButton4_Click()

Dim komment As String
Dim myAuswahl As Boolean

myAuswahl = False

If Me.OptionButton1 = True Then
    komment = "Parameterkorrektur"
    myAuswahl = True
End If

If Me.OptionButton2 = True Then
    komment = "Werkzeugwechsel"
    myAuswahl = True
End If

If Me.OptionButton3 = True Then
    komment = "Maschineninstandhaltung"
    myAuswahl = True
End If

If Me.OptionButton4 = True Then
    komment = "Wiederholmessung"
    myAuswahl = True
End If


If myAuswahl = False Then
    MsgBox ("Bitte Maßnahme auswählen.")
    Exit Sub
End If

Call DB_Nio_Bemerkung_Update(komment)

'Email an 2KFQ IO
Call Email.sendmail_IO(komment, Tabelle6.Cells(3, 2), Tabelle6.Cells(5, 2), Tabelle6.Cells(4, 2))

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
