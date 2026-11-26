' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Auswahlbox
' Zweck       : Auswahlliste (Teilenummer).
' Ersetzt durch: 02_software/src/ramex/web/templates/messung_auftrag.html (Auswahlliste im Browser)
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub ListBox1_Click()
Auftrag.TB_TL.text = ListBox1.text
Unload Me
End Sub
Private Sub TB_1_Change()

Dim Anfangsbuchstabe As String
Dim Eingabe As String
 
Anfangsbuchstabe = Left(TB_1.Value, 1)
Eingabe = TB_1.text

If Eingabe = "" Then
ListBox1.Clear
    For i = 0 To UBound(TL_array, 2)
        With Auswahlbox.ListBox1
            .AddItem
            .List(.ListCount - 1, 0) = (TL_array(0, i))
            .List(.ListCount - 1, 1) = (TL_array(1, i))
            .List(.ListCount - 1, 2) = (TL_array(2, i))
        End With
    Next i
Else
ListBox1.Clear
    For i = 0 To UBound(TL_array, 2)
        If InStr(UCase(TL_array(0, i)), UCase(Eingabe)) > 0 Then
            With Auswahlbox.ListBox1
                .AddItem
                .List(.ListCount - 1, 0) = (TL_array(0, i))
                .List(.ListCount - 1, 1) = (TL_array(1, i))
                .List(.ListCount - 1, 2) = (TL_array(2, i))
            End With
        End If
    Next i
End If

End Sub
