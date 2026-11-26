' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Chargenerfassung
' Zweck       : Dialog: Charge zum Auftrag erfassen.
' Ersetzt durch: 02_software/src/ramex/messplatz.py: auftrag_starten(charge=…)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()

Dim Auftragsnummer As String
Dim myCharge As String
Dim Teilenummer As String
Dim Maschine As String
Dim nLen As Integer

Auftragsnummer = Tabelle6.Cells(4, 2).Value
Maschine = Tabelle6.Cells(5, 2).Value
Teilenummer = Tabelle6.Cells(6, 2).Value
myCharge = Me.TB_Stabnummer.Value

'Stabnummer Check
myCharge = Replace(myCharge, " ", "")
myCharge = UCase(myCharge)
nLen = Len(myCharge)

If Auftragsnummer = "Completed" Then
    MsgBox "Ungültige Auftragsnummer!"
    Exit Sub
End If



If Me.Caption = "Stabnummer" Then
    'Dichtkegel
    If nLen <> 7 Then
        If MsgBox(Prompt:="Die Stabnummer entspricht nicht der Standartlänge!" & vbNewLine & "Sind Sie sicher das die Stabnummer *" & myCharge & "* korrekt ist.", _
            Buttons:=vbQuestion + vbYesNo) = vbNo Then
            Exit Sub
        End If
    End If
    
    'INSERT
    Call DB_Schnittstelle.DkStabnummer(Auftragsnummer, myCharge, Maschine)
    
    Tabelle1.Cells(2, 14).Value = "Stabnummer :"
    Tabelle1.Cells(2, 15).Value = myCharge
Else
    'Farbmarkierung
    
    'INSERT
    Call DB_Schnittstelle.DB_FarbCharge(Auftragsnummer, myCharge, Maschine, Teilenummer)

    Tabelle1.Cells(2, 14).Value = ""
    Tabelle1.Cells(2, 15).Value = ""
    
End If
 
Unload Me

End Sub

Private Sub CommandButton2_Click()

Unload Me

End Sub
