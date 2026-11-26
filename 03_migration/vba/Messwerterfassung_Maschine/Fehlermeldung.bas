' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Fehlermeldung
' Zweck       : Dialog: Toleranzverletzung – Prozesssperre ja/nein.
' Ersetzt durch: 02_software/src/ramex/messplatz.py: Entscheidung
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CB_1_Click()

If Tabelle6.Cells(11, 5).Value = 0 Then 'Geimeinsames Zeitintervall ESP/ZP
    If Me.Image1.BackColor = RGB(255, 0, 0) Then 'ROT
        'Kommentar Datenbank eintrag
        Call DB_NIO_Gesperrt
        
        'Email an 2KFQ NIO
        Call Email.sendmail_NIO(extBox1.text, Tabelle6.Cells(3, 2), Tabelle6.Cells(5, 2), Tabelle6.Cells(4, 2))
          
        'Infotext
        MsgBox "! Korrektur !" & vbNewLine & "" _
        & "Prozesskorrektur an der Maschine durchführen und durch i.O.-Messung bestätigen, anschließend ist der Prozess wieder freigegeben. Die Qualitätssicherung wurde per E-Mail informiert."
           
    End If
End If


'RAM-Ex Eingriffsgrenzen
If Me.Image1.BackColor = RGB(255, 255, 0) And InStr(Me.Label1.Caption, "(RAM)") >= 1 Then 'GELB
               
    'Email an 2KFQ NIO
    Call Email.sendmail_RAM(TextBox1.text, Tabelle6.Cells(3, 2), Tabelle6.Cells(5, 2), Tabelle6.Cells(4, 2))
          
End If

Unload Me

End Sub

Private Sub CB_2_Click()

'Schliessen und Werte löschen
Call werte_löschen

'Speichern
Application.DisplayAlerts = False
Dim dateipfad As String
dateipfad = Application.ActiveWorkbook.Path + "\" + Application.ActiveWorkbook.Name
ActiveWorkbook.SaveAs Filename:=dateipfad

'Wiederholparameter
Abbruch = True
Unload Me

End Sub

Private Sub CB_3_Click()
Abbruch = True
Unload Me
End Sub

Private Sub CommandButton1_Click()
Unload Me
Abbruch = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
If CloseMode = 0 Then
    'Verhindert das schliessen
    Cancel = True
    MsgBox "Dies ist nicht erlaubt.", vbOKOnly + vbInformation, "Error."
    'Unload Me
End If
End Sub
