' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Einstellungen
' Zweck       : Einstellungen je Maschine (Kommentar ESP, Zeitstempel, LK senden …).
' Ersetzt durch: 02_software/src/ramex/stammdaten.py: AnlageInfo.mw_* (Stammdaten im Browser)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CheckBox1_Click()

If CheckBox1.Value = True Then
    TB_Maschine.Enabled = False
Else
    TB_Maschine.Enabled = True
End If

End Sub
Private Sub CommandButton1_Click()

'Maschiennummer
If CheckBox1.Value = True Then
    Tabelle6.Cells(12, 2).Value = 1
Else
    Tabelle6.Cells(12, 2).Value = 0
End If

'Gemeinsame Zeit
If CheckBox8.Value = True Then
    Tabelle6.Cells(11, 5).Value = 1
Else
    Tabelle6.Cells(11, 5).Value = 0
End If

'Senden Leistungskennwerte
If CheckBox2.Value = True Then
    Tabelle6.Cells(18, 2).Value = 1
Else
    Tabelle6.Cells(18, 2).Value = 0
End If

'Senden Timestamp
If Me.OptionButton_T_Aus Then
    Tabelle6.Cells(8, 5).Value = 0
End If
If Me.OptionButton_T_ESP Then
    Tabelle6.Cells(8, 5).Value = 1
End If
If Me.OptionButton_T_ZP Then
    Tabelle6.Cells(8, 5).Value = 2
End If

Tabelle6.Cells(5, 2).Value = TB_Maschine.text
Tabelle1.Cells(2, 13).Value = TB_Maschine.text
Tabelle6.Cells(13, 2).Value = TB_Pfad.text

'AMD CNC Sonder
If OptionButton1.Value = True Then Tabelle6.Cells(2, 2).Value = 1
If OptionButton2.Value = True Then Tabelle6.Cells(2, 2).Value = 2
If OptionButton3.Value = True Then Tabelle6.Cells(2, 2).Value = 3
If OptionButton4.Value = True Then Tabelle6.Cells(2, 2).Value = 0

'Kommentarfeld vor der Datenübertragung
If CheckBox5.Value = True Then
    Tabelle6.Cells(2, 5).Value = 1
Else
    Tabelle6.Cells(2, 5).Value = 0
End If

'RWDR Datenimport
If CheckBox6.Value = True Then
    Tabelle6.Cells(3, 5).Value = 1
    Tabelle1.Shapes("Gestreifter Pfeil nach rechts 14").Visible = True
Else
    Tabelle6.Cells(3, 5).Value = 0
    Tabelle1.Shapes("Gestreifter Pfeil nach rechts 14").Visible = False
End If


'Pfad
Tabelle6.Cells(4, 5).Value = Einstellungen.TB_pfad_RWDR.text

MsgBox "Einstellungen gespeichert"
Unload Me
End Sub
Private Sub CommandButton2_Click()
Unload Me
End Sub
