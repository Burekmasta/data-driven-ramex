' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Login
' Zweck       : Passwortdialog für Einstellungen.
' Ersetzt durch: 02_software/src/ramex/web/admin.py – Passwort als Umgebungsvariable RAMEX_ADMIN_PASSWORT
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
If CloseMode = 0 Then Cancel = True

End Sub
Sub CommandButton1_Click()

Dim passwort As String
passwort = TextBox1.Value

If passwort = "<entfernt>" Then
    Unload Me
    
    'Prüfen ob Automtische Maschinenummer Aktiv
    If Tabelle6.Cells(12, 2).Value = 1 Then
        Einstellungen.TB_Maschine.Enabled = False
        Einstellungen.CheckBox1.Value = 1
    Else
        Einstellungen.CheckBox1.Value = 0
    End If
    
    'Prüfen ob senden Aktiv
    If Tabelle6.Cells(18, 2).Value = 1 Then
        Einstellungen.CheckBox2.Value = 1
    Else
        Einstellungen.CheckBox2.Value = 0
    End If
    
    'Prüfen ob Timestamp Aktiv
    Select Case Tabelle6.Cells(8, 5).Value
    Case 0
    Einstellungen.OptionButton_T_Aus.Value = 1
    Case 1
    Einstellungen.OptionButton_T_ESP.Value = 1
    Case 2
    Einstellungen.OptionButton_T_ZP.Value = 1
    End Select
    
    'Geimeinsame Zeit
    If Tabelle6.Cells(11, 5).Value = 1 Then
        Einstellungen.CheckBox8.Value = 1
    Else
        Einstellungen.CheckBox8.Value = 0
    End If
    
    
    'AMD CNC Sonder
    If Tabelle6.Cells(2, 2).Value = "1" Then Einstellungen.OptionButton1.Value = True
    If Tabelle6.Cells(2, 2).Value = "2" Then Einstellungen.OptionButton2.Value = True
    If Tabelle6.Cells(2, 2).Value = "3" Then Einstellungen.OptionButton3.Value = True
    If Tabelle6.Cells(2, 2).Value = "0" Then Einstellungen.OptionButton4.Value = True
    
    'Prüfen Kommentar aktiv
    If Tabelle6.Cells(2, 5).Value = 1 Then
        Einstellungen.CheckBox5.Value = 1
    Else
        Einstellungen.CheckBox5.Value = 0
    End If
    
    'Prüfen RWDR aktiv
    If Tabelle6.Cells(3, 5).Value = 1 Then
        Einstellungen.CheckBox6.Value = 1
    Else
        Einstellungen.CheckBox6.Value = 0
    End If
    
    Einstellungen.TB_Maschine.text = Tabelle6.Cells(5, 2).Value
    Einstellungen.TB_Pfad.text = Tabelle6.Cells(13, 2).Value
    Einstellungen.TB_pfad_RWDR.text = Tabelle6.Cells(4, 5).Value
    Einstellungen.Show
    Exit Sub
End If

TextBox1.Value = ""
End Sub
Sub CommandButton2_Click()
Unload Me

End Sub
