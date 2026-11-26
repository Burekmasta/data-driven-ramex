' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Passwort
' Zweck       : Passwortdialog für erweiterte Bearbeitung.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.korrektur() – protokolliert, Passwort nur als
'                Umgebungsvariable
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()

    ' Überprüfen, ob das Passwort korrekt eingegeben wurde
    If txtPassword.Text = "<entfernt>" Then
        ' Das Passwort ist korrekt - die gewünschte Userform wird angezeigt
        Unload Me ' schließt das frmPassword Formular
        Erweitert.Show ' zeigt das Userform an, das geschützt werden soll
    Else
        ' Das Passwort ist inkorrekt - eine Fehlermeldung wird angezeigt
        MsgBox "Das eingegebene Passwort ist falsch. Bitte versuchen Sie es erneut."
        txtPassword.SetFocus ' Fokus wieder auf das Textfeld setzen
        txtPassword.SelStart = 0 ' Markiert den Text im Textfeld
        txtPassword.SelLength = Len(txtPassword.Text)
    End If
    
End Sub

Private Sub txtPassword_Change()
    ' Den eingegebenen Text aus dem Textfeld abrufen
    Dim inputText As String
    inputText = txtPassword.Text
    
    ' Die PasswordChar-Eigenschaft auf Sternchen setzen
    txtPassword.PasswordChar = "*"
    
    ' Den Ausgabetext in das Textfeld setzen
    txtPassword.Text = inputText
End Sub


Private Sub UserForm_Initialize()
    Call Initilize.BildschirmgrößeFilter
End Sub
