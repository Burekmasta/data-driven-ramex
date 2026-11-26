' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Laufzeit
' Zweck       : Ziffernblock: produzierte Meter eingeben.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.aktion('meter' …) / meter_fuer_anlage()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub cmd0_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "0"
    End If
End Sub

Private Sub cmd1_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "1"
    End If
End Sub

Private Sub cmd2_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "2"
    End If
End Sub

Private Sub cmd3_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "3"
    End If
End Sub

Private Sub cmd4_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "4"
    End If
End Sub

Private Sub cmd5_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "5"
    End If
End Sub

Private Sub cmd6_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "6"
    End If
End Sub

Private Sub cmd7_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "7"
    End If
End Sub

Private Sub cmd8_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "8"
    End If
End Sub

Private Sub cmd9_Click()
    If Len(Me.TextBox1.Text) < 4 Then
        Me.TextBox1.Text = Me.TextBox1.Text & "9"
    End If
End Sub

Private Sub cmdLöschen_Click()
    If Len(Me.TextBox1.Text) > 0 Then
        Me.TextBox1.Text = Left(Me.TextBox1.Text, Len(Me.TextBox1.Text) - 1)
    End If
End Sub

Private Sub CommandButton1_Click()
    Call produzierte_Meter.produzierte_Meter
'    MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " befindet sich in der Ramex und kann gestrahlt werden.", vbOKOnly
    Unload Laufzeit
'    Unload Bearbeiten
    MsgBox "Update Erfolgreich!", vbInformation
End Sub

Private Sub TextBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case 48 To 57
        
        Case Else
            KeyAscii = 0
            Beep
    End Select
End Sub

Private Sub UserForm_Initialize()
    Me.TextBox1.MaxLength = 5
    Call Initilize.BildschirmgrößeFilter
End Sub
