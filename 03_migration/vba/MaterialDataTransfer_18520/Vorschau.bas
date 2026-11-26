' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Vorschau
' Zweck       : Dialog: Auswahl der Prüfart (FL / FL RI / FL RI RÜ / Moldflon / Schlauch) vor dem Transfer.
' Ersetzt durch: 02_software/src/ramex/pruefplan.py: bestimme_ablauf() – die Prüfart kommt aus
'                Teilenummer/Prüfauftrag, kein Dialog
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
Abbrechen = True
Unload Me
End Sub

Private Sub CommandButton2_Click()

Dim myPID As String
myPID = Me.TB_ProbenId.Text

Dim myPIDArray() As Variant
myPIDArray = Database_tools.CHECK_ProbenID(myPID)


Select Case Me.Caption
    
    Case Is = "Vorschau Flach, Ring und Rück"
    
        If Mid(Me.LA_Methode.Caption, 14) = "Rückstellverhalten" Or Mid(Me.LA_Methode.Caption, 14) = "Ringzug" Then

            'Prüft ob die Rückstellverhalten schon vorhanden ist
            If Mid(Me.LA_Methode.Caption, 14) = "Rückstellverhalten" Then
                If Database_tools.Rueckstell_vorhanden(myPID) Then
                    MsgBox "Rückstellverhalten mit dieser ProbenID: " & myPID & " ist schon vorhanden!", vbInformation
                    Exit Sub
                Else
                    'ok
                End If
            End If


            'Prüft ob die Ringzug schon vorhanden iat
            If Mid(Me.LA_Methode.Caption, 14) = "Ringzug" Then
                If Database_tools.Ringzug_vorhanden(myPID) Then
                    MsgBox "Ringzug mit dieser ProbenID: " & myPID & " ist schon vorhanden!", vbInformation
                    Exit Sub
                Else
                    'ok
                End If
            End If

            If myPIDArray(0) = False Then
                MsgBox "Die ProbenID: <" & TB_ProbenId.Text & "> wurde nicht gefunden.", vbInformation
                Exit Sub
            Else
                If MsgBox("Die ProbenID wurde gefunden, folgende Daten bitte prüfen:" & vbNewLine & vbNewLine & _
                    "Datum: " & myPIDArray(1) & vbNewLine & _
                    "Auftrag: " & myPIDArray(2) & vbNewLine & _
                    "Material: " & myPIDArray(3) & vbNewLine & _
                    "Charge: " & myPIDArray(4) & vbNewLine & vbNewLine & _
                    "Weiter mit der Datenübertragung?", vbYesNo) = vbNo Then

                    'Abbruch durch Anwender
                    Exit Sub
                End If
            End If

        End If

    
    Case Is = "Vorschau Flach und Ring"
    
        If Mid(Me.LA_Methode.Caption, 14) = "Ringzug" Then
        
          If myPIDArray(0) = False Then
                MsgBox "Die ProbenID: <" & TB_ProbenId.Text & "> wurde nicht gefunden.", vbInformation
                Exit Sub
            Else
                If MsgBox("Die ProbenID wurde gefunden, folgende Daten bitte prüfen:" & vbNewLine & vbNewLine & _
                    "Datum: " & myPIDArray(1) & vbNewLine & _
                    "Auftrag: " & myPIDArray(2) & vbNewLine & _
                    "Material: " & myPIDArray(3) & vbNewLine & _
                    "Charge: " & myPIDArray(4) & vbNewLine & vbNewLine & _
                    "Weiter mit der Datenübertragung?", vbYesNo) = vbNo Then
    
                    'Abbruch durch Anwender
                    Exit Sub
                End If
         End If
    End If
End Select

If ComboBox1.Text = "" Then
    MsgBox "Bitte Maschinennummer Auswählen"
    Exit Sub
End If


Call Datenexport.DB_Datenexport(Mid(Me.LA_Methode.Caption, 14))

done:
    Exit Sub

fail:
    
    If Not (Result Is Nothing) Then
        If (Result.State And adStateOpen) = adStateOpen Then Result.Close
        Set Result = Nothing
    End If
    
     If Not con Is Nothing Then
        If (con.State And adStateOpen) = adStateOpen Then
            con.Close
        End If
        Set con = Nothing
    End If
    
    MsgBox "The following error occurred: " & Err.Description

End Sub

Private Sub CommandButton3_Click()
'Einfügen
On Error GoTo fail

   Dim objData As New DataObject
   Dim varVar As Variant
   
   objData.GetFromClipboard
   varVar = objData.GetText
   
   Me.TB_ProbenId.Text = varVar
   
   Set objData = Nothing
   
done:
    Exit Sub

fail:

End Sub

Private Sub TB_Datum_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

Me.TB_Datum.Text = Format(Now, "dd.mm.yyyy")

End Sub
Private Sub TB_Datum_Change()

Dim MyCheck As Boolean

If MyCheck = IsDate(TB_Datum.Text) Then
    Me.Label_Date.Visible = True
Else
    Me.Label_Date.Visible = False
End If

End Sub

Private Sub UserForm_Click()

End Sub
