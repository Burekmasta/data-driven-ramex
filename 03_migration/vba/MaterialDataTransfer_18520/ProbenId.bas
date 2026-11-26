' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : ProbenId
' Zweck       : Dialog: neue Proben-ID vergeben bzw. prüfen.
' Ersetzt durch: 02_software/src/ramex/proben.py: probe_anlegen(), 02_software/src/ramex/db.py:
'                Repository.naechste_pid() (SQL-Sequenz statt letzte ID + 1); Weboberfläche /anlage/<Anlage>
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub CommandButton2_Click()

Dim myPIDArray() As Variant
myPIDArray = Database_tools.CHECK_ProbenID(Me.TextBox1.Text)

If myPIDArray(0) = False Then
    MsgBox "Die ProbenID wurde nicht gefunden.", vbInformation
    Exit Sub
End If

Call Tools.DSC_Import(Me.TextBox1.Text)
Unload Me

End Sub

Private Sub CommandButton3_Click()
   
On Error GoTo fail

   Dim objData As New DataObject
   Dim varVar As Variant
   
   objData.GetFromClipboard
   varVar = objData.GetText
   
   Me.TextBox1.Text = varVar
   
   Set objData = Nothing
   
done:
    Exit Sub

fail:
   
End Sub
