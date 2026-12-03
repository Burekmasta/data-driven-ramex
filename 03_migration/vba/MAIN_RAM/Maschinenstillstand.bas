' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : Maschinenstillstand
' Zweck       : Dialog: Stillstand je Maschine an-/abhaken.
' Ersetzt durch: 02_software/src/ramex/web/halle.py: POST /halle/<Bereich>/stillstand,
'                02_software/src/ramex/hallenplan.py: setze_stillstand()
' Status      : anders gelöst – Stillstand automatisch aus Prozessdaten (betrieb.py), Grund manuell
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub CommandButton2_Click()

End Sub

Private Sub ListView1_ItemCheck(ByVal Item As MSComctlLib.ListItem)

Call Database.DB_RAM_Stillstand_Update(Item.Text, Item.Checked)

End Sub

'Private Sub CommandButton2_Click()
'
'Dim myZ As Long
'myZ = 7
'
''' Markierte Zeilen Löschen und aufschieben
'For Each li In ListView1.ListItems
'     If li.Checked = True Then
'        werte_aufschieben (myZ)
'        myZ = myZ - 1
'     End If
'     myZ = myZ + 1
'Next
'
'Unload Me
'
'End Sub
'Sub werte_aufschieben(zeile As Long)
'
'For i = zeile To 70
'    For j = 2 To 31
'        Tabelle1.Cells(i, j).Value = Tabelle1.Cells(i + 1, j).Value
'    Next j
'Next i
'
'Verlassen wenn LeerZeile erreicht
'If i = "" Then Exit For
'End Sub

'Private Sub CommandButton3_Click()
'
''Alle auswählen
'For Each li In ListView1.ListItems
'   li.Checked = True
'Next
'
'End Sub

Private Sub UserForm_Click()

End Sub
