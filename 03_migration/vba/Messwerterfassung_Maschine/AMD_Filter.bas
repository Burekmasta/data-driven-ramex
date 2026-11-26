' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : AMD_Filter
' Zweck       : Filter für AMD-Merkmale.
' Ersetzt durch: nicht übernommen (nicht RAM-Ex)
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Private Sub CommandButton1_Click()
'Unload Me
'End Sub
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
''Verlassen wenn LeerZeile erreicht
''If i = "" Then Exit For
'End Sub
'
'Private Sub CommandButton3_Click()
'
''Alle auswählen
'For Each li In ListView1.ListItems
'   li.Checked = True
'Next
'
'End Sub


Private Sub CommandButton1_Click()
    Unload Me
End Sub

Private Sub CommandButton2_Click()
    Dim myZ As Long
    Dim i As Long

    myZ = 7

    ' Markierte Einträge verarbeiten (entspricht: li.Checked = True)
    ' ListBox-Indizes sind 0-basiert!
    For i = 0 To Me.ListBox1.ListCount - 1
        If Me.ListBox1.Selected(i) Then
            ' werte_aufschieben myZ
            ' Deine Originallogik hat myZ erst -1, dann wieder +1 je Iteration gemacht.
            ' Falls das so beabsichtigt ist, lassen wir es stehen:
            myZ = myZ - 1
        End If
        myZ = myZ + 1
    Next i

    Unload Me
End Sub

Private Sub CommandButton3_Click()
    ' Alle auswählen (entspricht: alle li.Checked = True)
    Dim i As Long
    For i = 0 To Me.ListBox1.ListCount - 1
        Me.ListBox1.Selected(i) = True
    Next i
End Sub
