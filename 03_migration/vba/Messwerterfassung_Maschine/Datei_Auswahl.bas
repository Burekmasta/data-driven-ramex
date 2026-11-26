' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Datei_Auswahl
' Zweck       : Dateiauswahl für Geräteimporte.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
  
  Dim dateiname As String
    Dim selIndex As Long

    ' Prüfen, ob überhaupt Einträge vorhanden sind
    If Me.ListBox1.ListCount = 0 Then
        MsgBox "Keine Einträge vorhanden"
        Exit Sub
    End If

    ' Prüfen, ob ein Eintrag ausgewählt ist
    selIndex = Me.ListBox1.ListIndex
    If selIndex = -1 Then
        MsgBox "Bitte Zeile auswählen"
        Exit Sub
    End If

    ' Hier musst du anpassen, wie der Dateiname aus der ListBox kommt:
    ' Wenn du die Daten als Textzeile eingefügt hast (z. B. "ID | Dateiname | ..."),
    ' dann extrahiere den Teil für den Dateinamen:
    dateiname = Me.ListBox1.List(selIndex)  ' oder Split verwenden, siehe unten

    ' Beispiel: Wenn die ListBox-Zeile so aussieht: "ID: 1 | Dateiname: test.txt | ..."
    ' Dann kannst du den Dateinamen extrahieren:
    ' Dim parts() As String
    ' parts = Split(Me.ListBox1.List(selIndex), "|")
    ' dateiname = Trim(Replace(parts(1), "Dateiname:", ""))

    ' Aufruf wie bisher
    Call Textimport_start(Tabelle6.Cells(5, 5).Value & dateiname)

    Unload Me
End Sub
