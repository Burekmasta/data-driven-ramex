' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Hauptmenu
' Zweck       : Menü mit Knöpfen für Transfer, Vorschau, Proben-ID, DSC usw. (passwortgeschützt).
' Ersetzt durch: Weboberfläche 02_software/src/ramex/web/ (Navigation) und Befehle in 02_software/src/ramex/cli.py
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Public myauswahl

Private Sub CommandButton1_Click()

Mitarbeiter.CB_Titel.Clear
Mitarbeiter.CB_Titel.AddItem ("")
Mitarbeiter.CB_Titel.AddItem ("Dr.")
Mitarbeiter.CB_Titel.AddItem ("Professor")
Mitarbeiter.CB_Titel.AddItem ("Diplomingenieur")

Mitarbeiter.Show
End Sub


Private Sub CommandButton10_Click()
Info.Show
End Sub
Private Sub CommandButton11_Click()

ProbenId.Caption = "DSC"
ProbenId.Show vbModal

End Sub

Private Sub CommandButton4_Click()
Unload Me
End Sub


Private Sub CommandButton7_Click()

'Maschinennummer füllen
With Vorschau.ComboBox1
.Clear
.AddItem (17469)
.AddItem (8169)
.AddItem (7772)
.AddItem (17045)
.AddItem (17258)
.AddItem (7773)
.AddItem (7649)
.AddItem (17727)
.AddItem (18280)
.AddItem (18753)
.AddItem (18762)
End With

Call Tools.Vorschau_Starten

End Sub

Private Sub CommandButton8_Click()

With Tabelle1.[A1:BI100].Font
  .Color = 1
End With


If Hauptmenu.ListView1.ListItems.Count <> 0 Then
    Dateiname = Hauptmenu.ListView1.SelectedItem.Text
    
    Else
    MsgBox "Bitte Zeile auswählen"
    Exit Sub
End If

Dim i As Integer
'Hauptmenu.ListView1.ListItems.Item
i = 0

For Each li In Hauptmenu.ListView1.ListItems
     If li.Selected = True Then
     Tabelle2.Cells(2, 3).Value = li
     End If
Next li

Call Zusatzinformation

End Sub

Private Sub CommandButton6_Click()
Call aktualisieren
End Sub

Private Sub CommandButton9_Click()
Unload Me
End Sub
