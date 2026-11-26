' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Doppelklick
' Zweck       : Öffnet den Bearbeiten-Dialog.
' Ersetzt durch: 02_software/src/ramex/web/rohre.py: GET /rohre/<Satz>
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Modulabruf wenn die Listview doppelgeklickt wird

Sub listview_dblclick()
    If Startseite.ListView1.ListItems.Count = 0 Then
        Exit Sub
    Else
        Dim selectedItem As ListItem
        Set selectedItem = Startseite.ListView1.selectedItem
        
        If selectedItem.Text = "Sand" Then
            ' Öffne das gewünschte Formular für die Bezeichnung "Sand"
            Sand.Show

        ElseIf selectedItem.SubItems(2) = "1" Or selectedItem.SubItems(2) = "2" Or selectedItem.SubItems(2) = "3" Then
            BearbeitungVerbesserung.Show

        Else
            ' Öffne das Standard-Bearbeitungsformular für andere Bezeichnungen
            Bearbeiten.Show
        End If
        
        
    End If
    
    
End Sub
