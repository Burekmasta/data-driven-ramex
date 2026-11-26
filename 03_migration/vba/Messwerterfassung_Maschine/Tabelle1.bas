' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Tabelle1
' Zweck       : Eingabeblatt: Prüfung bei Änderung einer Zelle.
' Ersetzt durch: 02_software/src/ramex/web/templates/messung.html + 02_software/src/ramex/messwerterfassung.py:
'                logik_check()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub Worksheet_Change(ByVal Target As Range)

 ' Logikprüfung
    With Tabelle1
        If Target.Row > 6 Then
            Select Case Tools.LogikCheck(Target.Row, Target.Column)

                Case Is = "False"
                    'Gut tue nichts
                Case Is = "Keine Zahl"
                    If MsgBox("Die Eingabe ist kein numerischer Wert." & vbNewLine & "Wert trotzdem übernehmen?", vbYesNo, "Logikprüfung") = vbNo Then
                        Tabelle1.Cells(Target.Row, Target.Column).Value = ""
                    End If

                Case Is = "True"
                    If MsgBox("Der eingegebene Wert hat eine zu große Differenz zum Nennmaß." & vbNewLine & "Wert trotzdem übernehmen?", vbYesNo, "Logikprüfung") = vbNo Then
                        Tabelle1.Cells(Target.Row, Target.Column).Value = ""
                    End If

            End Select
        End If
    End With

End Sub

Sub Worksheet_SelectionChange(ByVal Target As Range)


With Tabelle1
    If Target.Column = 3 And Target.Row = 2 Then
        MsgBox "Die Teilenummer kann nur über den Button <Auftrag Beenden> bearbeitet werden!"
        .Range("A1").Select
    End If

    If Target.Column = 2 And Target.Row = 2 Then
        .Range("A1").Select
    End If

    If Target.Column = 6 And Target.Row = 2 Then
        MsgBox "Die Auftragsnummer kann nur über den Button <Auftrag Beenden> bearbeitet werden!"
        .Range("A1").Select
    End If

    If Target.Column = 5 And Target.Row = 2 Then
        .Range("A1").Select
    End If

    If Target.Column = 9 And Target.Row = 2 Then
        MsgBox "Die Chargennummer kann nur über den Button <Auftrag Beenden> bearbeitet werden!"
        .Range("A1").Select
    End If

    If Target.Column = 8 And Target.Row = 2 Then
        .Range("A1").Select
    End If

    If Target.Column = 13 And Target.Row = 2 Then
        MsgBox "Die Maschinennummer kann nicht bearbeitet werden!"
        .Range("A1").Select
    End If

    If Target.Column = 12 And Target.Row = 2 Then
        .Range("A1").Select
    End If

    If DeleteTrigger = True Then

        Application.CutCopyMode = False
        Application.CellDragAndDrop = False

        If Target.Row = 4 Then
            .Range("A1").Select
        End If

        If Target.Row = 5 Then
            .Range("A1").Select
        End If

        If Target.Row = 6 Then
            .Range("A1").Select
        End If

    End If


End With

End Sub
