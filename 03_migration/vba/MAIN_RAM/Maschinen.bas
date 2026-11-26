' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : Maschinen
' Zweck       : Klick auf eine Maschinenform, Tooltip, ESP-Wechsel.
' Ersetzt durch: 02_software/src/ramex/web/halle.py: Detailansicht /halle/<Bereich>?anlage=<EX>
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/web/halle.py: halle() – öffnet die Detailansicht statt der Excel-Datei
Sub All_in_one()

'Button Caption ausloten
Dim BTN_CAP As String
ActiveSheet.Shapes.Range(Array(Application.Caller)).Select
BTN_CAP = Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text

Dim myP As Integer

myP = InStr(1, BTN_CAP, " ")
Debug.Print myP

On Error GoTo Fehler

Call RefreshTimer.StopTimer

Workbooks.Open Filename:="K:\Messwerterfassung\Insel 4 RAM\" & Mid(BTN_CAP, myP + 1) & ".xlsm"

ThisWorkbook.Close savechanges:=False

Exit Sub

Fehler:

MsgBox "K: Laufwerk nicht verfügbar oder Tabelle mit gleicher Bezeichnung bereits geöffnet!"


End Sub
' >>> Python: 02_software/src/ramex/web/templates/extruder.html: „Messung erfassen“ (Grund der ESP in der Messung)
Sub Wechsel_ESP()


On Error GoTo Fehler

Workbooks.Open Filename:="K:\NIKON\Farbmarkierung - ESP\Main_CNC - ESP.xls"


ThisWorkbook.Close savechanges:=False

Exit Sub

Fehler:

MsgBox "K: Laufwerk nicht verfügbar oder Tabelle mit gleicher Bezeichnung bereits geöffnet!"


End Sub
' >>> Python: templates/halle.html: title-Attribut der Kachel
Sub tooltip()

'Button Caption ausloten
Dim BTN_CAP As String
ActiveSheet.Shapes.Range(Array(Application.Caller)).Select
BTN_CAP = Selection.ShapeRange(1).Name



MsgBox ActiveSheet.Shapes(BTN_CAP).Left & " " & ActiveSheet.Shapes(BTN_CAP).Top

End Sub
