' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Auftrag
' Zweck       : Dialog: neuen Fertigungsauftrag laden bzw. beenden.
' Ersetzt durch: 02_software/src/ramex/messplatz.py: auftrag_starten() / auftrag_beenden(), Webseite
'                /messung/<Anlage>/auftrag
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub BT_TL_Click()

Auswahlbox.ListBox1.ColumnCount = 3
Auswahlbox.ListBox2.ColumnCount = 3

With Auswahlbox.ListBox2
    .AddItem
    .List(.ListCount - 1, 0) = "Teilenummer"
    .List(.ListCount - 1, 1) = "Arbeitsgang"
    .List(.ListCount - 1, 2) = "Prüfart"
End With

For i = 0 To UBound(TL_array, 2)
    
    With Auswahlbox.ListBox1
        .AddItem
        .List(.ListCount - 1, 0) = (TL_array(0, i))
        .List(.ListCount - 1, 1) = (TL_array(1, i))
        .List(.ListCount - 1, 2) = (TL_array(2, i))
    End With

Next i

Auswahlbox.TB_1.SetFocus
Auswahlbox.Show
End Sub
Private Sub CommandButton1_Click()

Dim Aufnum As String
Dim TNR As String
Dim Chargennum As String

Aufnum = TB_Auftrag.text
TNR = Auftrag.TB_TL.text
Chargennum = Auftrag.TB_Charge.text


Dim ws As Worksheet

' Arbeitsblatt "Tabelle6" festlegen
Set ws = ThisWorkbook.Worksheets("Data")
    
' Bereich J2 bis FD18 löschen
ws.Range("J2:FD18").ClearContents


Call Auftrag_laden(Aufnum, TNR, Chargennum)

End Sub
' >>> Python: 02_software/src/ramex/messplatz.py: MessService.auftrag_starten()
Sub Auftrag_laden(Aufnum As String, TNR As String, Charge As String)

DeleteTrigger = False

'Prüfung auftragsnummer 7-Stellig
Dim nLength As Integer

nLength = Len(Aufnum)

If nLength <> 7 Then
If MsgBox(Prompt:="Die Auftragsnummer entspricht nicht der Standartlänge!" & vbNewLine & "Sind Sie sicher das die Auftragnummer *" & Aufnum & "* korrekt ist.", Buttons:=vbQuestion + vbYesNo) = vbNo Then Exit Sub
End If

'Auftragsdaten senden
If Tabelle6.Cells(18, 2).Value = 1 Then
    Call DB_NeuerAuftrag(Aufnum, TNR, Charge)
End If

'Bleibt die Auftragsnummer die gleiche, werden die Messwerte nicht gelöscht.
If Tabelle6.Cells(4, 2).Value <> Aufnum Then
    'Text entfernen DATA
    Sheets("Data").Range("A21:FC5021").Clear
    
    'Zähler Übertragung NULL
    Tabelle6.Cells(16, 2).Value = 0
End If

Dim Befehl As String
Dim Angabe As String
Dim Nenn As String
Dim OTG As String
Dim UTG As String
Dim Spliter() As String
Dim StrSplitter() As String '41
Dim Ti_code
Dim i As Integer
Dim X As Integer
Dim Y As Integer
Dim are As Integer
Dim count As Boolean
    
' Ladet die Merkmale aus der Datenbank
StrSplitter = DbGetTeiledaten(TNR)

'Teilenummer in der Datenbank nicht vorhanden
If StrSplitter(0) = "False" Then
    MsgBox "Bitte wählen Sie eine Teilenummer aus der Liste", vbInformation, "Teilenummer nicht vorhanden"
    Exit Sub
End If

'Wichtig Speicher wieder Freigeben
Erase TL_array

'Kommentare auslesen
If Tabelle6.Cells(2, 5).Value = 1 Then
    Befehl = "SELECT KommentESP FROM Kommentare"
Else
    Befehl = "SELECT Komment FROM Kommentare"
End If

Call DbGetKommentare(Befehl)

Application.ScreenUpdating = False

'Alle bedingten formatierungen löschen
Tools.DelBedingteFormatierung

'Rahmen und Farbe entfernen
Tabelle1.Range("A4:AF110").Select
Selection.Borders(xlDiagonalDown).LineStyle = xlNone
Selection.Borders(xlDiagonalUp).LineStyle = xlNone
Selection.Borders(xlEdgeLeft).LineStyle = xlNone
Selection.Borders(xlEdgeTop).LineStyle = xlNone
Selection.Borders(xlEdgeBottom).LineStyle = xlNone
Selection.Borders(xlEdgeRight).LineStyle = xlNone
Selection.Borders(xlInsideVertical).LineStyle = xlNone
Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
With Selection.Interior
.Pattern = xlNone
.TintAndShade = 0
.PatternTintAndShade = 0
End With

'Text entfernen
Tabelle1.Range("A4:AF110").Select
Selection.ClearContents

'Tabellelayout erstellen
'Angabe,Nennmass,Toleranz
With Tabelle1
    .Cells(4, 1).Value = "Angabe"
    .Cells(5, 1).Value = "Nennmaß"
    .Cells(6, 1).Value = "Toleranz"
    .Cells(4, 1).Font.Size = 9
    .Cells(5, 1).Font.Size = 9
    .Cells(6, 1).Font.Size = 9
    .Cells(4, 1).Interior.Color = RGB(218, 235, 240)
    .Cells(5, 1).Interior.Color = RGB(218, 235, 240)
    .Cells(6, 1).Interior.Color = RGB(218, 235, 240)
    .Cells(4, 1).BorderAround ColorIndex:=15, Weight:=xlThin
    .Cells(5, 1).BorderAround ColorIndex:=15, Weight:=xlThin
    .Cells(6, 1).BorderAround ColorIndex:=15, Weight:=xlThin
End With


For i = 7 To 36
    Spliter() = Split(StrSplitter(i), "|")
    
    If Spliter(0) <> 0 Then
      
        With Tabelle1
        .Cells(4, 2 + i - 7).Value = Spliter(1)
        .Cells(5, 2 + i - 7).Value = Spliter(3)
        .Cells(6, 2 + i - 7).Value = Spliter(9)
        .Cells(4, 2 + i - 7).Font.Size = 9
        .Cells(5, 2 + i - 7).Font.Size = 9
        .Cells(6, 2 + i - 7).Font.Size = 9
        .Cells(4, 2 + i - 7).Interior.Color = RGB(218, 235, 240)
        .Cells(5, 2 + i - 7).Interior.Color = RGB(218, 235, 240)
        .Cells(6, 2 + i - 7).Interior.Color = RGB(218, 235, 240)
        .Cells(4, 2 + i - 7).BorderAround ColorIndex:=15, Weight:=xlThin
        .Cells(5, 2 + i - 7).BorderAround ColorIndex:=15, Weight:=xlThin
        .Cells(6, 2 + i - 7).BorderAround ColorIndex:=15, Weight:=xlThin
        End With
    
        For X = 1 To Spliter(2)
            With Tabelle1
                .Cells(6 + X, 2 + i - 7).BorderAround ColorIndex:=15, Weight:=xlThin
                .Cells(6 + X, 2 + i - 7).Font.Size = 12
                .Cells(6 + X, 1).Value = X & "." 'Nummer
                .Cells(6 + X, 1).Font.Bold = True
                .Cells(6 + X, 1).Font.Size = 12
                .Rows(6 + X).RowHeight = 22
                .Rows(6 + X).NumberFormat = "General"
                .Rows(6 + X).Font.ColorIndex = 1
            End With
            
            If Spliter(10) = "0" Then
            
            Else
                'Formel Feld
                Tabelle1.Cells(6 + Spliter(2), 2 + i - 7).FormulaLocal = Spliter(10)
                Tabelle1.Cells(6 + Spliter(2), 2 + i - 7).Interior.Color = RGB(220, 220, 220)
            End If
        Next X
    End If
    
    'Data füllen
    With Tabelle6
        .Cells(3, 10 + (i - 7) * 5).Value = Spliter(0) 'Übertragung 0 Deaktiv|1 Aktiv mit übertragung zu SAP|Aktiv ohne übertragung zu SAP
        .Cells(18, 10 + (i - 7) * 5).Value = Spliter(1) 'Angabe
        .Cells(6, 10 + (i - 7) * 5).Value = Spliter(2) 'Anzahl Were
        .Cells(19, 10 + (i - 7) * 5).Value = Spliter(3) 'Nennmaß
        .Cells(20, 10 + (i - 7) * 5).Value = Spliter(9)  'Tolernazanzeige
        .Cells(9, 10 + (i - 7) * 5).Value = Spliter(6)  'Anzeige Grafik
        .Cells(10, 10 + (i - 7) * 5).Value = Spliter(7) 'Prüfinterval
        .Cells(11, 10 + (i - 7) * 5).Value = Spliter(8) 'Prüfinterval Toleranz
        .Cells(13, 10 + (i - 7) * 5).Value = Spliter(10) 'Formel
        .Cells(12, 10 + (i - 7) * 5).Value = Spliter(11) 'Toleranzprüfung Ein/Aus
        .Cells(14, 10 + (i - 7) * 5).Value = Spliter(12) 'SAP Vorgang
        .Cells(17, 10 + (i - 7) * 5).Value = "" ' Spliter(15) 'Frei
        .Cells(4, 10 + (i - 7) * 5).Value = Spliter(5) 'UTG
        .Cells(5, 10 + (i - 7) * 5).Value = Spliter(4) 'OTG
        .Cells(7, 10 + (i - 7) * 5).Value = Spliter(14) 'UEG
        .Cells(8, 10 + (i - 7) * 5).Value = Spliter(13) 'OEG
    End With
        
   Dim usg1 As Double
   Dim osg1 As Double
         
    'Bedingte Formatierung anlegen
    If Spliter(5) <> "" And Spliter(4) <> "" Then
        usg1 = CDbl(Replace(Spliter(5), ",", "."))
        osg1 = CDbl(Replace(Spliter(4), ",", "."))
        Call Tools.ToleranzCheckFormatierung(7, 6 + Spliter(2), 2 + i - 7, usg1, osg1)
    End If

Next i

Tabelle6.Cells(i, i).Value = StrSplitter(5)

'SAP Vorgang
Tabelle6.Cells(9, 2).Value = StrSplitter(5)

'Komplett vermessung
Tabelle6.Cells(10, 2).Value = StrSplitter(6)


'Teilnummer
Tabelle1.Name = Left(TNR, 8)
Tabelle1.Cells(2, 3).Value = Left(TNR, 8)
Tabelle6.Cells(6, 2).Value = Left(TNR, 8)
Tabelle6.Cells(3, 2).Value = TNR

'Aufrtagsnummer
Tabelle6.Cells(4, 2) = Aufnum
Tabelle1.Cells(2, 6).Value = Aufnum

'Charge
Tabelle6.Cells(8, 2) = Charge
Tabelle1.Cells(2, 9).Value = Charge

'Bezeichnung
Tabelle6.Cells(7, 2) = StrSplitter(4)
Tabelle1.Cells(1, 2).Value = StrSplitter(4)

Tabelle1.Activate
Tabelle1.Cells(7, 2).Select

'Speichern
Application.DisplayAlerts = False
Dim dateipfad As String
dateipfad = Application.ActiveWorkbook.Path + "\" + Application.ActiveWorkbook.Name
ActiveWorkbook.SaveAs Filename:=dateipfad


'***Sonderlösung für Dichtkegel und Farbmarkierung***
If Left(TNR, 8) = "01323200" Then
    'Dichtkegel
    Tabelle1.Shapes.Range("TextBox 7").TextFrame2.TextRange.Characters.text = "Stabnummer"
    Tabelle1.Shapes("TextBox 7").Visible = True
    
ElseIf InStr(Tabelle6.Cells(13, 2).Value, "Farb") > 0 Then
'    'Farbmarkierung 09.07.2025 deaktiviert
'    Tabelle1.Shapes.Range("TextBox 7").TextFrame2.TextRange.Characters.Text = "Charge"
'    Tabelle1.Shapes("TextBox 7").Visible = True
    
Else
    Tabelle1.Shapes("TextBox 7").Visible = False
End If

'Stabnummer Löschen
Tabelle1.Cells(2, 14).Value = ""
Tabelle1.Cells(2, 15).Value = ""

'***Sonderlösung für Quadra-Schnittstelle XYCode***
Tabelle6.Cells(19, 2) = StrSplitter(37)

If Tabelle6.Cells(19, 2) = "0" Then
   Tabelle1.Shapes("Daten2").Visible = False
   Tabelle1.Shapes("Daten3").Visible = False
Else
   Tabelle1.Shapes("Daten2").Visible = True
   Tabelle1.Shapes("Daten3").Visible = True
End If

'***Sonderlösung für Textimport***
Tabelle6.Cells(7, 5) = StrSplitter(38)
Tabelle6.Cells(6, 5) = StrSplitter(40)
Tabelle6.Cells(5, 5) = StrSplitter(39)

If Tabelle6.Cells(6, 5) = "0" Then
    If Tabelle6.Cells(3, 5).Value = 1 Then
        Tabelle1.Shapes("Gestreifter Pfeil nach rechts 14").Visible = True 'RWDR Standard Datenimport sichtbar falls aktiv
    End If
    Tabelle1.Shapes("Daten1").Visible = False
Else
    Tabelle1.Shapes("Gestreifter Pfeil nach rechts 14").Visible = False 'RWDR Standard Datenimport unsichtbar  ' V5.5 wieder Sichtbar
    Tabelle1.Shapes("Daten1").Visible = True
End If

'TextimportCode einlesen
Ti_code = Split(StrSplitter(41), "*<>")
i = 0
are = (UBound(Ti_code) / 6) + 1
For Y = 2 To 1001
    For X = 2 To 7
    If Y <= are Then
        Tabelle7.Cells(Y, X).Value = Ti_code(i)
    Else
        Tabelle7.Cells(Y, X).Value = ""
    End If
    i = i + 1
    Next X
Next Y

Application.ScreenUpdating = True
DeleteTrigger = False
Unload Me

End Sub
Private Sub CommandButton2_Click()

'Wichtig Speicher wieder Freigeben
Erase TL_array

Unload Me
End Sub
Private Sub CommandButton3_Click()

'Wichtig Speicher wieder Freigeben
Erase TL_array

Tabelle1.Range("B7:AE56").Value = ""
Tabelle6.Cells(4, 2) = "Completed"
Tabelle1.Range("F2").Value = "Completed"
Tabelle1.Range("I2").Value = ""
Sheets("Data").Range("A21:FC5021").Clear

MsgBox "Auftrag erfolgreich beendet."

Unload Me
Exit Sub

End Sub

Private Sub Label1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
'Auftrags übernehmen

Me.TB_Auftrag.text = Tabelle1.Cells(2, 6).Value

End Sub


Private Sub Label3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
'Charge übernehmen

Me.TB_Charge.text = Tabelle1.Cells(2, 9).Value

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

'Wichtig Speicher wieder Freigeben
Erase TL_array

End Sub
