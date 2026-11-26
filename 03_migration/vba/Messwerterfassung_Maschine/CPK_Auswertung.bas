' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : CPK_Auswertung
' Zweck       : CPK-Berechnung und Diagramm.
' Ersetzt durch: 02_software/src/ramex/messwerterfassung.py: cpk_berechnen(), 02_software/src/ramex/web/messung.py:
'                cpk_svg()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private SpcCounter As Integer


Private Sub BT_Weiter_Click()

Call start(False)


End Sub

Private Sub CommandButton1_Click()

Unload Me


End Sub
Sub start2()

SpcCounter = 0

Call start(True)

End Sub
        
' >>> Python: 02_software/src/ramex/web/messung.py: cpk_svg() (SVG statt Bilddatei)
Sub SaveChartAsImage()

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Diagramm")
    
    Dim chartObj As ChartObject
    Set chartObj = ws.ChartObjects("Diagramm 1")
    
    Dim tempPath As String
    tempPath = Environ("TEMP") & "\CPK_Diagramm.jpg"

    chartObj.Chart.Export Filename:=tempPath, FilterName:="jpg"
    
End Sub

' >>> Python: 02_software/src/ramex/web/messung.py: cpk_svg()
Sub LoadImageToUserForm()

    ' Wechsle zur Tabelle "Diagramm"
    Sheets("Diagramm").Visible = xlSheetVisible
    Sheets("Diagramm").Activate

    ' Speichere das Diagramm als Bild im temporären Ordner
    Call SaveChartAsImage
    
    ' Lade das Bild in das Image1-Steuerelement der UserForm
    Dim tempPath As String
    tempPath = Environ("TEMP") & "\CPK_Diagramm.jpg"
    
    CPK_Auswertung.Image1.Picture = LoadPicture(tempPath)
    
    ' Wechsle zurück zur Tabelle1
    Sheets(1).Activate
    
    ' Setze die Tabelle "Diagramm" auf "very hidden"
    Sheets("Diagramm").Visible = xlVeryHidden

End Sub


Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = 1
        MsgBox "Bitte verlassen Sie das Dialogfeld mit den Schaltflächen.", _
            vbOKOnly + vbInformation, "Bitte Schaltfläche betätigen."
    End If
End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: MesswerteRepo.cpk_werte()
Function GetValuesAndSequence() As Variant 'Daten aus der Excel laden zum Testen!
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim result() As Variant
    
    ' Set the worksheet
    Set ws = ThisWorkbook.Worksheets("CPK_Test")
    
    ' Find the last row with data in Spalte 1
    lastRow = ws.Cells(ws.Rows.count, 4).End(xlUp).Row
    
    ' Resize the result array
    ReDim result(1 To lastRow, 0 To 1)
    
    ' Loop through the rows and get the values
    For i = 1 To lastRow
        result(i, 0) = ws.Cells(i, 4).Value  ' Werte aus Spalte 1
        result(i, 1) = ws.Cells(i, 5).Value  ' Messfolge aus Spalte 2
    Next i
    
    ' Return the result array
    GetValuesAndSequence = result
End Function


Sub start(ErsteAnsicht As Boolean)

Dim DatenVorhanden As Boolean
DatenVorhanden = False

Dim Auftragsnummer As String
Dim Merkmalsnummer As Integer
Dim myVorgang As String
Dim myMaschine As String

Dim OSG As Double
Dim USG As Double
Dim OEG As Double
Dim UEG As Double

Auftragsnummer = Tabelle6.Cells(4, 2).Value
myVorgang = Tabelle6.Cells(9, 2).Value
myMaschine = Tabelle6.Cells(5, 2).Value

'Auftragsnummer = "8725394"
'myVorgang = "0014"
'Merkmalsnummer = 10
'
'OSG = 12.6 'Obere Spezifikationsgrenze
'USG = 12.45 'Untere Spezifikationsgrenze
'
'OEG = 12.58 'Obere Spezifikationsgrenze
'UEG = 12.48 'Untere Spezifikationsgrenze

'Loop findet SPC Merkmale

Dim SpalteCPK As Integer ' Die Spalte in der die CPK-Wert in die Tabelle Date geschrieben wird.

For i = SpcCounter To 29

    If Tabelle6.Cells(9, 10 + i * 5).Value = 1 And Tabelle6.Cells(3, 10 + i * 5).Value <> 0 Then

        SpalteCPK = 10 + i * 5
        Starter.aktiveSpalte = 10 + i * 5
        Merkmalsnummer = Tabelle6.Cells(14, Starter.aktiveSpalte).Value
        OSG = Tabelle6.Cells(5, Starter.aktiveSpalte).Value
        USG = Tabelle6.Cells(4, Starter.aktiveSpalte).Value
        OEG = Tabelle6.Cells(8, Starter.aktiveSpalte).Value
        UEG = Tabelle6.Cells(7, Starter.aktiveSpalte).Value
        
        ' CPK /Berechnen & Prüfen, ob die erste Übertragung pro Auftrag
        If CPK_Werte_Berechnen(Auftragsnummer, myVorgang, Merkmalsnummer, myMaschine, USG, OSG, UEG, OEG, SpalteCPK) = False Then
            MsgBox "Es wurden noch keine Messdaten übertragen. Dies ist die erste Messung des Auftrags, daher kann noch kein CPK-Wert berechnet werden.", vbInformation, "Hinweis"
            Exit Sub
        End If

        'Merkmal Bezeichnung
        Me.Angabe = Tabelle6.Cells(18, Starter.aktiveSpalte).Value
        
        SpcCounter = SpcCounter + 1
        If ErsteAnsicht Then
            Me.Show
        End If
        Exit Sub
  
    End If
Next i
Me.Hide
'Unload Me

End Sub

'Listbox
' >>> Python: 02_software/src/ramex/messwerterfassung.py: cpk_berechnen()
Function CPK_Werte_Berechnen(ByVal myAuftrag As String, ByVal myVorgang As String, ByVal myMerkmalsnummer As Integer, myMaschine As String, USG As Double, OSG As Double, _
UEG As Double, OEG As Double, Spalte_CPK As Integer) As Boolean

    On Error GoTo ErrorHandler

    Dim result As Variant
    result = DB_GET_CPK_Value(myAuftrag, myVorgang, myMerkmalsnummer, myMaschine)

    If IsEmpty(result) Or Not IsArray(result) Then
        CPK_Werte_Berechnen = False
        Exit Function
    End If

    If IsArray(result) Then
        Dim i As Integer, X As Integer
        Dim sum As Double, n As Integer
        Dim idDict As Object
        Dim values() As Double
        Dim means() As Double
        Dim osgs() As Double, usgs() As Double
        Dim oegs() As Double, uegs() As Double

        Set idDict = CreateObject("Scripting.Dictionary")

        n = UBound(result)
        sum = 0
        ReDim values(1 To n)

        ' IDs neu nummerieren
        Dim newID As Integer
        newID = 1
        For i = 1 To n
            If Not idDict.exists(result(i, 1)) Then
                idDict.Add result(i, 1), newID
                newID = newID + 1
            End If
            result(i, 1) = idDict(result(i, 1))
        Next i

        ' Mittelwert berechnen
        For i = 1 To n
            sum = sum + result(i, 0)
            values(i) = result(i, 0)
        Next i

        Dim Messfolgen As Integer, Teilgruppen As Integer
        Messfolgen = idDict.count

        If Messfolgen = 1 Then
            Image1.Visible = False
            With CPK_Auswertung.ListBox1
                .Clear
            End With
            Me.LA_CPK.Caption = "/"
            Me.LA_Cp.Caption = "/"
            Exit Function
        Else
            Image1.Visible = True
        End If

        If n = Messfolgen Then
            MsgBox "Die Anzahl der Messwerte entspricht der Anzahl der Messfolgen. Berechnung wird abgebrochen.", vbCritical, "Fehler"
            Exit Function
        End If

        Dim StValArr() As Double
        ReDim StValArr(1 To Messfolgen)
        ReDim means(1 To Messfolgen)
        ReDim osgs(1 To Messfolgen)
        ReDim usgs(1 To Messfolgen)
        ReDim oegs(1 To Messfolgen)
        ReDim uegs(1 To Messfolgen)

        Teilgruppen = n / Messfolgen
        Dim mean As Double
        mean = sum / n

        Dim stbArr() As Double
        ReDim stbArr(1 To Teilgruppen)

        ' Streuung berechnen
        Dim scatterX() As Double, scatterY() As Double
        ReDim scatterX(1 To n)
        ReDim scatterY(1 To n)
        Dim scatterIndex As Integer
        scatterIndex = 1

        For i = 1 To Messfolgen
            Dim groupIndex As Integer
            groupIndex = 0
            Dim groupSum As Double
            groupSum = 0
            For X = 1 To n
                If result(X, 1) = i Then
                    groupIndex = groupIndex + 1
                    stbArr(groupIndex) = result(X, 0)
                    groupSum = groupSum + result(X, 0)

                    scatterX(scatterIndex) = i
                    scatterY(scatterIndex) = result(X, 0)
                    scatterIndex = scatterIndex + 1
                End If
            Next X
            StValArr(i) = Application.WorksheetFunction.StDev(stbArr)
            StValArr(i) = StValArr(i) ^ 2
            means(i) = Format(groupSum / groupIndex, "0.000")
            osgs(i) = OSG
            usgs(i) = USG
            oegs(i) = OEG
            uegs(i) = UEG
        Next i

        Dim overallStdDev As Double
        overallStdDev = Application.WorksheetFunction.Average(StValArr)
        overallStdDev = Sqr(overallStdDev)

        ' Cp und Cpk berechnen
        Dim cp As Double, cpkUSG As Double, cpkOSG As Double, cpk As Double
        cp = 0.2 / (6 * overallStdDev)
        cpkUSG = (mean - USG) / (3 * overallStdDev)
        cpkOSG = (OSG - mean) / (3 * overallStdDev)
        cpk = WorksheetFunction.Min(cpkUSG, cpkOSG)

        ' Ergebnisse in ListBox eintragen (2 Spalten)
        Dim AnzeigeArray() As String
        Dim rowCount As Integer
        rowCount = 8

        ReDim AnzeigeArray(1 To rowCount - 2, 1 To 2)
        AnzeigeArray(1, 1) = "Mittelwert": AnzeigeArray(1, 2) = Format(mean, "0.000")
        AnzeigeArray(2, 1) = "Standardabweichung": AnzeigeArray(2, 2) = Format(overallStdDev, "0.0000")
'        AnzeigeArray(3, 1) = "Cp": AnzeigeArray(3, 2) = Format(cp, "0.000")
'        AnzeigeArray(4, 1) = "Cpk": AnzeigeArray(4, 2) = Format(cpk, "0.000")
        AnzeigeArray(3, 1) = "Teilgruppengröße": AnzeigeArray(3, 2) = Teilgruppen
        AnzeigeArray(4, 1) = "Messfolgen": AnzeigeArray(4, 2) = Messfolgen
        AnzeigeArray(5, 1) = "Anzahl Einzelwerte": AnzeigeArray(5, 2) = n
        AnzeigeArray(6, 1) = "Toleranzbreite": AnzeigeArray(6, 2) = Format(OSG - USG, "0.000")

        With CPK_Auswertung.ListBox1
            .Clear
            .ColumnCount = 2
            .ColumnWidths = "120 pt;90 pt"
            .List = AnzeigeArray
        End With

        ' Labels aktualisieren
        Me.LA_CPK.Caption = Format(cpk, "0.00")
        Me.LA_Cp.Caption = Format(cp, "0.00")

        Tabelle6.Cells(17, Spalte_CPK).Value = Format(cpk, "0.00")

        ' Diagramm aktualisieren
        Dim minScale As Double, maxScale As Double
        minScale = USG - 0.1
        maxScale = OSG + 0.1

        Dim maxAnzeige As Integer, startIndex As Integer
        Dim StartIndexScatter As Integer, ScatterAnzeige As Integer
        maxAnzeige = 25
        startIndex = 1
        StartIndexScatter = 1
        ScatterAnzeige = maxAnzeige * Teilgruppen

        If Messfolgen > maxAnzeige Then
            startIndex = (Messfolgen - maxAnzeige) + 1
            StartIndexScatter = ((startIndex * Teilgruppen) + 1) - Teilgruppen
        Else
            maxAnzeige = Messfolgen
            ScatterAnzeige = maxAnzeige * Teilgruppen
        End If

        Dim meansShort(), osgsShort(), usgsShort(), oegsShort(), uegsShort()
        Dim scatterXShort(), scatterYShort()
        ReDim meansShort(0 To maxAnzeige - 1)
        ReDim osgsShort(0 To maxAnzeige - 1)
        ReDim usgsShort(0 To maxAnzeige - 1)
        ReDim oegsShort(0 To maxAnzeige - 1)
        ReDim uegsShort(0 To maxAnzeige - 1)
        ReDim scatterXShort(0 To ScatterAnzeige - 1)
        ReDim scatterYShort(0 To ScatterAnzeige - 1)

        For i = 0 To maxAnzeige - 1
            meansShort(i) = means(startIndex + i)
            osgsShort(i) = osgs(startIndex + i)
            usgsShort(i) = usgs(startIndex + i)
            oegsShort(i) = oegs(startIndex + i)
            uegsShort(i) = uegs(startIndex + i)
        Next i

        For i = 0 To ScatterAnzeige - 1
            scatterXShort(i) = scatterX(i + 1)
            scatterYShort(i) = scatterY(StartIndexScatter + i)
        Next i

        Sheets("Diagramm").ChartObjects("Diagramm 1").Activate
        ActiveChart.ChartArea.Select
        ActiveChart.SeriesCollection(1).Name = "Mittelwert"
        ActiveChart.SeriesCollection(1).values = meansShort
        ActiveChart.SeriesCollection(1).XValues = WorksheetFunction.Transpose(Application.Evaluate("ROW(" & startIndex & ":" & Messfolgen & ")"))
        ActiveChart.SeriesCollection(2).Name = "Streuung"
        ActiveChart.SeriesCollection(2).XValues = scatterXShort
        ActiveChart.SeriesCollection(2).values = scatterYShort
        ActiveChart.SeriesCollection(3).Name = "OEG"
        ActiveChart.SeriesCollection(3).values = oegsShort
        ActiveChart.SeriesCollection(3).XValues = WorksheetFunction.Transpose(Application.Evaluate("ROW(" & startIndex & ":" & Messfolgen & ")"))
        ActiveChart.SeriesCollection(4).Name = "UEG"
        ActiveChart.SeriesCollection(4).values = uegsShort
        ActiveChart.SeriesCollection(4).XValues = WorksheetFunction.Transpose(Application.Evaluate("ROW(" & startIndex & ":" & Messfolgen & ")"))
        ActiveChart.SeriesCollection(5).Name = "OSG"
        ActiveChart.SeriesCollection(5).values = osgsShort
        ActiveChart.SeriesCollection(5).XValues = WorksheetFunction.Transpose(Application.Evaluate("ROW(" & startIndex & ":" & Messfolgen & ")"))
        ActiveChart.SeriesCollection(6).Name = "USG"
        ActiveChart.SeriesCollection(6).values = usgsShort
        ActiveChart.SeriesCollection(6).XValues = WorksheetFunction.Transpose(Application.Evaluate("ROW(" & startIndex & ":" & Messfolgen & ")"))

        With ActiveChart.Axes(xlValue)
            .MinimumScale = minScale
            .MaximumScale = maxScale
        End With

        LoadImageToUserForm
    End If

    CPK_Werte_Berechnen = True
    Exit Function

ErrorHandler:
    CPK_Werte_Berechnen = True
    MsgBox "Fehler " & Err.number & ": " & Err.Description, vbCritical, "Fehler"
End Function
