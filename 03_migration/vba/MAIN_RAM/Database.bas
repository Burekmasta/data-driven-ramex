' ====================================================================================================
' Altsystem   : MAIN_RAM.xlsm
' Modul       : Database
' Zweck       : Lesen von ZeitArchiv/Data/RAMEX, Intervall je Teilenummer, Farb- und Timerlogik.
' Ersetzt durch: 02_software/src/ramex/hallenplan.py
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

Public Const Servername As String = "<entfernt>"
Public Const DBName As String = "EKTB_Leistungskennwerte"
Public Const ServerTimeout As String = "4"

Public Const DBConStr As String = _
    "PROVIDER=SQLOLEDB;" & _
    "Data Source=" & Servername & ";" & _
    "Initial Catalog=" & DBName & ";" & _
    "Trusted_Connection=yes;" & _
    "Timeout=" & ServerTimeout & ";"

Private Const SETTINGS_SHEET As String = "Settings"
Private Const DEFAULT_HOURS As Long = 24


'==============================================================
' Einstellungen aus dem Blatt "Settings" laden
'
' Spalte A = Teilenummer
' Spalte B = Stunden
'==============================================================
' >>> Python: 02_software/src/ramex/stammdaten.py: StammdatenRepo.intervalle() (früher Blatt Settings)
Private Function LoadPartTimeSettings( _
    ByVal settingsSheet As Worksheet) As Object

    Dim settings As Object
    Dim lastRow As Long
    Dim rowIndex As Long

    Dim partNumber As String
    Dim hoursLimit As Double

    Set settings = CreateObject("Scripting.Dictionary")
    settings.CompareMode = vbTextCompare

    lastRow = settingsSheet.Cells( _
        settingsSheet.Rows.Count, "A").End(xlUp).Row

    For rowIndex = 2 To lastRow

        partNumber = NormalizePartNumber( _
            settingsSheet.Cells(rowIndex, "A").Value2)

        If Len(partNumber) > 0 Then

            If IsNumeric(settingsSheet.Cells(rowIndex, "B").Value2) Then

                hoursLimit = CDbl( _
                    settingsSheet.Cells(rowIndex, "B").Value2)

                If hoursLimit > 0 Then
                    settings(partNumber) = hoursLimit
                    Debug.Print "SETTINGS -> Teil=[" & partNumber & "] | Stunden=" & hoursLimit
                End If

            End If

        End If

    Next rowIndex

    Set LoadPartTimeSettings = settings

End Function


'==============================================================
' Teilenummern vereinheitlichen
'
' Entfernt:
' - normale Leerzeichen
' - geschützte Leerzeichen
' - Tabulatoren
' - Zeilenumbrüche
'
' Dadurch werden SQL- und Excel-Werte vergleichbar.
'==============================================================
' >>> Python: 02_software/src/ramex/hallenplan.py: normalisiere_teilenummer()
Private Function NormalizePartNumber( _
    ByVal partNumberValue As Variant) As String

    Dim partNumber As String

    If IsNull(partNumberValue) Then
        NormalizePartNumber = vbNullString
        Exit Function
    End If

    partNumber = CStr(partNumberValue)

    partNumber = Replace(partNumber, Chr$(160), "")
    partNumber = Replace(partNumber, vbTab, "")
    partNumber = Replace(partNumber, vbCr, "")
    partNumber = Replace(partNumber, vbLf, "")
    partNumber = Replace(partNumber, " ", "")

    NormalizePartNumber = UCase$(Trim$(partNumber))

End Function


'==============================================================
' Individuelle Stundenzahl ermitteln
'
' Wenn die Teilenummer nicht im Settings-Blatt vorhanden ist,
' werden standardmäßig 24 Stunden verwendet.
'==============================================================
' >>> Python: 02_software/src/ramex/hallenplan.py: berechne_status()
Private Function GetHoursLimit( _
    ByVal partNumber As String, _
    ByVal partTimeSettings As Object) As Double

    Dim normalizedPartNumber As String

    normalizedPartNumber = NormalizePartNumber(partNumber)

    'Debug.Print "PRUEFUNG -> Teil=[" & normalizedPartNumber & "]"

    If partTimeSettings.Exists(normalizedPartNumber) Then

        GetHoursLimit = CDbl(partTimeSettings(normalizedPartNumber))

        'Debug.Print "   GEFUNDEN! Stunden=" & GetHoursLimit

    Else

        GetHoursLimit = DEFAULT_HOURS

        'Debug.Print "   NICHT GEFUNDEN -> Default=" & DEFAULT_HOURS

    End If

End Function


'==============================================================
' Reststunden als ganze Zahl berechnen
'
' Beispiel bei 8 Stunden:
' 8, 7, 6, 5 ... 0, -1, -2
'==============================================================
' >>> Python: 02_software/src/ramex/hallenplan.py: berechne_status(), stunden_grenzen()
Private Function GetRemainingHours( _
    ByVal lastDate As Date, _
    ByVal hoursLimit As Double) As Long

    Dim elapsedFullHours As Long

    elapsedFullHours = DateDiff("h", lastDate, Now)

    GetRemainingHours = CLng(hoursLimit) - elapsedFullHours

End Function


' >>> Python: 02_software/src/ramex/hallenplan.py: hallenstatus() + 02_software/src/ramex/web/halle.py
Public Sub Ansicht_aktualisieren()

    Dim con As New ADODB.Connection
    Dim result As New ADODB.Recordset

    Dim wsOverview As Worksheet
    Dim wsSettings As Worksheet
    Dim partTimeSettings As Object

    Dim M_Nr() As String

    Dim MaArr() As String
    Dim TimeArr() As Date
    Dim PPlanArr() As String
    Dim PartArr() As String

    Dim StillArr() As Boolean
    Dim MaArr2() As String

    Dim x As Long
    Dim y As Long
    Dim i As Long

    Dim MaschineChecker As String

    Dim Befehl As String
    Dim befehl2 As String

    Dim shp As Shape

    Dim hoursLimit As Double
    Dim elapsedHours As Double
    Dim remainingHours As Long

    Dim currentPartNumber As String
    Dim machineName As String

    On Error GoTo ErrorHandler

    Set wsOverview = ActiveSheet
    Set wsSettings = ThisWorkbook.Worksheets(SETTINGS_SHEET)

    Set partTimeSettings = LoadPartTimeSettings(wsSettings)

    x = -1
    y = 0

    Befehl = _
        "SELECT " & _
        "ZeitArchiv.Maschine, " & _
        "ZeitArchiv.NIO, " & _
        "ZeitArchiv.Teilenummer, " & _
        "ZeitArchiv.Datum " & _
        "FROM [EKTB_Leistungskennwerte].[dbo].[ZeitArchiv] " & _
        "LEFT JOIN [EKTB_Leistungskennwerte].[dbo].[Data] " & _
        "ON ZeitArchiv.Maschine = Data.Maschine " & _
        "AND ZeitArchiv.Auftrag = Data.Auftrag " & _
        "WHERE Data.Abteilung = 'Insel 4 RAM' " & _
        "ORDER BY ZeitArchiv.Maschine, ZeitArchiv.Datum"

    befehl2 = _
        "SELECT Maschine, Stillstand " & _
        "FROM RAMEX"

    MaschineChecker = vbNullString

    con.Open DBConStr

    Set result = con.Execute(Befehl)

    Do While Not result.EOF

        If MaschineChecker <> CStr(result(0).Value) Then

            x = x + 1

            ReDim Preserve MaArr(x)
            ReDim Preserve TimeArr(x)
            ReDim Preserve PPlanArr(x)
            ReDim Preserve PartArr(x)

        End If

        MaArr(x) = Trim$(CStr(result(0).Value))

        If Not IsNull(result(3).Value) Then
            TimeArr(x) = CDate(result(3).Value)
        End If

        If IsNull(result(1).Value) Then
            PPlanArr(x) = vbNullString
        Else
            PPlanArr(x) = Trim$(CStr(result(1).Value))
        End If

        If IsNull(result(2).Value) Then

            PartArr(x) = vbNullString

        Else

            PartArr(x) = NormalizePartNumber( _
                result(2).Value)

        End If
        
        Debug.Print "SQL -> Maschine=[" & MaArr(x) & _
            "] | Teil=[" & PartArr(x) & _
            "] | Datum=[" & TimeArr(x) & "]"
        
        MaschineChecker = MaArr(x)

        result.MoveNext

    Loop

    result.Close

    Set result = con.Execute(befehl2)

    Do While Not result.EOF

        ReDim Preserve MaArr2(y)
        ReDim Preserve StillArr(y)

        MaArr2(y) = Trim$(CStr(result(0).Value))

        If IsNull(result(1).Value) Then
            StillArr(y) = False
        Else
            StillArr(y) = CBool(result(1).Value)
        End If

        y = y + 1
        result.MoveNext

    Loop

    result.Close
    con.Close

    Set result = Nothing
    Set con = Nothing

    Application.ScreenUpdating = False

    For Each shp In wsOverview.Shapes

        If Left$(shp.Name, 2) = "EX" Then

            M_Nr = Split(shp.Name, " ")

            If UBound(M_Nr) < 1 Then
                GoTo NextShape
            End If

            machineName = Trim$(M_Nr(1))

            If Right$(shp.Name, 2) = "_T" _
               Or Right$(shp.Name, 4) = "_BSP" Then

                shp.Visible = False

                shp.Line.ForeColor.RGB = _
                    RGB(184, 184, 184)

                shp.Fill.ForeColor.RGB = _
                    RGB(184, 184, 184)

            Else

                'Keine Messwerte gefunden: Blau
                shp.Line.ForeColor.RGB = _
                    RGB(135, 206, 250)

                shp.Fill.ForeColor.RGB = _
                    RGB(176, 226, 255)

            End If

            If x >= 0 Then

                For i = 0 To x

                    currentPartNumber = _
                        NormalizePartNumber(PartArr(i))

                    hoursLimit = GetHoursLimit( _
                        currentPartNumber, _
                        partTimeSettings)

                    '--------------------------------------------
                    ' Prüfungs-Timer
                    '--------------------------------------------
                    If MaArr(i) & "_T" = machineName Then

                        shp.Visible = True

                        remainingHours = GetRemainingHours( _
                            TimeArr(i), _
                            hoursLimit)

                        shp.TextFrame2.TextRange.Characters.Text = _
                            CStr(remainingHours) & " h"

                    End If

                    '--------------------------------------------
                    ' Biege- und Sichtprüfungs-Timer
                    '--------------------------------------------
                    If MaArr(i) & "_BSP" = machineName Then

                        shp.Visible = False

                        remainingHours = GetRemainingHours( _
                            TimeArr(i), _
                            hoursLimit)

                        shp.TextFrame2.TextRange.Characters.Text = _
                            CStr(remainingHours) & " h"

                    End If

                    '--------------------------------------------
                    ' Maschinenfarbe
                    '--------------------------------------------
                    If MaArr(i) = machineName Then

                        elapsedHours = _
                            DateDiff("n", TimeArr(i), Now) / 60

                        If UCase$(Trim$(PPlanArr(i))) = "NIO" Then

                            'NIO: Rot
                            shp.Line.ForeColor.RGB = _
                                RGB(255, 0, 0)

                            shp.Fill.ForeColor.RGB = _
                                RGB(255, 193, 193)

                        ElseIf elapsedHours >= hoursLimit Then

                            'Individuelle Zeit überschritten: Rot
                            shp.Line.ForeColor.RGB = _
                                RGB(255, 0, 0)

                            shp.Fill.ForeColor.RGB = _
                                RGB(255, 193, 193)

                        Else

                            'Zeit noch nicht überschritten: Grün
                            shp.Line.ForeColor.RGB = _
                                RGB(34, 139, 34)

                            shp.Fill.ForeColor.RGB = _
                                RGB(144, 238, 144)

                        End If

                    End If

                Next i

            End If

            '--------------------------------------------
            ' Maschinenstillstand
            ' überschreibt die vorherige Farbe
            '--------------------------------------------
            If y > 0 Then

                For i = 0 To y - 1

                    If machineName = MaArr2(i) Then

                        If StillArr(i) = True Then

                            shp.Line.ForeColor.RGB = _
                                RGB(89, 89, 89)

                            shp.Fill.ForeColor.RGB = _
                                RGB(217, 217, 217)

                        End If

                        Exit For

                    End If

                Next i

            End If

        End If

NextShape:
    Next shp

CleanExit:

    Application.ScreenUpdating = True

    On Error Resume Next

    If Not result Is Nothing Then
        If result.State <> 0 Then
            result.Close
        End If
    End If

    If Not con Is Nothing Then
        If con.State <> 0 Then
            con.Close
        End If
    End If

    Set result = Nothing
    Set con = Nothing
    Set partTimeSettings = Nothing
    Set wsSettings = Nothing
    Set wsOverview = Nothing

    Exit Sub

ErrorHandler:

    MsgBox _
        "Fehler beim Aktualisieren der Maschinenübersicht:" & _
        vbCrLf & _
        Err.Number & " - " & Err.Description, _
        vbCritical, _
        "Ansicht aktualisieren"

    Resume CleanExit

End Sub


' >>> Python: 02_software/src/ramex/hallenplan.py: LeistungskennwerteRepo.stillstaende()
Public Sub DB_RAM_Stillstand()

    Dim con As New ADODB.Connection
    Dim result As New ADODB.Recordset

    Dim Befehl As String
    Dim objListItem As ListItem
    Dim i As Long

    On Error GoTo ErrorHandler

    Befehl = _
        "SELECT Maschine, Stillstand " & _
        "FROM RAMEX"

    con.Open DBConStr

    Set result = con.Execute(Befehl)

    With Maschinenstillstand.ListView1

        .ListItems.Clear
        .ColumnHeaders.Clear

        .View = lvwReport
        .FullRowSelect = True
        .Gridlines = True
        .LabelEdit = lvwManual
        .MultiSelect = True

        .ColumnHeaders.Add _
            Text:="Maschine", _
            Width:=334, _
            Alignment:=lvwColumnLeft

        i = 0

        Do While Not result.EOF

            Set objListItem = .ListItems.Add( _
                i + 1, _
                Text:=CStr(result(0).Value))

            If Not IsNull(result(1).Value) Then

                If CBool(result(1).Value) = True Then
                    objListItem.Checked = True
                End If

            End If

            result.MoveNext
            i = i + 1

        Loop

    End With

CleanExit:

    On Error Resume Next

    If Not result Is Nothing Then
        If result.State <> 0 Then
            result.Close
        End If
    End If

    If Not con Is Nothing Then
        If con.State <> 0 Then
            con.Close
        End If
    End If

    Set result = Nothing
    Set con = Nothing
    Set objListItem = Nothing

    Maschinenstillstand.Show

    Exit Sub

ErrorHandler:

    MsgBox _
        "Fehler beim Laden der Maschinenstillstände:" & _
        vbCrLf & _
        Err.Number & " - " & Err.Description, _
        vbCritical, _
        "Datenbankfehler"

    Resume CleanExit

End Sub


' >>> Python: 02_software/src/ramex/hallenplan.py: LeistungskennwerteRepo.setze_stillstand()
Public Sub DB_RAM_Stillstand_Update( _
    ByVal myMaschine As String, _
    ByVal myValue As Boolean)

    Dim con As New ADODB.Connection
    Dim Befehl As String
    Dim myStr As String

    On Error GoTo ErrorHandler

    If myValue = True Then
        myStr = "1"
    Else
        myStr = "0"
    End If

    Befehl = _
        "UPDATE RAMEX SET " & _
        "Stillstand = " & myStr & " " & _
        "WHERE Maschine = '" & _
        Replace(myMaschine, "'", "''") & "'"

    con.Open DBConStr
    con.BeginTrans

    con.Execute Befehl

    con.CommitTrans
    con.Close

    Set con = Nothing

    Exit Sub

ErrorHandler:

    On Error Resume Next

    If Not con Is Nothing Then

        If con.State <> 0 Then
            con.RollbackTrans
            con.Close
        End If

    End If

    Set con = Nothing

    MsgBox _
        "Die Änderung konnte nicht gespeichert werden:" & _
        vbCrLf & _
        Err.Number & " - " & Err.Description, _
        vbCritical, _
        "Datenbankfehler"

End Sub
