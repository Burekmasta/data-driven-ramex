' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : TextImport
' Zweck       : Import von Messgeräte-Textdateien mit einfacher Formelauswertung.
' Ersetzt durch: nicht übernommen (für RAM-Ex nicht aktiv)
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

'===========================================================
'  WerteBerechnung(tokens) As Double
'
'  Beschreibung:
'  ---------------------------------------------
'  Diese Funktion wertet einen Ausdruck aus, der
'  **maximal aus 3 Token** besteht:
'
'        TOKEN1   OPERATOR   TOKEN2
'
'  Beispiele:
'        5 + 1
'        3 * '2'
'        '7' - 4
'        '3' / '1'
'
'  Regeln für die Token:
'  ---------------------------------------------
'  1) Ganzzahl-Token (z.B. "5", "12"):
'       - Bedeutet: Hole den Wert aus dem Arbeitsblatt
'         "Textimport" in Spalte 8 und Zeile = der Zahl.
'
'         Beispiel: Token = "5"
'         -> Wert = Textimport.Cells(5, 8).Value
'
'
'  2) Quoted-Number-Token (z.B. "'5'", "'12'"):
'       - Bedeutet: Benutze die Zahl DIREKT
'         (kein Tabellen-Lookup!)
'
'         Beispiel: Token = "'5'"
'         -> Wert = 5
'
'
'  3) Erlaubte Operatoren:
'         +    -    *    /
'
'
'  4) Es gibt KEINE Klammerlogik in dieser vereinfachten Version.
'     Operator-Priorität spielt keine Rolle (immer 3 Tokens!)
'
'
'  Zweck:
'  ---------------------------------------------
'  Diese Funktion ist eine extrem einfache und
'  stabile Rechenroutine für Ausdrücke mit nur
'  einem Operator.
'
'===========================================================

Sub Textimport_start(TI_Pfad As String)

    Dim Str_Text As String
    Dim my_Text As String
    Dim FSO2 As Object
    Dim zeilen()
    Dim Y As Integer
    Dim j As Integer
    Dim i As Integer
    Dim erg_split
    Dim erg_str As String
    Dim erg As Double
    Dim Zahlover As Boolean
    Dim TI_zeile As String
    Dim splitterstr As String
    Dim WerteAusgeben As Boolean
    
    On Error GoTo ErrorHandler

    If Dir(TI_Pfad) = "" Then
        MsgBox "Fehler bei der Datenübertragung, der zum Datenimport hinterlegte Pfad (" & TI_Pfad & ") existiert nicht!", vbInformation
        Exit Sub
    End If
    
    'Zwischenspeicher bereinigen Tabelle7 Spalte 8
    Call ClearTextimportColumn
    
    
    ' Inputmethode 1
    i = 0
    Open TI_Pfad For Input As #1
    Do While Not EOF(1)
        Line Input #1, my_Text
        ReDim Preserve zeilen(i)
        zeilen(i) = my_Text
        i = i + 1
    Loop
    Close #1

    ' Werte aus Zeilen bestimmen
    For Y = 2 To 1001
        
        Dim v As Variant
        v = Tabelle7.Cells(Y, 2).Value  ' Spalte B in Zeile Y (anpassen, falls nötig)

        Select Case True
            Case IsEmpty(v) Or IsNull(v) Or Len(Trim$(CStr(v))) = 0
                ' Leer -> raus
                Exit Sub
        
            Case UCase$(Trim$(CStr(v))) = "R"
                ' Fall "R"
                'Berechnung
                
                splitterstr = Tabelle7.Cells(Y, 3).Value
                
                Dim Berechnung As String
                Berechnung = splitterstr  'z.B. 4+5*'3
                
                Dim tokens As Variant
                tokens = TokensAuslesen(Berechnung) 'z.B. 4+5*'3 wird gesplittet
                
                'Rechnung durchführen
                erg = WerteBerechnung(tokens)
                
                'Runden
                erg = Math.Round(erg, Tabelle7.Cells(Y, 5).Value)
                
                Tabelle7.Cells(Y, 8).Value = erg 'Zwischenspeicher

                WerteAusgeben = True
                
                If Tabelle7.Cells(Y, 6).Value = 0 Then
                            
                    WerteAusgeben = False
        
                End If
                
                If Tabelle7.Cells(Y, 6).Value = "" Then
                            
                    WerteAusgeben = False
        
                End If
                
                 If WerteAusgeben Then
                            
                    Tabelle1.Cells(CInt(Tabelle7.Cells(Y, 6).Value), CInt(Tabelle7.Cells(Y, 7).Value)).Value = erg
        
                End If
                
            Case IsNumeric(v)
                ' Numerischer Inhalt
                ' Were importieren
                
                TI_zeile = Tabelle7.Cells(Y, 2).Value
                TI_zeile = TI_zeile - 1
                zeilen(TI_zeile) = EntferneLeerz(zeilen(TI_zeile))
                splitterstr = Tabelle7.Cells(Y, 3).Value
                
                'Textimport
                Select Case splitterstr

                Case Is = "zeiss"
                
                    erg_split = Split(zeilen(TI_zeile), vbTab)
                    Tabelle7.Cells(Y, 8).Value = Math.Round(erg_split(5) / 1, Tabelle7.Cells(Y, 5).Value) 'Zwischenspeicher
                    Tabelle1.Cells(CInt(Tabelle7.Cells(Y, 6).Value), CInt(Tabelle7.Cells(Y, 7).Value)).Value = Math.Round(erg_split(5) / 1, Tabelle7.Cells(Y, 5).Value)

                Case Is = "mitutoyo"


                    erg_str = zeilen(TI_zeile)

                    Dim c As Long
                    Dim foundSpace As Boolean
                    Dim tempStr As String
                    Dim resultStr As String
                    foundSpace = False
                    tempStr = ""

                    erg_str = Replace(erg_str, "Konzentrizit.", "Konzentrizit")
                    
                    ' Schritt 1: Nach erstem Leerzeichen suchen und danach Zeichen sammeln
                    For c = 1 To Len(erg_str)
                        Dim ch As String
                        ch = Mid(erg_str, c, 1)

                        If Not foundSpace Then
                            If ch = " " Then foundSpace = True
                        Else
                            If (ch Like "[0-9]" Or ch = "," Or ch = ".") Then
                                tempStr = tempStr & ch
                            ElseIf Len(tempStr) > 0 Then
                                Exit For
                            End If
                        End If
                    Next c

                    ' Schritt 2: Komma durch Punkt ersetzen (für dein System)
                    resultStr = Replace(tempStr, ",", ".")

                    ' Schritt 3: Auf exakt drei Nachkommastellen kürzen (nicht runden)
                    Dim punktPos As Long
                    punktPos = InStr(resultStr, ".")

                    If punktPos > 0 And Len(resultStr) >= punktPos + 3 Then
                        resultStr = Mid(resultStr, 1, punktPos + 3)
                    ElseIf punktPos > 0 Then
                        ' Weniger als 3 Nachkommastellen ? mit Nullen auffüllen
                        resultStr = resultStr & String(3 - (Len(resultStr) - punktPos), "0")
                    Else
                        MsgBox "Keine gültige Dezimalzahl gefunden: " & resultStr
                        Exit Sub
                    End If

                    ' Schritt 4: In Zelle schreiben
                    If IsNumeric(resultStr) Then


                        With Tabelle7.Cells(Y, 8)
                            .NumberFormat = "0.000"
                            .Value = CDbl(resultStr)
                        End With

           
                        WerteAusgeben = True
                        
                        If Tabelle7.Cells(Y, 6).Value = 0 Then
                                    
                            WerteAusgeben = False
                
                        End If
                        
                        If Tabelle7.Cells(Y, 6).Value = "" Then
                                    
                            WerteAusgeben = False
                
                        End If
                        
                            If WerteAusgeben Then
                                        
                                With Tabelle1.Cells(CInt(Tabelle7.Cells(Y, 6).Value), CInt(Tabelle7.Cells(Y, 7).Value))
                                .NumberFormat = "0.000"
                                .Value = CDbl(resultStr)
                            End With
                
                        End If
                        

                    Else
                        MsgBox "Ungültiger Zahlenwert in Mitutoyo-Zeile: " & resultStr
                    End If


                Case Else
                    erg_split = Split(zeilen(TI_zeile), Tabelle7.Cells(Y, 3).Value)
                    erg_str = Replace(erg_split(Tabelle7.Cells(Y, 4).Value), ".", ",")
                    erg_str = Replace(erg_str, "-", "")
                    erg_str = Trim(erg_str)

                    For j = 1 To Len(erg_str)
                        Zahlover = False
                        If Not IsNumeric(Mid(erg_str, j, 1)) Then Zahlover = True
                        If Mid(erg_str, j, 1) = "," Then Zahlover = False
                        If Zahlover = True Then Exit For
                    Next j

                    erg = Math.Round(Mid(erg_str, 1, j), Tabelle7.Cells(Y, 5).Value)
                    Tabelle7.Cells(Y, 8).Value = erg 'Zwischenspeicher
                    Tabelle1.Cells(CInt(Tabelle7.Cells(Y, 6).Value), CInt(Tabelle7.Cells(Y, 7).Value)).Value = erg

            End Select
        
            Case Else
                ' Alles andere -> raus
                Exit Sub
        End Select
           
    Next Y

    Exit Sub

ErrorHandler:
    MsgBox "Fehler bei der Datenübertragung, bitte überprüfen Sie die Einstellungen", vbInformation
    Exit Sub

End Sub

Sub ClearTextimportColumn()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Textimport")
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, 8).End(xlUp).Row
    
    ' Alles außer Zeile 1 löschen
    If lastRow > 1 Then
        ws.Range("H2:H" & lastRow).ClearContents
    End If
End Sub

Public Function TokensAuslesen(ByVal expr As String) As Variant
    Dim tokens As Collection: Set tokens = New Collection
    
    Dim i As Long, n As Long
    Dim ch As String
    Dim buf As String
    
    expr = Trim$(expr)
    n = Len(expr)
    i = 1
    
    Do While i <= n
        ch = Mid$(expr, i, 1)
        
        ' Leerzeichen ignorieren
        If ch = " " Or ch = vbTab Then
            i = i + 1
            GoTo NextChar
        End If
        
        '--- Ganzzahl sammeln (nur 0-9)
        If ch Like "[0-9]" Then
            buf = ""
            Do While i <= n
                ch = Mid$(expr, i, 1)
                If ch Like "[0-9]" Then
                    buf = buf & ch
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            tokens.Add buf
            GoTo NextChar
        End If
        
        '--- Quote: '...' als EIN Token
        If ch = "'" Then
            buf = "'"
            i = i + 1
            Do While i <= n
                ch = Mid$(expr, i, 1)
                buf = buf & ch
                i = i + 1
                If ch = "'" Then Exit Do
            Loop
            tokens.Add buf
            GoTo NextChar
        End If
        
        '--- Operator / Klammer / sonstiges Zeichen einzeln
        tokens.Add ch
        i = i + 1

NextChar:
    Loop
    
    ' Collection ? Array
    Dim arr() As Variant, k As Long
    ReDim arr(0 To tokens.count - 1)
    For k = 1 To tokens.count
        arr(k - 1) = tokens(k)
    Next k

    TokensAuslesen = arr
End Function

Public Function WerteBerechnung(ByVal tokens As Variant) As Double
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Textimport")

    Dim leftVal As Double
    Dim rightVal As Double
    Dim op As String

    '--- Token 1 ---------------------------------------------------
    If Left$(tokens(0), 1) = "'" Then
        leftVal = CDbl(Mid$(tokens(0), 2, Len(tokens(0)) - 2))
    Else
        leftVal = CDbl(ws.Cells(CLng(tokens(0)), 8).Value)
    End If

    '--- Operator ---------------------------------------------------
    op = CStr(tokens(1))

    '--- Token 2 ----------------------------------------------------
    If Left$(tokens(2), 1) = "'" Then
        rightVal = CDbl(Mid$(tokens(2), 2, Len(tokens(2)) - 2))
    Else
        rightVal = CDbl(ws.Cells(CLng(tokens(2)), 8).Value)
    End If

    '--- Rechnen ----------------------------------------------------
    Select Case op
        Case "+"
            WerteBerechnung = leftVal + rightVal
        Case "-"
            WerteBerechnung = leftVal - rightVal
        Case "*"
            WerteBerechnung = leftVal * rightVal
        Case "/"
            If rightVal = 0 Then
                WerteBerechnung = 0
            Else
                WerteBerechnung = leftVal / rightVal
            End If
    End Select
End Function

Sub RWDR_Textimport()

Dim Datei
Dim FSO
Dim Str_Text As String
Dim zeilen
Dim i As Long
Dim j As Integer
Dim Aussen As Double
Dim AussenMax As Double
Dim Höhe As Double
Dim Konz As Double

Dim pos As Integer


Set FSO = CreateObject("Scripting.FilesystemObject")
Set Datei = FSO.OpentextFile(Tabelle6.Cells(4, 5).Value)
Str_Text = Datei.readall
Datei.Close

'Punkt durch Komma ersetzen
Str_Text = Replace(Str_Text, ".", ",")

zeilen = Split(Str_Text, vbCrLf)

'Werte aus Zeilen bestimmen
For i = 0 To UBound(zeilen)

    'Aussendurchmesser
    If InStr(LCase(zeilen(i)), "au") > 0 And InStr(LCase(zeilen(i)), "max") = 0 Then
        pos = InStr(zeilen(i), "=") + 1
        Aussen = CDbl(Mid(zeilen(i), pos))
        For j = 2 To 31
            If InStr(LCase(Tabelle1.Cells(4, j)), "au") > 0 And InStr(LCase(Tabelle1.Cells(4, j)), "max") = 0 Then
                Tabelle1.Cells(RWDR_ImportNextFreeLine(7, j), j).Value = Aussen
            End If
        Next j
    End If
    
    'Aussendurchmesser MAX
    If InStr(LCase(zeilen(i)), "au") > 0 And InStr(LCase(zeilen(i)), "max") > 0 Then
        pos = InStr(zeilen(i), "=") + 1
        AussenMax = CDbl(Mid(zeilen(i), pos))
        For j = 2 To 31
            If InStr(LCase(Tabelle1.Cells(4, j)), "au") > 0 And InStr(LCase(Tabelle1.Cells(4, j)), "max") > 0 Then
                Tabelle1.Cells(RWDR_ImportNextFreeLine(7, j), j).Value = AussenMax
            End If
        Next j
    End If
    
    'Höhe
    If InStr(LCase(zeilen(i)), "höhe") > 0 Then
        pos = InStr(zeilen(i), "=") + 1
        Höhe = CDbl(Mid(zeilen(i), pos))
        For j = 2 To 31
            If InStr(LCase(Tabelle1.Cells(4, j)), "höhe") > 0 Then
                Tabelle1.Cells(RWDR_ImportNextFreeLine(7, j), j).Value = Höhe
            End If
        Next j
    End If
    
    'Konzentrizität
    If InStr(LCase(zeilen(i)), "konz") > 0 Then
        pos = InStr(zeilen(i), "=") + 1
        Konz = CDbl(Mid(zeilen(i), pos))
        For j = 2 To 31
        If InStr(LCase(Tabelle1.Cells(4, j)), "konz") > 0 Then
            Tabelle1.Cells(RWDR_ImportNextFreeLine(7, j), j).Value = Konz
        End If
    Next j
    End If

Next i


End Sub
