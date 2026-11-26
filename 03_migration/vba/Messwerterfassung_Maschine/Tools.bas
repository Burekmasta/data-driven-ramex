' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Tools
' Zweck       : Hilfsfunktionen: Toleranz-/Logikprüfung, Auftragsende, Geräteimporte, Raster.
' Ersetzt durch: 02_software/src/ramex/messwerterfassung.py, 02_software/src/ramex/messplatz.py
' Status      : teilweise übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 3 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

#If VBA7 Then
'  Code is running in the new VBA7 editor
     #If Win64 Then
     '  Code is running in 64-bit version of Microsoft Office
        Declare PtrSafe Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" ( _
        ByVal Locale As LongPtr, ByVal LCType As LongPtr, ByVal lpLCData As String, _
        ByVal cchData As LongPtr) As LongPtr
        
        Declare PtrSafe Function SetLocaleInfo Lib "kernel32" Alias "SetLocaleInfoA" ( _
        ByVal Locale As LongPtr, ByVal LCType As LongPtr, ByVal lpLCData As String) As Boolean
        
        Declare PtrSafe Function GetUserDefaultLCID Lib "kernel32" () As Long
     #Else
     '  Code is running in 32-bit version of Microsoft Office
        Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoA" ( _
        ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String, _
        ByVal cchData As Long) As Long
        
        Declare Function SetLocaleInfo Lib "kernel32" Alias "SetLocaleInfoA" ( _
        ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As String) As Boolean
        
        Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
     #End If
#Else
' Code is running in VBA version 6 or earlier
#End If

Const LOCALE_SDECIMAL = &HE
Const LOCALE_STHOUSAND = &HF
' >>> Python: entfällt (Python rechnet unabhängig von Ländereinstellungen)
Function getSystemTausender() As String
Dim lngID As Long, lngCVal As Long, msg As String
lngCVal = GetUserDefaultLCID()
msg = String(255, 0)
Call GetLocaleInfo(lngID, LOCALE_STHOUSAND, msg, 255)
msg = Left(msg, InStr(msg, Chr(0)) - 1)
getSystemTausender = msg
End Function
' >>> Python: entfällt (Python rechnet unabhängig von Ländereinstellungen)
Function getSystemDezimal() As String
Dim lngID As Long, lngCVal As Long, msg As String
lngCVal = GetUserDefaultLCID()
msg = String(255, 0)
Call GetLocaleInfo(lngID, LOCALE_SDECIMAL, msg, 255)
msg = Left(msg, InStr(msg, Chr(0)) - 1)
getSystemDezimal = msg
End Function

'Blatschutz = elring123test
' >>> Python: 02_software/src/ramex/messplatz.py: MessService.auftrag_beenden()
Sub Auftrag_Beenden_Alle()

If MsgBox(Prompt:="Auftrag wirklich beenden?", Buttons:=vbQuestion + vbYesNo) = vbNo Then Exit Sub

    Call DB_Schnittstelle.DB_Teilenummer_laden

    If Tabelle6.Cells(4, 2).Value <> "Update" Then
        Auftrag.TB_TL.text = Tabelle6.Cells(3, 2).Value
    End If

Auftrag.Show

End Sub
' >>> Python: entfällt (Testroutine)
Sub teeee()
'Text entfernen
Tabelle1.Range("A4:AF110").Select
Selection.ClearContents

End Sub
' >>> Python: entfällt
Function checkRegionsSettings() As Boolean
    
    checkRegionsSettings = False

    If getSystemTausender() = "'" Then
        If getSystemDezimal() = "." Then
            checkRegionsSettings = True
        End If
    End If
    
End Function
' >>> Python: entfällt (nicht RAM-Ex)
Sub Stabnummer_anzeigen()

    '***Sonderlösung für Dichtkegel und Farbmarkierung***
    If InStr(Tabelle6.Cells(13, 2).Value, "Farb") > 0 Then
            Chargenerfassung.Caption = "Charge"
            Chargenerfassung.Label1.Caption = "Bitte Charge eintragen"
            
            'Bereits dokumentirer Chargen anzeigen
            Call DbGetFarbCharge(Tabelle6.Cells(4, 2).Value)
        Else
            Chargenerfassung.Caption = "Stabnummer"
            Chargenerfassung.Label1.Caption = "Bitte Stabnummer eintragen"
    End If
    
    Chargenerfassung.TB_Stabnummer.SetFocus
    Chargenerfassung.Show

End Sub
' >>> Python: nicht übernommen (Quadra-Geräteimport, für RAM-Ex nicht aktiv)
Sub quadra_start()

Tabelle1.Cells(12, 2).Select

Dim i As Integer
Dim j As Integer
j = 1

'Code für das Messmikroskop X = X-ACHSE Y = Y-ACHSE L = Leer
xycode = Tabelle6.Cells(19, 2)

For i = 12 To 300 Step 3
    
    'L = Leer eins weiter spingen in der Spalte
    If Mid(xycode, j, 1) = "L" Then
    j = j + 1
    End If
    
        Select Case Mid(xycode, j, 1)
           Case "X"
            Tabelle1.Cells(i, 3).Value = "(X) " & Tabelle1.Cells(4, j + 1).Value & " | " & Tabelle1.Cells(5, j + 1).Value & " " & Tabelle1.Cells(6, j + 1).Value
            Tabelle1.Cells(i, 3).HorizontalAlignment = xlLeft
           j = j + 1
           Case "Y"
            Tabelle1.Cells(i + 1, 3).Value = "(Y) " & Tabelle1.Cells(4, j + 1).Value & " | " & Tabelle1.Cells(5, j + 1).Value & " " & Tabelle1.Cells(6, j + 1).Value
            Tabelle1.Cells(i, 3).HorizontalAlignment = xlLeft
           j = j + 1
        End Select
        
Next i

End Sub
' >>> Python: nicht übernommen (Quadra-Geräteimport, für RAM-Ex nicht aktiv)
Sub quadra_end()

Dim i As Integer
Dim j As Integer
j = 1

'Code für das Messmikroskop X = X-ACHSE Y = Y-ACHSE L = Leer
xycode = Tabelle6.Cells(19, 2)

For i = 12 To 300
    If Left(Tabelle1.Cells(i, 2).Value, 1) = "X" Then
    
    'L = Leer eins weiter spingen in der Spalte
    If Mid(xycode, j, 1) = "L" Then
    j = j + 1
    End If
    
        Select Case Mid(xycode, j, 1)
           Case "X"
            Tabelle1.Cells(7, j + 1).Value = Abs(Right(Tabelle1.Cells(i, 2).Value, 6)) / 1000
            Tabelle1.Cells(i, 3).HorizontalAlignment = xlCenter
           j = j + 1
           Case "Y"
            Tabelle1.Cells(7, j + 1).Value = Abs(Right(Tabelle1.Cells(i + 1, 2).Value, 6)) / 1000
            Tabelle1.Cells(i, 3).HorizontalAlignment = xlCenter
           j = j + 1
        End Select
        
        'löschen
        Tabelle1.Cells(i, 2).Value = ""
        Tabelle1.Cells(i + 1, 2).Value = ""
        Tabelle1.Cells(i + 2, 2).Value = ""
    End If
    Tabelle1.Cells(i, 3).Value = ""

Next i

End Sub
' >>> Python: 02_software/src/ramex/web/templates/messung.html (Kopfbereich)
Sub auftrag_anzeige()


Dim Teilenummer As String
Dim Auftragsnummer As String
Dim Maschine As String

Teilenummer = Tabelle6.Cells(3, 2).Value
Auftragsnummer = Tabelle6.Cells(4, 2).Value
Maschine = Tabelle6.Cells(5, 2).Value

Call DB_Messwerte_Anzeigen(Auftragsnummer, Teilenummer, Maschine, "")

Meldung.Show

End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: Merkmal (Formelfelder werden erkannt und gemeldet)
Sub Berechnung(spin As Integer)

    Dim m_index As Integer
    Dim az As Long
    Dim z10 As Long
    Dim z11 As Boolean
    Dim z12 As String
    Dim lngIndex As Long
    Dim zeileText As String

    z10 = 0
    z11 = True

    ' ListBox leeren
    Meldung.ListBox1.Clear

    ' Anzahl Zeilen berechnen
    az = Tabelle6.Cells(Rows.count, 5 + (spin * 5)).End(xlUp).Row - 20
    ' Letzte Zeit
    z12 = CStr(Tabelle6.Cells(20 + az, 9 + (spin * 5)))

    ' ListBox füllen
    For lngIndex = az To 1 Step -1
        z10 = z10 + 1

        ' Farbwechsel-Logik ignorieren (ListBox unterstützt keine ForeColor pro Zeile)
        If Tabelle6.Cells(20 + lngIndex, 9 + (spin * 5)) <> z12 Then
            z11 = Not z11
        End If
        z12 = Tabelle6.Cells(20 + lngIndex, 9 + (spin * 5))

        ' Zeile als Text zusammenbauen
        zeileText = "ID: " & z10 & " | Time: " & Tabelle6.Cells(20 + lngIndex, 9 + (spin * 5)) & _
                    " | Wert: " & Tabelle6.Cells(20 + lngIndex, 5 + (spin * 5))

        ' In ListBox einfügen
        Meldung.ListBox1.AddItem zeileText
    Next lngIndex

End Sub

' >>> Python: nicht übernommen (AMD, nicht RAM-Ex)
Sub AMD_berechnung()

    Dim az As Long
    Dim str1 As String, str2 As String, str3 As String
    Dim lngIndex As Long
    Dim zeileText As String

    ' ListBox leeren
    AMD_Filter.ListBox1.Clear

    ' Anzahl Zeilen ermitteln
    az = Tabelle1.Cells(Rows.count, 2).End(xlUp).Row

    ' ListBox füllen
    For lngIndex = 7 To az

        ' Wert 1
        If IsNumeric(Tabelle1.Cells(lngIndex, 2).Value) Then
            If Tabelle1.Cells(lngIndex, 2) = "" Then
                str1 = ""
            Else
                str1 = CStr(Round(Tabelle1.Cells(lngIndex, 2), 3))
            End If
        Else
            str1 = CStr(Tabelle1.Cells(lngIndex, 2))
        End If

        ' Wert 2
        If IsNumeric(Tabelle1.Cells(lngIndex, 3).Value) Then
            If Tabelle1.Cells(lngIndex, 3) = "" Then
                str2 = ""
            Else
                str2 = CStr(Round(Tabelle1.Cells(lngIndex, 3), 3))
            End If
        Else
            str2 = CStr(Tabelle1.Cells(lngIndex, 3))
        End If

        ' Wert 3
        If IsNumeric(Tabelle1.Cells(lngIndex, 4).Value) Then
            If Tabelle1.Cells(lngIndex, 4) = "" Then
                str3 = ""
            Else
                str3 = CStr(Round(Tabelle1.Cells(lngIndex, 4), 3))
            End If
        Else
            str3 = CStr(Tabelle1.Cells(lngIndex, 4))
        End If

        ' Zeile als Text zusammenbauen
        zeileText = "Zeile " & lngIndex & " | " & str1 & " | " & str2 & " | " & str3

        ' In ListBox einfügen
        AMD_Filter.ListBox1.AddItem zeileText

    Next lngIndex

    ' UserForm anzeigen
    AMD_Filter.Show

End Sub


' >>> Python: nicht übernommen (RWDR-Geräteimport)
Function RWDR_ImportNextFreeLine(ByVal myReihe As Integer, ByVal mySpalte As Integer) As Integer

Dim i As Integer

For i = myReihe To 100
    If Tabelle1.Cells(i, mySpalte) = "" Then Exit For
Next i

RWDR_ImportNextFreeLine = i

End Function
' >>> Python: nicht übernommen (Textimport)
Sub TI_Pfadauswahl()

Dim TI_Pfad As String
Dim TI_ver As String
Dim Datei
Dim zeilen
Dim i As Long
Dim Z As Integer
Dim myarray1() As String
Dim myarray2() As String
Dim FSO As Object
Dim SB As Integer 'Sichtbare einträge in der Liste
Set FSO = CreateObject("Scripting.filesystemobject")
SB = 4


'Datei einlesen Variante 1-2-3
TI_ver = Tabelle6.Cells(5, 5).Value
TI_Dat = Tabelle6.Cells(6, 5).Value

If TI_ver = "Keyence" Then
    Call KeyenceImport(TI_Dat)
    Exit Sub
End If

If Tabelle6.Cells(7, 5).Value = 1 Then ''Dateiname
    TI_Pfad = TI_ver & TI_Dat
Else
    'Auswahl mit FileDialog "C:\Users\Public\Documents\Zeiss\CALYPSO\workarea\results\"
    TI_Pfad = CHRDateiEinlesen(TI_ver)
End If

    Call Textimport_start(TI_Pfad)
    
End Sub
' >>> Python: nicht übernommen (Keyence-Geräteimport)
Sub KeyenceImport(ByVal myDateiname As String)

On Error GoTo myError

Dim FTPuser, FTPpassword, FilePath, RawWB
Dim FTPPath As String
    
    FTPuser = "<entfernt>"
    FTPpassword = "<entfernt>"
    FTPPath = "<entfernt>" & myDateiname & ".csv"
                                                  
    FilePath = "ftp://" & FTPuser & ":" & FTPpassword & "@" & FTPPath

    Set FTPWB = Workbooks.Open(Filename:=FilePath, ReadOnly:=True)
    FTPWB.Activate
     
    Application.DisplayAlerts = False
    ActiveWorkbook.SaveAs Filename:="C:\Temp\FTP.csv"
    ActiveWorkbook.Close
    Application.DisplayAlerts = True

    Dim FSO
    Dim Datei
    Dim Str_Text As String

    Set FSO = CreateObject("Scripting.FilesystemObject")
    Set Datei = FSO.OpentextFile("C:\Temp\FTP.csv")
    
    Dim i As Integer
    Dim myAnzahl As Integer
    
    i = 1
    myAnzahl = Tabelle7.Cells(2, 4)
    
    Dim myValue() As String
    ReDim myValue(1 To myAnzahl)
    
    Do While Not Datei.AtEndOfStream
        'Messwerte ins Array schreiben
        myValue(i) = Datei.ReadLine
        
        i = i + 1
        If i = myAnzahl + 1 Then i = 1
    Loop
    
    Datei.Close
        
    Dim myVar() As String
    Dim pasteSpalte As Integer
    
    For i = 1 To myAnzahl
        myVar = Split(myValue(i), ";")
        
        For X = 2 To 100
            'Merkmal Aktiv
            If Tabelle7.Cells(X, 2).Value = "X" Then
                
                pasteSpalte = Tabelle7.Cells(X, 7).Value + 1
                
                'Wert eintragen
                Tabelle1.Cells(i + 6, pasteSpalte).Value = Math.Round(CDbl(myVar(X + 5)), 3)
                'Tabelle1.Cells(i + 6, pasteSpalte).NumberFormat = "General"

            End If
            
            If Tabelle7.Cells(X, 4).Value = "" Then Exit For
        Next X
        
   Next i
        
Exit Sub

myError:
    MsgBox "Fehler beim Datenimport: " & Err.Description
End Sub

' >>> Python: 02_software/src/ramex/hallenplan.py: normalisiere_teilenummer()
Function EntferneLeerz(TempString)
    Dim Temp        As String
    Dim Zeichen     As String
    Dim NeuerString As String
    Dim Gefunden    As Boolean
    Dim i           As Integer
 
    Gefunden = False
    NeuerString = ""
 
    If IsNull(TempString) Then
        ' Wenn kein Inhalt im Feld vorhanden ist, wird die Funktion abgebrochen
        Exit Function
    Else
        Temp = CStr(TempString)
        For i = 1 To Len(Temp)
            Zeichen = Mid$(Temp, i, 1)
            If Zeichen = Chr(32) Then
                If Not Gefunden Then
                    Gefunden = True
                    NeuerString = NeuerString & Zeichen
                End If
            Else
                NeuerString = NeuerString & Zeichen
                Gefunden = False
            End If
        Next i
        EntferneLeerz = NeuerString
    End If
End Function
' >>> Python: 02_software/src/ramex/web/admin.py (Anmeldung für Stammdaten)
Sub loginanzeigen()
Login.Label1.Caption = "Version " & DVersion
Login.Show
End Sub
' >>> Python: 02_software/src/ramex/web/templates/messung.html (Formular leeren)
Sub werte_löschen()

Dim i As Integer
Dim X As Integer

For i = 1 To 30
    For X = 1 To Tabelle6.Cells(6, 5 + i * 5).Value
        Tabelle1.Cells(6 + X, 1 + i).Value = ""
        'Formel einfügen
        If Tabelle6.Cells(13, 5 + i * 5).Value <> 0 Then
            Tabelle1.Cells(6 + X, 1 + i).FormulaLocal = Tabelle6.Cells(13, 5 + i * 5).Value
        End If
    Next X
Next i

End Sub
' >>> Python: 02_software/src/ramex/messplatz.py: MessService.auftrag_beenden()
Sub Messung_ende()

'Array löschen
Erase SAPReturn
Erase Angabe

Application.CutCopyMode = True
Application.CellDragAndDrop = True

If Tabelle6.Visible = xlSheetHidden Or Tabelle6.Visible = xlSheetVisible Then
Tabelle6.Visible = xlSheetVeryHidden
Tabelle7.Visible = xlSheetVeryHidden
End If

Workbooks.Open Filename:=Tabelle6.Cells(13, 2).Value

ThisWorkbook.Close True

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: Vorpruefung.pruefe()
Function ToleranzCheck(ByVal reihe As Integer, ByVal Spalte As Integer) As Boolean

'''Prüfer welches Trennzeichen hinterlegt ist
Dim Punkt As Boolean
If Application.International(xlDecimalSeparator) = "." Then
Punkt = True ''  UserForm.Controls("TextBox" & 1).Value = Replace(UserForm.Controls("TextBox" & 1).Value, ",", ".")
Else
Punkt = False
End If

Dim wert1 As Double
Dim wert2 As Double
Dim T6Col  As Integer
T6Col = 10 + ((Spalte - 2) * 5)
ToleranzCheck = False 'Default gut
 
       If Tabelle6.Cells(3, T6Col).Value <> 0 Then 'Merkmal Aktiv
            If Tabelle6.Cells(12, T6Col).Value = 1 Then 'Toleranzprüfung Aktiv
                If IsNumeric(Tabelle1.Cells(reihe, Spalte).Value) = False Then
                     ToleranzCheck = True
                Else
                    If IsEmpty(Tabelle1.Cells(reihe, Spalte).Value) = True Then

                    Else
                        If Punkt = True Then
                            wert1 = Replace(Tabelle1.Cells(reihe, Spalte).Value, ",", ".")
                            wert2 = Replace(Tabelle6.Cells(4, T6Col).Value, ",", ".")
                        Else
                            wert1 = Tabelle1.Cells(reihe, Spalte).Value
                            wert2 = Tabelle6.Cells(4, T6Col).Value
                        End If
                        
                        'Zu Klein
                        If wert1 < wert2 Then
                            ToleranzCheck = True
                        End If
                        
                        'Zu Groß
                        If Punkt = True Then
                            wert2 = Replace(Tabelle6.Cells(5, T6Col).Value, ",", ".")
                        Else
                            wert2 = Tabelle6.Cells(5, T6Col).Value
                        End If
                        
                        If wert1 > wert2 Then
                            ToleranzCheck = True
                        End If
                    End If
                End If
            End If
        End If
           
End Function
' >>> Python: 02_software/src/ramex/messwerterfassung.py: logik_check()
Function LogikCheck(ByVal reihe As Integer, ByVal Spalte As Integer) As String

'''Prüfer welches Trennzeichen hinterlegt ist
Dim Punkt As Boolean
If Application.International(xlDecimalSeparator) = "." Then
Punkt = True ''  UserForm.Controls("TextBox" & 1).Value = Replace(UserForm.Controls("TextBox" & 1).Value, ",", ".")
Else
Punkt = False
End If

'Hier wird die maximal zulässige Abweichung zur Toleranzmitte angegeben,der Anwender bekommte bei überschreitung eine Info
Dim MaXAbweichung As Double
MaXAbweichung = 0.7


Dim myEingabe As Double
Dim myUsg As Double
Dim myOsg As Double

Dim T6Col  As Integer
T6Col = 10 + ((Spalte - 2) * 5)

Dim TCheck As Boolean
TCheck = False 'Default gut
LogikCheck = "False" 'Default gut
 
       If Tabelle6.Cells(3, T6Col).Value <> 0 Then 'Merkmal Aktiv
            If Tabelle6.Cells(12, T6Col).Value = 1 Then 'Toleranzprüfung Aktiv
                If IsNumeric(Tabelle1.Cells(reihe, Spalte).Value) = False Then
                     LogikCheck = "Keine Zahl"
                Else
                    If IsEmpty(Tabelle1.Cells(reihe, Spalte).Value) = True Then

                    Else
                         If Punkt = True Then
                            myEingabe = Replace(Tabelle1.Cells(reihe, Spalte).Value, ",", ".")
                            myUsg = Replace(Tabelle6.Cells(4, T6Col).Value, ",", ".")
                            myOsg = Replace(Tabelle6.Cells(5, T6Col).Value, ",", ".")
                        Else
                            myEingabe = Tabelle1.Cells(reihe, Spalte).Value
                            myUsg = Tabelle6.Cells(4, T6Col).Value
                            myOsg = Tabelle6.Cells(5, T6Col).Value
                        End If
                        
                        'Zu Klein
                        If myEingabe < myUsg Then
                            TCheck = True
                        End If
                        
                        'Zu Groß
                        If myEingabe > myOsg Then
                            TCheck = True
                        End If
                        
                    End If
                End If
            End If
        End If
           
'Die Maximale Abweichung wird nur geprüft wenn die Standardprüfung N.i.O. ist
If TCheck = True Then
                         
    Dim myMin As Double
    Dim myMax As Double
    Dim Toleranzmitte As Double
    
    Toleranzmitte = myUsg + (myOsg - myUsg / 2)
    myMin = myUsg - MaXAbweichung
    myMax = myOsg + MaXAbweichung
    
    'Zu Klein
    If myEingabe < myMin Then
        LogikCheck = "True"
    End If
                        
    'Zu Groß
    If myEingabe > myMax Then
        LogikCheck = "True"
    End If
    
End If
               
End Function


' >>> Python: 02_software/src/ramex/web/templates/messung.html (rote Felder bei Toleranzverletzung)
Sub ToleranzCheckFormatierung(start_zeile As Integer, end_zeile As Integer, reihe As Integer, OSG As Double, USG As Double)

''    Dezimaltrennzeichen.
''    ' Bedingte Formatierung
''    With ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe))
''        .FormatConditions.Add Type:=xlCellValue, Operator:=xlNotBetween, _
''        Formula1:=usg, Formula2:=osg
''       .FormatConditions(.FormatConditions.count).SetFirstPriority
''    End With
''
''    With ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe)).FormatConditions(1).Font
''        .Bold = True
''        .Italic = False
''        .Color = -16776961
''        .TintAndShade = 0
''    End With
''
''    ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe)).FormatConditions(1).StopIfTrue = False
    
     ' Bedingte Formatierung
    With ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe))
        .FormatConditions.Add Type:=xlCellValue, Operator:=xlNotBetween, _
            Formula1:="=" & USG & "", Formula2:="=" & OSG & ""
       .FormatConditions(.FormatConditions.count).SetFirstPriority
    End With

    With ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe)).FormatConditions(1).Font
       .Bold = True
        .Italic = False
        .Color = -16776961
        .TintAndShade = 0
    End With
    
    ActiveSheet.Range(Cells(start_zeile, reihe), Cells(end_zeile, reihe)).FormatConditions(1).StopIfTrue = False
    
End Sub
' >>> Python: entfällt
Public Sub DelBedingteFormatierung()

Tabelle1.Cells.FormatConditions.Delete

End Sub
' >>> Python: nicht übernommen (Geräteimport)
Public Function CHRDateiEinlesen(myInitialPath As String) As String
    Dim oFileDialog As FileDialog
    Set oFileDialog = Application.FileDialog(msoFileDialogFilePicker)
    With oFileDialog
        .Title = "Import CHR"
        .InitialFileName = myInitialPath
        .Filters.Add "CHR-Dateien", "*.txt", 1
        .ButtonName = "Import"
        If .Show = -1 Then CHRDateiEinlesen = .SelectedItems(1)
    End With
End Function
' >>> Python: 02_software/src/ramex/messwerterfassung.py: merkmal_aus_text()
Function FindMekmalIndex(myMerkmal As String) As Integer

If Len(myMerkmal) = 1 Then myMerkmal = "000" & myMerkmal
If Len(myMerkmal) = 2 Then myMerkmal = "00" & myMerkmal
If Len(myMerkmal) = 3 Then myMerkmal = "0" & myMerkmal

Dim j As Integer

For j = 1 To 30
    If myMerkmal = SAPReturn(j, 4) Then Exit For
Next j

FindMekmalIndex = j

End Function
' >>> Python: entfällt (Testroutine)
Sub jsjjws()

MsgBox Tabelle1.Cells(8, 2).Font.ColorIndex

End Sub
' >>> Python: nicht übernommen (Raster-Anzeige)
Sub raster_laden(ByVal spalten As Integer, ByVal zeilen As Integer)

Dim X As Integer
Dim Y As Integer
Dim Counter As Integer
Dim newFrame As MSForms.Frame
Dim topPos As Integer
Dim leftPos As Integer
Dim ctl As Control
Dim myA As Boolean

Counter = 1
leftPos = -90
topPos = -90

For Y = 1 To zeilen
    For X = 1 To spalten
        Set newFrame = Raster.Controls.Add("forms.frame.1", "Fra" & Y)
        With newFrame
            .Top = topPos + (95 * Y)
            .Left = leftPos + (95 * X)
            .Width = 90
            .Height = 90
            .BorderStyle = fmBorderStyleSingle
            

            myA = False
            For i = 2 To 50
                myA = ToleranzCheck(6 + Counter, i)
                If myA Then Exit For
            Next i
            
            If myA Then
                .BackColor = RGB(255, 1, 1)
                .BorderColor = RGB(255, 1, 1)
            Else
                .BackColor = RGB(1, 255, 1)
                .BorderColor = RGB(1, 255, 1)
            End If

            .Caption = Counter
            .Font.Size = 14
        End With
         
        Counter = Counter + 1
    Next X
Next Y

'Fenstergröße anpassen
Raster.Width = (leftPos + (95 * X)) + 12
Raster.Height = (topPos + (95 * Y)) + 30
Raster.Show

End Sub
