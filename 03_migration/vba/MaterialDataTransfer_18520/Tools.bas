' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Tools
' Zweck       : Hilfsfunktionen: Export lesen, Spalten/Kennwerte finden, Mails, DSC-Import, Vorschau.
' Ersetzt durch: 02_software/src/ramex/zwick.py, 02_software/src/ramex/kennwerte.py,
'                02_software/src/ramex/benachrichtigung.py, 02_software/src/ramex/db.py
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit
Public Abbrechen As Boolean
Public Dateiname As String
'Sub Menuopen()
'
'On Error GoTo ende
'
'Dim Datei
'Dim Ordner
'Dim i As Integer
'Dim FSO As Object
'Set FSO = CreateObject("Scripting.filesystemobject")
'
'Hauptmenu.ListView1.ListItems.Clear
'Hauptmenu.ListView1.ColumnHeaders.Clear
'Dim objListItem As ListItem
'i = 0
'
'With Hauptmenu.ListView1
'         .View = lvwReport
'         .FullRowSelect = True
'         .Gridlines = True
'         .LabelEdit = lvwManual
'         .MultiSelect = False
'         .ColumnHeaders.Add Text:="Dateiname", Width:=204, Alignment:=lvwColumnLeft
'         .ColumnHeaders.Add Text:="Datum", Width:=90, Alignment:=lvwColumnLeft
'         .SortKey = 1
'         .SortOrder = lvwDescending
'         .Sorted = True
'
'         'Einlesen
'         If Tabelle2.Cells(2, 3).Value = "" Then
'            For Each Datei In FSO.GetFolder(ExcelExportPath).Files
'            Set objListItem = .ListItems.Add(i + 1, Text:=CStr(Datei.Name))
'            objListItem.SubItems(1) = VBA.Format(CStr(Datei.DateCreated), "yyyy-mm-dd hh:mm")
'            Next
'         End If
'         For Each Datei In FSO.GetFolder(ExcelExportPath).Files
'            If Datei.Name = Tabelle2.Cells(2, 3).Value Then
'               Set objListItem = .ListItems.Add(i + 1, Text:=CStr(Datei.Name))
'               objListItem.SubItems(1) = VBA.Format(CStr(Datei.DateCreated), "yyyy-mm-dd hh:mm")
'            End If
'         Next
'
'End With
'
'Hauptmenu.ListView1.HideSelection = False
'Hauptmenu.ListView1.FullRowSelect = True
'Hauptmenu.ListView1.ListItems.Item(1).Selected = True
'Hauptmenu.ListView1.ListItems.Item(1).EnsureVisible
'
'ende:
'
'Hauptmenu.Show
'
'End Sub

'Sub aktualisieren()
'
'Dim Datei
'Dim Ordner
'Dim i As Integer
'Dim FSO As Object
'Set FSO = CreateObject("Scripting.filesystemobject")
'
'Hauptmenu.ListView1.ListItems.Clear
'Hauptmenu.ListView1.ColumnHeaders.Clear
'Dim objListItem As ListItem
'i = 0
'
''Importdatei leeren
'Tabelle2.Cells(2, 3).Value = ""
'
'With Hauptmenu.ListView1
'         .View = lvwReport
'         .FullRowSelect = True
'         .Gridlines = True
'         .LabelEdit = lvwManual
'         .MultiSelect = False
'         .ColumnHeaders.Add Text:="Dateiname", Width:=204, Alignment:=lvwColumnLeft
'         .ColumnHeaders.Add Text:="Datum", Width:=90, Alignment:=lvwColumnLeft
'         .SortKey = 1
'         .SortOrder = lvwDescending
'         .Sorted = True
'
'         'Einlesen
'         For Each Datei In FSO.GetFolder(ExcelExportPath).Files
'         Set objListItem = .ListItems.Add(i + 1, Text:=CStr(Datei.Name))
'         objListItem.SubItems(1) = VBA.Format(CStr(Datei.DateCreated), "yyyy-mm-dd hh:mm")
'         Next
'
'End With
'
'
'Hauptmenu.ListView1.HideSelection = False
'Hauptmenu.ListView1.FullRowSelect = True
'Hauptmenu.ListView1.ListItems.Item(1).Selected = True
'Hauptmenu.ListView1.ListItems.Item(1).EnsureVisible
'
'End Sub
' >>> Python: 02_software/src/ramex/zwick.py: lese_export()
Public Function GetDataClosedWB(SourcePath As String, _
    SourceFile As String, sourceSheet As String, _
        SourceRange As String, TargetRange As Range) As Boolean
    'Holt einen Bereich aus einer _geschlossenen_ Arbeitsmappe
    'Nur in VBA zu verwenden; nicht aus einer Tabellenzelle heraus
    ' wird durch die HoleDaten aufgerufen
    Dim strQuelle       As String
    Dim Zeilen          As Long
    Dim Spalten         As Byte
    On Error GoTo InvalidInput
    strQuelle = "'" & SourcePath & "[" & SourceFile & "]" & sourceSheet & "'!" & Range(SourceRange).Cells(1, 1).Address(0, 0)
    Zeilen = Range(SourceRange).Rows.Count
    Spalten = Range(SourceRange).Columns.Count
    With TargetRange.Cells(1, 1).Resize(Zeilen, Spalten)
        .Formula = "=IF(" & strQuelle & "="""",""""," & strQuelle & ")"
        .Value = .Value
    End With
    GetDataClosedWB = True
    Exit Function
InvalidInput:
    MsgBox "Die Quelldatei oder der Quellbereich ist ungültig!", vbExclamation, "Get data from closed Workbook"
    GetDataClosedWB = False
End Function

' >>> Python: 02_software/src/ramex/zwick.py: lese_export()
Public Sub HoleDaten(Dateiname As String)
    ' Die Funktion arbeitet mit der obrigen GetDataClosedWB zusammen
    Dim Pfad            As String
    Dim Blatt           As String
    Dim Bereich         As String
    Dim Ziel            As Range
    
    Pfad = ExcelExportPath
    Blatt = "Ergebnisse serie"  ' von welcher Tabelle soll er holen?
    Bereich = "A1:AH400"   ' aus welchem Bereich soll er holen?
    Set Ziel = Tabelle1.Range("A1")  ' in welchen Bereich soll er kopieren? Genauer gesagt: Bei welcher Zelle soll er anfangen, Datein reinzukopieren? Bsp: ActiveCell geht auch
    If GetDataClosedWB(Pfad, Dateiname, Blatt, Bereich, Ziel) Then
    'Daten Import aufrufen
    End If
    
End Sub
' >>> Python: 02_software/src/ramex/transfer.py (Kopfdaten aus 'Parameter serie')
Sub Zusatzinformation()

Zusatzinfo.Show

End Sub
' >>> Python: 02_software/src/ramex/benachrichtigung.py: mail_spec_fehlt()
Sub email_Entwicklung(Material As String, PROCESS As String)

Dim OutApp As Object
Dim OutMail As Object
Dim rng As Range
Dim msg1 As String


Set OutApp = CreateObject("Outlook.Application")
Set OutMail = OutApp.createitem(0)


msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>Toleranzprüfung nicht möglich!<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<br><html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=3><b>Diese E-Mail wurde automatisch erstellt.<sub></sub></i></b></font></font><br>" & "</body></html>"

On Error Resume Next
' Change the mail address and subject in the macro before you run it.

With OutMail
    .To = Tabelle2.Cells(5, 3).Value
    .cc = ""
    .BCC = ""
    .Subject = "Material nicht in der Datenbank vorhanden | Material: " & Material & " Verfahren: " & PROCESS
    .HTMLBody = msg1
    '.Attachments.Add ActiveWorkbook.FullName
    '.Attachments.Add ("C:\temp\Chart1.png")
    '.Attachments.Add ("C:\temp\Chart2.png")
    .display
End With
'SendKeys "^{ENTER}"
On Error GoTo 0

Set OutMail = Nothing
Set OutApp = Nothing

End Sub
' >>> Python: 02_software/src/ramex/benachrichtigung.py: mail_nio()
Sub email_senden_NIO(Auftrag As String, myProbenid As String, ByVal Nest As String, Werkstoff As String, myPrüfmethode As String, myStatus As String, PNest As Boolean)

Dim OutApp As Object
Dim OutMail As Object
Dim rng As Range
Dim msg1 As String
Dim myPm As String
Dim myVerlauf As String

Set OutApp = CreateObject("Outlook.Application")
Set OutMail = OutApp.createitem(0)

If PNest Then
    Select Case myStatus
    
        Case Is = "FL IO"
            myVerlauf = ""
                    
        Case Is = "FL RI IO"
            myVerlauf = "Bereits geprüft: Flachzug"
        
        Case Is = "FL RÜ IO"
            myVerlauf = "Bereits geprüft: Flachzug"
            
        Case Is = "Frei"
            
            Select Case myPrüfmethode
                
                Case Is = "Rückstellverhalten"
                    myVerlauf = "Bereits geprüft: Flachzug\Ringzug"
                    
                Case Is = "Ringzug"
                    myVerlauf = "Bereits geprüft: Flachzug\Rückstellverhalten"
                    
                Case Else
                    myVerlauf = ""
                    
            End Select
            
        Case Else
            myVerlauf = ""
            
    End Select
Else
    myVerlauf = ""
End If

myPm = "Prüfmethode: " & myPrüfmethode

msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #FF0000 ><font size=20><b>Gesperrt!<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<br><html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>" & Nest & "<sub></sub></i></b></font></font><br><br>" & "</body></html>"

If myVerlauf <> "" Then
    msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>" & myVerlauf & "<sub></sub></i></b></font></font>" & "</body></html>"
End If

msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>" & myPm & "<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>Die Physikalischen Werte können Sie im Dataviewer einsehen.<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<br><html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=3><b>Diese E-Mail wurde automatisch erstellt.<sub></sub></i></b></font></font><br>" & "</body></html>"

On Error Resume Next
' Change the mail address and subject in the macro before you run it.

With OutMail
    
    If Left(Werkstoff, 2) = "MF" Then
        .To = Tabelle2.Cells(8, 3).Value
        
    Else
    
        If myPrüfmethode = "Schlauchzug" Then
            .To = Tabelle2.Cells(10, 3).Value
        Else
            .To = Tabelle2.Cells(3, 3).Value
        End If
        
  
    End If
    
    .cc = ""
    .BCC = ""
    .Subject = "Materialprüfung Auftrag: " & Auftrag & "/ ProbenID: " & myProbenid & "/ MNr: " & Vorschau.ComboBox1.Text & " Ergebnis: Nicht in Ordnung"
    .HTMLBody = msg1
    '.Attachments.Add ActiveWorkbook.FullName
    '.Attachments.Add ("C:\temp\Chart1.png")
    '.Attachments.Add ("C:\temp\Chart2.png")
    .display
End With
'SendKeys "^{ENTER}"
On Error GoTo 0

Set OutMail = Nothing
Set OutApp = Nothing

End Sub

' >>> Python: 02_software/src/ramex/benachrichtigung.py: mail_io()
Sub email_senden_IO(Auftrag As String, myProbenid As String, Werkstoff As String)


Dim OutApp As Object
Dim OutMail As Object
Dim rng As Range
Dim msg1 As String


Set OutApp = CreateObject("Outlook.Application")
Set OutMail = OutApp.createitem(0)

msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #008000 ><font size=20><b>Freigabe!<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<br><html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>Die Probe wurde automatisiert freigegeben.<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=5><b>Die Physikalischen Werte können Sie im Dataviewer einsehen.<sub></sub></i></b></font></font><br>" & "</body></html>"
msg1 = msg1 & "<br><html><head></head><body bgcolor=""#ffffff"">" & "<font color = #000000 ><font size=3><b>Diese E-Mail wurde automatisch erstellt.<sub></sub></i></b></font></font><br>" & "</body></html>"


On Error Resume Next
' Change the mail address and subject in the macro before you run it.

With OutMail
    If Left(Werkstoff, 2) = "MF" Then
    .To = Tabelle2.Cells(7, 3).Value
    Else
    .To = Tabelle2.Cells(4, 3).Value
    End If
    .cc = ""
    .BCC = ""
    .Subject = "Materialprüfung Auftrag: " & Auftrag & " / ProbenID: " & myProbenid & " / MNr: " & Vorschau.ComboBox1.Text & " Ergebnis: In Ordnung"
    .HTMLBody = msg1
    '.Attachments.Add ActiveWorkbook.FullName
    '.Attachments.Add ("C:\temp\Chart1.png")
    '.Attachments.Add ("C:\temp\Chart2.png")
    .display
End With
'SendKeys "^{ENTER}"
On Error GoTo 0

Set OutMail = Nothing
Set OutApp = Nothing

End Sub
' >>> Python: 02_software/src/ramex/zwick.py: lese_export()
Sub Daten_Laden(BDichte As Boolean, BKugel As Boolean, BShore As Boolean)
'
'Dim strTablename As String
'Dim strTablename2 As String
'
'strTablename = Tools.getTablenameParameter(Dateiname)
'strTablename2 = Tools.getTablenameErgebnisse(Dateiname)

Dim letztespalte As Integer

Worksheets("Import").Cells.ClearContents

Call HoleDaten(Dateiname)

If BDichte Then
letztespalte = Tabelle1.Cells(1, 256).End(xlToLeft).column
Tabelle1.Cells(1, letztespalte + 1).Value = "Dichte"
End If

If BKugel Then
letztespalte = Tabelle1.Cells(1, 256).End(xlToLeft).column
Tabelle1.Cells(1, letztespalte + 1).Value = "Kugel"
End If

If BShore Then
letztespalte = Tabelle1.Cells(1, 256).End(xlToLeft).column
Tabelle1.Cells(1, letztespalte + 1).Value = "Shore"
End If

Unload Hauptmenu

End Sub
' >>> Python: 02_software/src/ramex/pruefplan.py: bestimme_ablauf()
Sub Vorschau_Starten()

'Daten aus Excel auslesen

Dim strTablename
Dim strTablename2
Dim strText1(13) As String
Dim strText2(13) As String
Dim i As Integer
Dim myTeilenummer As String
Dim RingRück As Boolean
Dim Prüfmethode As String
Dim Prüfkörper As String

myTeilenummer = "none"

If Hauptmenu.ListView1.ListItems.Count <> 0 Then
    Dateiname = Hauptmenu.ListView1.SelectedItem.Text
    Else
    MsgBox "Bitte Zeile auswählen"
    Exit Sub
End If

strTablename = Tools.getTablenameParameter(Dateiname)

Vorschau.ListBox1.Clear
Vorschau.ListBox1.ColumnCount = 2
Vorschau.ListBox1.ColumnWidths = "80;180"

'Parameter einlesen / "0" = Leer
For i = 1 To 13
    strText1(i) = ExecuteExcel4Macro("'" & ExcelExportPath & "[" & Dateiname & "]" & strTablename & "'!" & Cells(i, 1).Address(ReferenceStyle:=xlR1C1))
    strText2(i) = ExecuteExcel4Macro("'" & ExcelExportPath & "[" & Dateiname & "]" & strTablename & "'!" & Cells(i, 3).Address(ReferenceStyle:=xlR1C1))
    
    If strText1(i) <> "0" Then
        With Vorschau.ListBox1

            If strText2(i) = "0" Then strText2(i) = ""
              
             Select Case strText1(i)
             
              
                Case Is = "Charge"
                Vorschau.ListBox1.AddItem ("Charge:")
                .List(.ListCount - 1, 1) = strText2(i)
                
                Case Is = "Auftrags-Nr."
                Vorschau.ListBox1.AddItem ("Auftrag:")
                .List(.ListCount - 1, 1) = strText2(i)
                
                Case Is = "Prüfkörper"
                Vorschau.ListBox1.AddItem ("Prüfkörper:")
                .List(.ListCount - 1, 1) = strText2(i)
                Prüfkörper = strText2(i)
                
                Case Is = "Werkstoff"
                Vorschau.ListBox1.AddItem ("Material:")
                .List(.ListCount - 1, 1) = strText2(i)
                         
                Case Is = "Material"
                Vorschau.ListBox1.AddItem ("Material:")
                .List(.ListCount - 1, 1) = strText2(i)
                      
                Case Is = "Prüfer"
                Vorschau.ListBox1.AddItem ("Prüfer:")
                .List(.ListCount - 1, 1) = strText2(i)
                       
                Case Is = "Teile-Nr."
                Vorschau.ListBox1.AddItem ("Teilenummer:")
                .List(.ListCount - 1, 1) = strText2(i)
                myTeilenummer = strText2(i)
                
                Case Is = "Teilenummer"
                Vorschau.ListBox1.AddItem ("Teilenummer:")
                .List(.ListCount - 1, 1) = strText2(i)
                myTeilenummer = strText2(i)
                
                Case Is = "Verfahren"
                Vorschau.ListBox1.AddItem ("Verfahren:")
                .List(.ListCount - 1, 1) = strText2(i)
                
                Case Is = "Prüfmethode"
                Prüfmethode = strText2(i)
                
                Case Is = "Bemerkung"
                Vorschau.TextBox1.Text = strText2(i)
               
                Case Is = "Probenherstellungsdatum"
                Vorschau.TB_Datum.Text = Format(strText2(i), "dd.mm.yyyy")
                          
            End Select
                    
        End With
    End If
Next i


'Prüfen ob die Teilenummer einer | Flachzug;Moldflon | Ringzug | FL;RI;RÜ | Prüfung unterliegt

If Tools.checkHeadline(Prüfmethode) Then
    Vorschau.LA_Methode.Caption = "Prüfmethode: " & Prüfmethode
Else
    MsgBox "Ungültige Prüfmethode <" & Prüfmethode & ">.", vbExclamation, "Info"
    Exit Sub
End If

Vorschau.LA_ProbenID.Visible = False
Vorschau.TB_ProbenId.Visible = False
Vorschau.CommandButton3.Visible = False



If Prüfkörper = "Flachzug gespritzt" Then
    'MF
    Vorschau.Caption = "Vorschau Moldflon"
Else
    If Database_tools.Teilenummer_vorhanden(myTeilenummer) Then
        
         
        'Kombi True = FL RI RÜ / False = FL RI
        Dim Kombi As Boolean
        Kombi = Database_tools.DB_KOMBI_FL_RI_RÜ(myTeilenummer)
        
        If Kombi Then
            'FL RI RÜ
            Vorschau.Caption = "Vorschau Flach, Ring und Rück"
        Else
            'FL und RI
            Vorschau.Caption = "Vorschau Flach und Ring"
        End If
        
        
        If Prüfmethode = "Flachzug" Then
             
             If MsgBox("Kombi-Prüfung zur Teilenummer <" & myTeilenummer & "> gefunden!" & vbCrLf & vbCrLf & "Nur Flachzug prüfen?", vbYesNo, "Abfrage") = vbNo Then
                 
                 If Kombi Then
                     MsgBox "Bitte beachten Sie das für diese Teilenummer zur Materialfreigabe, der Ringzug und das Rückstellverhalten geprüft werden müssen", vbInformation, "Info"
                 Else
                     MsgBox "Bitte beachten Sie das für diese Teilenummer zur Materialfreigabe, der Ringzug geprüft werden müssen", vbInformation, "Info"
                 End If
             Else
             
                'Nur Flachzug
                Vorschau.Caption = "Vorschau Flachzug"
             
             End If
             
        Else
             
            Select Case Prüfmethode
                                    
                Case Is = "Ringzug"
                
                    Vorschau.LA_ProbenID.Visible = True
                    Vorschau.TB_ProbenId.Visible = True
                    Vorschau.CommandButton3.Visible = True
                         
                Case Is = "Rückstellverhalten"
                                         
                    If Not Kombi Then
                             
                        MsgBox "Erforderlich:(FL-RI), falsche Prüfmethode!! >" & Prüfmethode, vbInformation, "Info"
                        Exit Sub
                             
                    End If
                                             
                    Vorschau.LA_ProbenID.Visible = True
                    Vorschau.TB_ProbenId.Visible = True
                    Vorschau.CommandButton3.Visible = True
                         
                 Case Else
                     MsgBox "Falsche Prüfmethode!! >" & Prüfmethode, vbInformation, "Info"
                     Exit Sub
                            
            End Select
                                        
        End If
                
      
    Else
        'FL oder  Schlauchzug
        
        Select Case Prüfmethode
        
            Case Is = "Flachzug"
            
                Vorschau.Caption = "Vorschau Flachzug"
                
            Case Is = "Schlauchzug"
            
                 Vorschau.Caption = "Vorschau Schlauchzug"
            Case Else
            
                MsgBox "Falsche Prüfmethode!! >" & Prüfmethode, vbInformation, "Info"
                Exit Sub
         End Select
       
    End If
End If

Vorschau.Show

End Sub

' >>> Python: 02_software/src/ramex/db.py: Repository.dsc_ablegen(), Befehl `python -m ramex dsc`
Sub DSC_Import(myP As String)

Dim fd As Office.FileDialog
Dim strFile As String
Dim i As Integer
Dim myFiles() As Variant

i = 0
Set fd = Application.FileDialog(msoFileDialogFilePicker)
  
With fd
 
    .Filters.Clear
    .Filters.Add "PDF Files", "*.pdf?", 1
    .Title = "Choose an PDF file"
    .AllowMultiSelect = True
 
    .InitialFileName = DscImportPath
    Dim varFile As Variant
    
    If .Show = True Then
        For Each varFile In .SelectedItems
        ReDim Preserve myFiles(i)
            myFiles(i) = Trim(varFile)
'            MsgBox Trim(varFile)
            i = i + 1
         Next
    End If
 
End With

On Error GoTo fail

For i = 0 To UBound(myFiles)
    Call Database_tools.DB_add_DSC_File(Right(myFiles(i), InStr(1, StrReverse(myFiles(i)), "\") - 1), myFiles(i), myP)
Next i

fail:

End Sub

' >>> Python: 02_software/src/ramex/zwick.py: ZwickExport.spalten_index()
Function checkHeadline(myHeadline As String) As Boolean

Select Case myHeadline
    
    Case Is = "Rückstellverhalten"
        checkHeadline = True
        
    Case Is = "Flachzug"
        checkHeadline = True
         
    Case Is = "Ringzug"
        checkHeadline = True
        
    Case Is = "Schlauchzug"
        checkHeadline = True
        
    Case Else
        checkHeadline = False
        
End Select

End Function
' >>> Python: 02_software/src/ramex/zwick.py: ZwickExport.nester()
Function getNestspalte(ByVal Xcou As Integer, strHead() As String) As Integer

'Default falls keine Nestspalte gefunden wird
getNestspalte = 0

Dim j As Integer

For j = 1 To Xcou
                                        
    Select Case strHead(j)
                                                                 
    Case Is = "N-Nr" 'NEST
        befehl = befehl & "NEST,"
        getNestspalte = j 'Return
                            
    Case Is = "Nest-Nr." 'NEST
        befehl = befehl & "NEST,"
        getNestspalte = j 'Return
        
    Case Is = "Nest Nr." 'NEST
        befehl = befehl & "NEST,"
        getNestspalte = j 'Return
        
    End Select
                                    
Next j

End Function
' >>> Python: 02_software/src/ramex/kennwerte.py: kennwert_fuer_ueberschrift()
Function getSpalte(mystrHead() As String, myValue1 As String, myValue2, myXcou) As String

Dim i As Integer
getSpalte = 0 'Default: Kein Eintrag gefunden

For i = 1 To myXcou
    If mystrHead(i) <> "" Then
        If mystrHead(i) = myValue1 Or mystrHead(i) = myValue2 Then
            getSpalte = i
            Exit For
        End If
    End If
Next i

End Function
' >>> Python: 02_software/src/ramex/kennwerte.py
Function getKennwerte(kurzform As String) As String
 
    Select Case kurzform
                    
        Case Is = "s-B"
        getKennwerte = "BRUCHSPANNUNG_LAENGS"
                        
        Case Is = "sB"
        getKennwerte = "BRUCHSPANNUNG_LAENGS"
        
        Case Is = "s-BQ"
        getKennwerte = "BRUCHSPANNUNG_QUER"
                        
        Case Is = "sBQ"
        getKennwerte = "BRUCHSPANNUNG_QUER"
                                
        Case Is = "s-M"
        getKennwerte = "ZUGFESTIGKEIT_LAENGS"
                        
        Case Is = "sM"
        getKennwerte = "ZUGFESTIGKEIT_LAENGS"
        
        Case Is = "s-Q"
        getKennwerte = "ZUGFESTIGKEIT_QUER"
                        
        Case Is = "sQ"
        getKennwerte = "ZUGFESTIGKEIT_QUER"
                        
        Case Is = "e-B"
        getKennwerte = "BRUCHDEHNUNG_LAENGS"
                        
        Case Is = "eB"
        getKennwerte = "BRUCHDEHNUNG_LAENGS"
        
        Case Is = "e-BQ"
        getKennwerte = "BRUCHDEHNUNG_QUER"
                        
        Case Is = "eBQ"
        getKennwerte = "BRUCHDEHNUNG_QUER"
                        
        Case Is = "e-M"
        getKennwerte = "DEHNUNG_BEI_ZUGFESTIGKEIT_LAENGS"
                        
        Case Is = "eM"
        getKennwerte = "DEHNUNG_BEI_ZUGFESTIGKEIT_LAENGS"
                        
        Case Is = "e-MQ"
        getKennwerte = "DEHNUNG_BEI_ZUGFESTIGKEIT_QUER"
                        
        Case Is = "eMQ"
        getKennwerte = "DEHNUNG_BEI_ZUGFESTIGKEIT_QUER"
        
        Case Is = "E-Modul"
        getKennwerte = "EMODUL"
        
        Case Is = "Emod"
        getKennwerte = "EMODUL"
                        
        Case Is = "S0"
        getKennwerte = "QUERSCHNITT"
        
        Case Is = "SO"
        getKennwerte = "QUERSCHNITT"
                        
        Case Is = "N-Nr"
        getKennwerte = "NEST"

        Case Is = "Nest-Nr."
        getKennwerte = "NEST"
         
        Case Is = "Nest Nr."
        getKennwerte = "NEST"
                        
        Case Is = "Kugel" 'Kugeldruckhärte
        getKennwerte = "HKUGELDRUCK"
                        
        Case Is = "Shore" 'Shorehärte
        getKennwerte = "HSHORE"
                        
        Case Is = "Dichte"
        getKennwerte = "DICHTE"
                        
        Case Is = "F(4 s)"
        getKennwerte = "RUECKSTELLVERHALTEN_F4S"
                        
        Case Is = "smax"
        getKennwerte = "ZUGFESTIGKEIT_RINGE"
        
        Case Is = "Fmax"
        getKennwerte = "ZUGFESTIGKEIT_RINGE"
            
        Case Is = "eR"
        getKennwerte = "BRUCHDEHNUNG_RINGE"
        
        Case Is = "sR"
        getKennwerte = "BRUCHSPANNUNG_RINGE"
        
        Case Is = "dL bei Fmax"
        getKennwerte = "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE"
        
        Case Is = "s50"
        getKennwerte = "ZUGSPANNUNG_RINGE_50PROZENT"
                                                                                               
        Case Is = "sY"
        getKennwerte = "STRECKSPANNUNG"
                        
        Case Is = "s-Y"
        getKennwerte = "STRECKSPANNUNG"
                        
        Case Is = "eY"
        getKennwerte = "STRECKDEHNUNG"
                                                 
        Case Is = "e-Y"
        getKennwerte = "STRECKDEHNUNG"
                        
        Case Else
            
        getKennwerte = "nohit"
            
    End Select

End Function
' >>> Python: 02_software/src/ramex/auswertung.py: fehlende_messwerte()
Function MesswerteVorhanden(MSpec() As Variant, TSpec() As Variant, ByVal Xcou As Integer, ByVal Ycou As Integer, strHead() As String, myNSP As Integer, myPT As String, myTl As String) As String

MesswerteVorhanden = ""

   Select Case myPT
    
    Case Is = "Ringzug"
        
        If TSpec(3) <> "" Then
            If TSpec(3) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "smax", "Fmax", Xcou), Ycou, myNSP, TSpec(3)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "ZUGFESTIGKEIT RINGE" & vbNewLine
                End If
            End If
        End If
       
        If TSpec(7) <> "" Then
            If TSpec(7) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "eR", "", Xcou), Ycou, myNSP, TSpec(7)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "BRUCHDEHNUNG RINGE" & vbNewLine
                End If
            End If
        End If
        
        If TSpec(15) <> "" Then
            If TSpec(15) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "sR", "", Xcou), Ycou, myNSP, TSpec(15)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "BRUCHSPANNUNG_RINGE" & vbNewLine
                End If
            End If
        End If
        
        If TSpec(19) <> "" Then
            If TSpec(19) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "dL bei Fmax", "", Xcou), Ycou, myNSP, TSpec(19)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE" & vbNewLine
                End If
            End If
        End If
        
        If TSpec(23) <> "" Then
            If TSpec(23) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "s50", "", Xcou), Ycou, myNSP, TSpec(23)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "ZUGSPANNUNG_RINGE_50PROZENT" & vbNewLine
                End If
            End If
        End If
   
    Case Is = "Rückstellverhalten"
        
        If TSpec(11) <> "" Then
            If TSpec(11) <> "None" Then
                If MesswerteVorhandenLoop(getSpalte(strHead(), "F(4 s)", "", Xcou), Ycou, myNSP, TSpec(11)) <> True Then
                    MesswerteVorhanden = MesswerteVorhanden & "FORCE4S" & vbNewLine
                End If
            End If
        End If
        
    Case Else
        
         If MSpec(53) Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sB", "s-B", Xcou), Ycou, myNSP, "MN2") <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHSPANNUNG LÄNGS" & vbNewLine
            End If
        End If
    
        If MSpec(51) Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sBQ", "s-BQ", Xcou), Ycou, myNSP, "MN2") <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHSPANNUNG QUER" & vbNewLine
            End If
        End If

        If MSpec(54) Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "eB", "e-B", Xcou), Ycou, myNSP, "MN2") <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "DEHNUNG BEI ZUGFESTIGKEIT LÄNGES" & vbNewLine
            End If
        End If
        
        If MSpec(52) Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "eBQ", "e-BQ", Xcou), Ycou, myNSP, "MN2") <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "DEHNUNG BEI ZUGFESTIGKEIT QUER" & vbNewLine
            End If
        End If
        
        If MSpec(23) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sM", "s-M", Xcou), Ycou, myNSP, MSpec(23)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "ZUGFESTIGKEIT_LAENGS" & vbNewLine
            End If
        End If
        
        If MSpec(7) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sMQ", "s-MQ", Xcou), Ycou, myNSP, MSpec(7)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "ZUGFESTIGKEIT QUER" & vbNewLine
            End If
        End If
        
        If MSpec(27) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sM", "s-M", Xcou), Ycou, myNSP, MSpec(27)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHDEHNUNG_LAENGS" & vbNewLine
            End If
        End If
        
        If MSpec(11) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sMQ", "s-MQ", Xcou), Ycou, myNSP, MSpec(11)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHDEHNUNG QUER" & vbNewLine
            End If
        End If
        
        If MSpec(3) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "Dichte", "", Xcou), Ycou, myNSP, MSpec(3)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "DICHTE" & vbNewLine
            End If
        End If
        
        If MSpec(15) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "Kugel", "", Xcou), Ycou, myNSP, MSpec(15)) <> True Then
                 
                 'Z37 Kundenforderung Teilenummer
                 Dim C As Integer
                 Dim Kugelp As Boolean
                 Dim Z37TLArray() As String
                 
                 Kugelp = False
                 Z37TLArray = Split(Tabelle2.Cells(9, 3).Value, ";")
                 
                 For C = 0 To UBound(Z37TLArray)
                    If Z37TLArray(C) = myTl Then
                        Kugelp = True
                    Exit For
                    End If
                 
                 Next C
                 
                 If Kugelp = False Then
                    KugelKommentar = False
                    KugelAbfrage.OptionButton1.Caption = Globals.KugelKomemntar1
                    KugelAbfrage.Show
                 End If
                 
                 If KugelKommentar Then
                    Vorschau.TextBox1.Text = Vorschau.TextBox1.Text & vbNewLine & vbNewLine & " " & Globals.KugelKomemntar1
                 Else
                    MesswerteVorhanden = MesswerteVorhanden & "KUGELHÄRTE" & vbNewLine
                 End If
                 
            End If
        End If
        
        If MSpec(19) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "Shore", "", Xcou), Ycou, myNSP, MSpec(19)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "SHOREHÄRTE" & vbNewLine
            End If
        End If
        
        If MSpec(39) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "E-Modul", "Emod", Xcou), Ycou, myNSP, MSpec(39)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "E-MODUL" & vbNewLine
            End If
        End If
        
        If MSpec(31) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sY", "s-Y", Xcou), Ycou, myNSP, MSpec(31)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "STRECKSPANNUNG" & vbNewLine
            End If
        End If
        
        If MSpec(35) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "eY", "e-Y", Xcou), Ycou, myNSP, MSpec(35)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "STRECKDEHNUNG" & vbNewLine
            End If
        End If
        
        If MSpec(43) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "sB", "s-B", Xcou), Ycou, myNSP, MSpec(43)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHSPANNUNG MF" & vbNewLine
            End If
        End If
        
        If MSpec(47) <> "None" Then
            If MesswerteVorhandenLoop(getSpalte(strHead(), "eB", "e-B", Xcou), Ycou, myNSP, MSpec(47)) <> True Then
                MesswerteVorhanden = MesswerteVorhanden & "BRUCHDEHNUNG MF" & vbNewLine
            End If
        End If
     
    End Select

End Function
' >>> Python: 02_software/src/ramex/auswertung.py: fehlende_messwerte()
Function MesswerteVorhandenLoop(mySpalte As Integer, Ycou As Integer, myNSP As Integer, myMethode As Variant) As Boolean

Dim i As Integer
Dim j As Integer
Dim nestanfang As Integer
Dim nestende As Integer
Dim aktuellesnest As Integer

MesswerteVorhandenLoop = True
aktuellesnest = 1000
nestanfang = 3

If mySpalte = 0 Then
    'Spalte nicht Vorhanden
    MesswerteVorhandenLoop = False
    Exit Function
End If

Select Case myMethode
            
    Case Is = "M1"
        
        For i = 3 To Ycou
            If Tabelle1.Cells(i, mySpalte) = "" Then
                MesswerteVorhandenLoop = False
                Exit For
            End If
        Next i
  
    Case Is = "MN2"
    
        For i = 3 To Ycou
            If Tabelle1.Cells(i, mySpalte) = "" Then
                MesswerteVorhandenLoop = False
                Exit For
            End If
        Next i
            
    Case Is = "MN3"
    
       For i = 3 To Ycou
            If Tabelle1.Cells(i, mySpalte) = "" Then
                MesswerteVorhandenLoop = False
                Exit For
            End If
        Next i
    
    Case Is = "MN4"
    
        For i = 3 To Ycou
            If Tabelle1.Cells(i, mySpalte) = "" Then
                MesswerteVorhandenLoop = False
                Exit For
            End If
        Next i
        
    Case Is = "MN5"
    
          For j = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(j, myNSP).Value Then
                aktuellesnest = Tabelle1.Cells(j, myNSP).Value
                                    
                nestanfang = j
                nestende = j + 2
                
                '1 Werte pro Nest!
                If Tabelle1.Cells(nestanfang, mySpalte).Value = "" Then
                    MesswerteVorhandenLoop = False
                    Exit For
                End If
            End If
        Next j
            
    Case Is = "MN6"
    
        For j = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(j, myNSP).Value Then
                aktuellesnest = Tabelle1.Cells(j, myNSP).Value
                                    
                nestanfang = j
                nestende = j + 2
                                    
                '2 Werte pro Nest!
                If Tabelle1.Cells(nestanfang, mySpalte).Value = "" Or Tabelle1.Cells(nestanfang + 1, mySpalte).Value = "" Then
                    MesswerteVorhandenLoop = False
                    Exit For
                End If
                                
            End If
        Next j
        
    Case Is = "M7"
        For i = 3 To 5
            If Tabelle1.Cells(i, mySpalte) = "" Then
                MesswerteVorhandenLoop = False
                Exit For
            End If
        Next i
    Case Is = "None"

End Select

End Function

' >>> Python: 02_software/src/ramex/kennwerte.py (Tabellen je Prüfmethode)
Public Function getTablenameParameter(Dateiname As String) As String
    Dim arg As String
    Dim myTabelename As String
    
    On Error GoTo Versuch2
    myTabelename = "Parameter Serie"
    arg = "'" & ExcelExportPath & "[" & Dateiname & "]" & myTabelename & "'!" & Cells(1, 1).Address(ReferenceStyle:=xlR1C1)
    getTablenameParameter = ExecuteExcel4Macro(arg)
    getTablenameParameter = myTabelename
    
    On Error GoTo 0
    Exit Function
Versuch2:

    On Error GoTo Versuch3
    myTabelename = "Parameter Serie "
    arg = "'" & ExcelExportPath & "[" & Dateiname & "]" & myTabelename & "'!" & Cells(1, 1).Address(ReferenceStyle:=xlR1C1)
    getTablenameParameter = ExecuteExcel4Macro(arg)
    getTablenameParameter = myTabelename
    
    On Error GoTo 0
    Exit Function
Versuch3:

     On Error GoTo Versuch4
    myTabelename = "Parameter_serie"
    arg = "'" & ExcelExportPath & "[" & Dateiname & "]" & myTabelename & "'!" & Cells(1, 1).Address(ReferenceStyle:=xlR1C1)
    getTablenameParameter = ExecuteExcel4Macro(arg)
    getTablenameParameter = myTabelename
    
    On Error GoTo 0
    Exit Function
Versuch4:
    
End Function
