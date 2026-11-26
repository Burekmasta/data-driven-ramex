' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : DieseArbeitsmappe
' Zweck       : Beim Öffnen: Ansicht für Bediener sperren, Startdialog.
' Ersetzt durch: Webseite /messung/<Anlage>
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Sub Workbook_Open()

If Tools.checkRegionsSettings Then
    'Regionseinstellung entsprechen den Vorgaben
Else
    MsgBox "Dieser Account/PC hat nicht die entsprechenden Regionseinstellungen." & vbNewLine & vbNewLine & "Excel wird beendet!", vbExclamation
    
    If Application.UserName <> "<Name>" Then
        ThisWorkbook.Close True
    End If
End If

DeleteTrigger = True
  
If ActiveWorkbook.ReadOnly = True Then
    MsgBox "Die Datei ist schreibgeschützt, warscheinlich ist die Excel an einem anderen Rechner bereits geöffnet"
    Call Tools.Messung_ende
End If
    
'Maschinennummer Automatisch übernehmen und Dateiendung entfernen
If Tabelle6.Cells(12, 2).Value = 1 Then
    Dim dName As String
    dName = Replace(Application.ActiveWorkbook.Name, ".xlsm", "")
    dName = Replace(dName, ".xls", "")
    Tabelle6.Cells(5, 2).Value = dName
    Tabelle1.Cells(2, 13).Value = dName
End If
    
'Bezeichnungen überschreiben
With Tabelle1
    .Cells(1, 1).Value = ""
    .Cells(2, 1).Value = ""
    .Cells(3, 1).Value = ""
    .Cells(2, 2).Value = "TeileNr.:"
    .Cells(2, 5).Value = "AuftragsNr.:"
    .Cells(2, 8).Value = "ChargenNr.:"
    .Cells(2, 12).Value = "MaschinenNr.:"
End With
    
'Cursor bei der Höhe setzen
For i = 2 To 15
    Select Case Tabelle1.Cells(4, i).Value
        Case Is = "Höhe"
        Tabelle1.Cells(7, i).Select
        Case Is = "Gesamthöhe"
        Tabelle1.Cells(7, i).Select
    End Select
Next i
      
    
Dim myOrdner As String
Dim Maschine As String
  
'Sonderlösung Info für Einsteller bei Auftragswechsel der Zwischenprüfungstabelle /0-Aus/1-AMD/2-CNC/3-RWDR
If Tabelle6.Cells(2, 2).Value = 1 Or Tabelle6.Cells(2, 2).Value = 2 Or Tabelle6.Cells(2, 2).Value = 3 Or UCase(Trim(Tabelle6.Cells(4, 2).Value)) = "UPDATE" Then
    
    Dim Auftrag1 As String
   
        
    If UCase(Trim(Tabelle6.Cells(4, 2).Value)) <> "UPDATE" Then
        
        Dim Ausgabe As String
        
        Dim NewATC() As String ' Auftrag, Teilenummer, Charge
        
        Auftrag1 = Tabelle6.Cells(4, 2).Value
        
        If Left(dName, 1) = 0 Then
            Maschine = Right(dName, Len(dName) - 1)
        Else
            Maschine = dName
        End If
                     
        'Database Connection AMD ESP:CNC-Automotive - ESP
        NewATC() = DbNewAuftrag(dName, Maschine)
                            
        If Auftrag1 <> NewATC(0) Then
                MsgBox "Achtung! Die Auftragsnummer der Erststückprüfung und Zwischenprüfung stimmen nicht überein", vbInformation
                 If Tabelle6.Cells(2, 2).Value = 3 Then
                    If MsgBox("Wollen Sie die Daten mit der ESP-Tabelle synchronisieren?", vbYesNo) = vbYes Then
                        Call Auftrag.Auftrag_laden(NewATC(0), NewATC(1), NewATC(2))
                    Else
                    
                    End If
                 End If
        End If
        
    End If
End If
       
       
'Update Daten automatisch ziehen
If UCase(Trim(Tabelle6.Cells(4, 2).Value)) = "UPDATE" Then
              
    'Ordner auslesen
    Dim pos1 As Integer
    
    myOrdner = ThisWorkbook.Path
    pos1 = InStrRev(myOrdner, "\")
    myOrdner = Mid(myOrdner, pos1 + 1)

    Maschine = dName
              
    Call DbTableUpdate(Maschine, myOrdner)
          
    'Nur bei Update
    MsgBox "Bitte prüfen Sie nachfolgend die Auftrags-,Charge- und Teilenummer.", vbInformation, "Update"
    
    Maschine = Replace(Application.ActiveWorkbook.Name, ".xlsm", "")
    Maschine = Replace(Maschine, ".xls", "")
              
    Befehl = "SELECT Data.Auftrag,Data.Teilenummer,Data.Charge" _
    & ",Data.Maschine,data.Abteilung FROM Data WHERE" _
    & "(data.Maschine = '" & Maschine & "' AND (data.Abteilung = '" & myOrdner & "'))"
    
    con.Open DBConLeistung
    
    Set result = con.Execute(Befehl)
    
    'Auftragsdaten und Settings laden
    Do While Not result.EOF
        Auftrag.TB_Auftrag.text = result(0)
        Auftrag.TB_TL.text = result(1)
        Auftrag.TB_Charge.text = result(2)
        result.MoveNext
    Loop
    
    result.Close
    con.Close
    Set con = Nothing
                    
    Call DB_Schnittstelle.DB_Teilenummer_laden
                    
    Auftrag.Show
                   
End If
       
End Sub
