' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Datenexport
' Zweck       : Hauptablauf eines Transfers.
' Ersetzt durch: 02_software/src/ramex/transfer.py: TransferService.verarbeite()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/transfer.py: TransferService.verarbeite()
Sub DB_Datenexport(Prüfmethode As String)

Dim strTablename
Dim strTablename2
Dim strText(7) As String
Dim temp As String
Dim temp2 As String
Dim i As Integer
Dim strHead(30) As String
Dim Xcou As Integer
Dim Ycou As Integer
Dim myProbenid As String
Dim Nestspalte As Integer
Dim myStatus As String

strTablename = Tools.getTablenameParameter(Dateiname)

If Prüfmethode = "Ringzug" Or Prüfmethode = "Rückstellverhalten" Then
    
    'Vorhandene ProbenId verwenden
    myProbenid = Vorschau.TB_ProbenId.Text

Else
    'Neue ProbenId auslesen
    myProbenid = Database_tools.nextFreePID
End If


'Parameter einlesen
For i = 1 To 13

    
    temp = ExecuteExcel4Macro("'" & StrPath & "[" & Dateiname & "]" & strTablename & "'!" & Cells(i, 1).Address(ReferenceStyle:=xlR1C1))
    temp2 = Trim(ExecuteExcel4Macro("'" & StrPath & "[" & Dateiname & "]" & strTablename & "'!" & Cells(i, 3).Address(ReferenceStyle:=xlR1C1)))
   
   
    Select Case temp
    
        Case Is = "Charge"
        strText(3) = temp2
        
        Case Is = "Auftrags-Nr."
        strText(2) = temp2
        
        Case Is = "Prüfkörper"
        strText(6) = temp2
                
        Case Is = "Werkstoff"
        strText(4) = temp2
              
        Case Is = "Prüfer"
        strText(5) = temp2
               
        Case Is = "Teile-Nr."
        strText(1) = temp2
        
        Case Is = "Teilenummer"
        strText(1) = temp2
        
        Case Is = "Verfahren"
        strText(7) = temp2
        
    End Select
    
Next i

Xcou = 1
Ycou = 2

'Head & Xcount
For i = 2 To 30
    strHead(i) = Tabelle1.Cells(1, i).Value
    If strHead(i) = "" Then Exit For 'LeerX = Fertig
    Xcou = Xcou + 1
Next i
         
'Head & Ycount
For i = 3 To 55
    If Tabelle1.Cells(i, 1).Value = "" Then Exit For 'LeerY = Fertig
    Ycou = Ycou + 1
Next i
                

'Prüfen ob die Materialspezifikationen vorhanden sind
If Database_tools.Material_vorhanden(strText(4), strText(7)) = False Then
             
    If MsgBox("Für das Material " & strText(4) & " und das Verfahren " & strText(7) & " ist keine Spezifikation hinterlegt. " & _
        "Wollen Sie die Entwicklung über den Fehlenden Eintrag informieren?", vbYesNo, "Abbruch") = vbYes Then
        Call email_Entwicklung(strText(4), strText(7))
    End If
            
    Unload Vorschau
    Exit Sub
            
End If


'Spezifikation aus der Datenbank lesen
Dim MSpec() As Variant
MSpec = Database_tools.getMaterialSpec(strText(4), strText(7))
       
Dim TSpec() As Variant
TSpec = Database_tools.getTeilenummerSpec(strText(1))

Nestspalte = Tools.getNestspalte(Xcou, strHead())
       
'Prüft ob alle geforderten Messwerte vorhanden sind
Dim myText As String
myText = Tools.MesswerteVorhanden(MSpec(), TSpec(), Xcou, Ycou, strHead(), Nestspalte, Prüfmethode, strText(1))

If myText <> "" Then
    'Erwartete Messwerte nicht vorhanden -Abbruch der
    MsgBox "Für das Material " & strText(4) & " und Verfahren " & strText(7) & " fehlen die folgenden Messwerte:" & vbNewLine & myText, vbInformation, "Abbruch"
    Unload Vorschau
    Exit Sub
End If
            
'Toleranzprüfung nach Verfahren und Material / Datenübertragung / Status
Dim mySpec As String
mySpec = Spezification.SpezifikationsCheck(strText(7), strText(4), Nestspalte, Xcou, Ycou, strHead(), myProbenid, strText(2), Prüfmethode, strText(1), MSpec(), TSpec(), strText(6), strText())

'Toleranz zur Probenid in die Datenbank speichern
Call Database_tools.DB_ToleranzLog(myProbenid, Prüfmethode, MSpec(), TSpec())

Select Case mySpec

Case Is = "io"
    MsgBox "Datenübertragung erfolgreich / Material ist freigegeben", vbInformation, "Info"
    Unload Vorschau
    Unload Hauptmenu
Case Is = "Übertragung io"
    MsgBox "Datenübertragung erfolgreich", vbInformation, "Info"
    Unload Vorschau
    Unload Hauptmenu
Case Else
    MsgBox mySpec, vbExclamation, "Info"
    Unload Vorschau
    Unload Hauptmenu
End Select

End Sub
