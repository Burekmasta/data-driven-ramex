' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Starter
' Zweck       : Prüfung der Eingaben und Datentransfer.
' Ersetzt durch: 02_software/src/ramex/messplatz.py: MessService.bewerten() / uebertragen()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

#If VBA7 Then
'  Code is running in the new VBA7 editor
     #If Win64 Then
     '  Code is running in 64-bit version of Microsoft Office
        Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
           
     #Else
     '  Code is running in 32-bit version of Microsoft Office
        Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
       
     #End If
#Else
' Code is running in VBA version 6 or earlier
#End If


Option Explicit
Public Rueck As Integer
Public SAPReturn(30, 1 To 4) As String '(1)CP (2)CPK (3)Pfad (4) Merkmal
Public IOMerkmal As String
Public Angabe(30)
Public SAP_Open As Boolean
Public W_Anzahl As Integer 'Anzal wiederholungen
Public Wh As Integer 'Wiederholung
Public Abbruch As Boolean
Public Messwerte(30, 100) As String
Public Anzahl_Wert(30) As Integer
Public Merkmalsnummer_A(30) As String
Public Q_Merkmal(30) As Boolean
Public Remark_ESP As String 'Kommentar -> Grund der Erststückprüfung
Public Remark_Zeit As String 'Kommentar -> Grund der Zeitüberschreitung
Public Stichp(30) As String
Public time2 As Date 'V6.06 ESP RWDR
Public DeleteTrigger As Boolean
Public aktiveSpalte As Integer

' >>> Python: 02_software/src/ramex/messplatz.py: MessService.bewerten(),
'             02_software/src/ramex/messwerterfassung.py: Vorpruefung.pruefe()
Sub start()

Dim i As Integer
Dim X As Integer
Dim Nio As Boolean
Dim NIO_Str As String
Dim wert1 As Double
Dim wert2 As Double
Dim leerfail As Boolean
Dim numfail As Boolean
Dim myAngabe As String
Dim P_Freigabe As Integer '0=Freigabe_NIO_Erlaubt 1=Keine_Freigabe_NIO_Erlaub 2_NIO_Gesperrt
Dim Teilenummer As String
Dim NIO_ZA As Boolean
Teilenummer = Tabelle6.Cells(6, 2).Value

leerfail = False
numfail = False
IOMerkmal = ""
NIO_ZA = False

Remark_ESP = ""
Remark_Zeit = ""

'Abbruch reseten
Abbruch = False


'''Marcel Rothmund 2016''' ''' Version 4.0 '''

'''Auftrags nummer Check'''
If Tabelle6.Cells(4, 2).Value = "Completed" Or Tabelle6.Cells(4, 2).Value = "" Then
MsgBox "Ein neuer Auftrag muss gestartet werden." & vbNewLine & "-> Auftrag beenden."
Exit Sub
End If

'''Prüfen ob mindestens ein Wert vorhanden
Dim treffer As Boolean
treffer = False
For i = 2 To 31
If IsEmpty(Tabelle1.Cells(7, i).Value) = False Then treffer = True
Next i

'''Prüfer welches Trennzeichen hinterlegt ist
Dim Punkt As Boolean
If Application.International(xlDecimalSeparator) = "." Then
Punkt = True ''  UserForm.Controls("TextBox" & 1).Value = Replace(UserForm.Controls("TextBox" & 1).Value, ",", ".")
Else
Punkt = False
End If

If treffer = False Then
MsgBox "Keine Werte vorhanden"
Exit Sub
End If


''' Prüfen ob die Anzahl Messwerte in Saplte[B](Mekmal1 V5.50) überschritten ist (AMD KALIX Filter)
If Tabelle1.Cells(Tabelle6.Cells(6, 10).Value + 7, 2) <> 0 Then
Call AMD_berechnung
Exit Sub
End If

'Messwert negativ zu positiv / Spalte z.B. "3" oder  "1;3;4" (V7.34)
If Tabelle6.Cells(13, 5).Value <> "" Then
    
    Dim mySpaltenArray() As String
    Dim j As Integer
    mySpaltenArray = Split(Tabelle6.Cells(13, 5).Value, ";")
    
    For X = 0 To UBound(mySpaltenArray)
        If IsNumeric(mySpaltenArray(X)) Then
            For j = 7 To 15
                If Left(Tabelle1.Cells(j, CInt(mySpaltenArray(X))).Value, 1) = "-" Then
                    Tabelle1.Cells(j, CInt(mySpaltenArray(X))).Value = Abs(Tabelle1.Cells(j, CInt(mySpaltenArray(X))).Value)
                End If
            Next j
        End If
    Next X
    
End If

'''Toleranz Check'''

Nio = False

For X = 1 To 100 'V5.32 HAP Neue sortierung
    For i = 0 To 29
        If Tabelle6.Cells(3, 10 + i * 5).Value <> 0 Then 'Merkmal Aktiv
            If Tabelle6.Cells(12, 10 + i * 5).Value = 1 Then 'Toleranzprüfung Aktiv
                If X <= Tabelle6.Cells(6, 10 + i * 5).Value Then
                    If IsNumeric(Tabelle1.Cells(6 + X, 2 + i).Value) = False Then 'Prüfen on Zahl
                        
                        numfail = True
                        
                        If Tabelle1.Cells(6 + X, 2 + i).Value = "X" Then 'Ausnahme RAM-EX mit 'X'
                            numfail = False
                        End If
                                   
                    Else
                        If IsEmpty(Tabelle1.Cells(6 + X, 2 + i).Value) = True Then
                            If Tabelle6.Cells(10, 2).Value = 1 Then
                                leerfail = True
                            End If
                        Else
                            If Punkt = True Then
                                wert1 = Replace(Tabelle1.Cells(6 + X, 2 + i).Value, ",", ".") 'Messwert
                                wert2 = Replace(Tabelle6.Cells(4, 10 + i * 5).Value, ",", ".") 'USG
                            Else
                                wert1 = Tabelle1.Cells(6 + X, 2 + i).Value 'Messwert
                                wert2 = Tabelle6.Cells(4, 10 + i * 5).Value 'USG
                            End If
                            
                            myAngabe = Tabelle6.Cells(18, 10 + i * 5).Value
                            
                            'Zu Klein
                            If wert1 < wert2 Then
                                NIO_Str = NIO_Str & myAngabe & " | Teil " & X & "| Ist: " & wert1 & " | Soll: " & Tabelle6.Cells(19, 10 + i * 5).Value & " " & Tabelle6.Cells(20, 10 + i * 5).Value & vbNewLine
                                Nio = True
                            End If
                            
                            'Zu Groß
                            If Punkt = True Then
                                wert2 = Replace(Tabelle6.Cells(5, 10 + i * 5).Value, ",", ".") 'OSG
                            Else
                                wert2 = Tabelle6.Cells(5, 10 + i * 5).Value 'OSG
                            End If
                        
                            If wert1 > wert2 Then
                                NIO_Str = NIO_Str & myAngabe & " | Teil " & X & "| Ist: " & wert1 & " | Soll: " & Tabelle6.Cells(19, 10 + i * 5).Value & " " & Tabelle6.Cells(20, 10 + i * 5).Value & vbNewLine
                                Nio = True
                            End If
                            
                        End If
                    End If
                End If
            End If
        End If
    Next i
Next X

NIO_ZA = Nio

If leerfail = True Then
    MsgBox "Übertragung nicht möglich, die Messung ist nicht Vollständig", vbExclamation
    Exit Sub
End If
    
If numfail = True Then
    MsgBox "Übertragung nicht möglich, die Messung enthält nicht numerische Werte", vbExclamation
    Exit Sub
End If

Dim myRaster() As String

If Tabelle6.Cells(12, 5).Value <> "0" Then
    'Raster zur visualisierung von n.i.O. Teilen
   
    myRaster = Split(Tabelle6.Cells(12, 5).Value, ";")
    Call Tools.raster_laden(myRaster(0), myRaster(1))
End If

If Tabelle6.Cells(10, 5).Value = "1" Then
    '100% Prüfung(Schlechte Ergbisse werden auch übertragen)
    Call Datentransfer(Nio)
    Exit Sub
End If

    P_Freigabe = DB_Prozessfreigabe_TimeESP 'V6.6 Die Zeit wird aus der Datenbank gezogen und nicht mehr aus der Excel
    
    If P_Freigabe = 1 Then
        If Nio = False Then 'I.O. Messung zur Freigabe
            Freigabe.Show
        Else
            MsgBox "Der Prozess ist gesperrt, die Freigabe kann nur durch eine Messung ohne N.I.O. Werte wieder freigegeben werden.", vbInformation
            Exit Sub
        End If
    End If
    
    If Nio = True Then
        With Fehlermeldung
            .CB_1.Enabled = True
            .Label1.Caption = "! Prozess ist gesperrt / Maschine anhalten !" & vbNewLine & "" _
             & "Messwerte außerhalb der Toleranz! Bauteile seit der letzten Prüfung sperren " _
             & "und Q-Ingenieur/Vorgesetzten informieren. Wenn erforderlich, Fehlermeldungsschein " _
             & "ausfüllen und gekennzeichnete Bauteile an Q-Zirkeltisch.           "
             
            .Label2.BackColor = RGB(255, 0, 0)
            .Image1.BackColor = RGB(255, 0, 0)
            .TextBox1.text = NIO_Str
            .Show
        End With
    End If
    
    'Auswahl NIO Werte
    If Abbruch Then Exit Sub
    
    If Nio = False Then
    'Eingriffsgrenzen prüfen
    Nio = False
    
    For X = 1 To 100 'V5.32 HAP Neue sortierung
        For i = 0 To 29
            If Tabelle6.Cells(3, 10 + i * 5).Value <> 0 Then 'Merkmal Aktiv
                If Tabelle6.Cells(7, 10 + i * 5).Value <> 0 And Tabelle6.Cells(8, 10 + i * 5).Value <> 0 Then 'Eingriffsgrenzen aktiv
                    If X <= Tabelle6.Cells(6, 10 + i * 5).Value Then
                        If IsNumeric(Tabelle1.Cells(6 + X, 2 + i).Value) = False Then
                           numfail = True
                            
                            If Tabelle1.Cells(7 + X, 2 + i).Value = "X" Then 'Ausnahme RAM-EX mit 'X'
                                numfail = False
                            End If
                        Else
                            If IsEmpty(Tabelle1.Cells(6 + X, 2 + i).Value) = True Then
                                If Tabelle6.Cells(10, 2).Value = 1 Then
                                    leerfail = True
                                End If
                            Else
                                If Punkt = True Then
                                    wert1 = Replace(Tabelle1.Cells(6 + X, 2 + i).Value, ",", ".") 'Messwert
                                    wert2 = Replace(Tabelle6.Cells(7, 10 + i * 5).Value, ",", ".") 'UEG
                                Else
                                    wert1 = Tabelle1.Cells(6 + X, 2 + i).Value 'Messwert
                                    wert2 = Tabelle6.Cells(7, 10 + i * 5).Value 'UEG
                                End If
                                
                                myAngabe = Tabelle6.Cells(18, 10 + i * 5).Value
                                
                                'Zu Klein
                                If wert1 < wert2 Then
                                    NIO_Str = NIO_Str & myAngabe & " | Teil " & X & "| Ist: " & wert1 & " | EG: " & Tabelle6.Cells(7, 10 + i * 5).Value & " bis " & Tabelle6.Cells(8, 10 + i * 5).Value & vbNewLine
                                    Nio = True
                                End If
                                
                                'Zu Groß
                                If Punkt = True Then
                                    wert2 = Replace(Tabelle6.Cells(8, 10 + i * 5).Value, ",", ".") 'OEG
                                Else
                                    wert2 = Tabelle6.Cells(8, 10 + i * 5).Value 'OEG
                                End If
                            
                                If wert1 > wert2 Then
                                    NIO_Str = NIO_Str & myAngabe & " | Teil " & X & "| Ist: " & wert1 & " | EG: " & Tabelle6.Cells(7, 10 + i * 5).Value & " bis " & Tabelle6.Cells(8, 10 + i * 5).Value & vbNewLine
                                    Nio = True
                                End If
                                
                            End If
                        End If
                    End If
                End If
            End If
        Next i
    Next X
    

        If leerfail = True Then
            MsgBox "Übertragung nicht möglich, die Messung ist nicht Vollständig", vbExclamation
            Exit Sub
        End If
    
        If numfail = True Then
            MsgBox "Übertragung nicht möglich, die Messung enthält nicht numerische Werte", vbExclamation
            Exit Sub
        End If
      
    
        If Nio = True Then
            'RAM-Ex prüfen Sondertext und E-Mail
            If DB_Schnittstelle.DbGetArbeitsgangRAM(Teilenummer) Then
                
                'Warntext EG verletzt RAM-Ex
                Fehlermeldung.Label1.Caption = "Die Eingriffsgrenzen wurden verletzt (RAM)." & vbNewLine & "" _
                & "Die Daten werden übertragen, " & vbNewLine & "QS und die Prozessingenieure werden per E-Mail informiert."
                
                Fehlermeldung.Label2.BackColor = RGB(255, 255, 0)
                Fehlermeldung.Image1.BackColor = RGB(255, 255, 0)
                Fehlermeldung.TextBox1.text = NIO_Str
                Fehlermeldung.Show
            
            Else
            
                'Warntext EG verletzt
                Fehlermeldung.Label1.Caption = "Die Eingriffsgrenzen wurden verletzt." & vbNewLine & "" _
                & "Die Daten werden übertragen, " & vbNewLine & "anschliessend ist eine Korrektur und Wiederholmessung durchzufühern."
                
                Fehlermeldung.Label2.BackColor = RGB(255, 255, 0)
                Fehlermeldung.Image1.BackColor = RGB(255, 255, 0)
                Fehlermeldung.TextBox1.text = NIO_Str
                Fehlermeldung.Show
                                
            End If
            
        End If
    End If

'Auswahl NIO Werte
If Abbruch Then Exit Sub

'''Zeitprüfung
Dim time1 As Date

Dim Zeit_min As Integer
Dim Toleranz_min As Integer
Dim Diff As String
'Dim z14 As Integer
time1 = Now

''Komplette Messung
'If Tabelle6.Cells(10, 2).Value = 1 Then
'    z14 = 0
'Else
'    z14 = 29
'End If

'Prüfen ob SAP geöffnet
SAP_Open = True
Call SAP_Anwendung_Erstes_Fenster_löschen(True)
If SAP_Open = False Then Exit Sub

'Erststückprüfung Kommentare
If Tabelle6.Cells(2, 5).Value = 1 Then

    'Button Kommentare ESP
    With Auswahl_Bemerkung
        .BT_1.Caption = Tabelle6.Cells(2, 8).Value
        .BT_2.Caption = Tabelle6.Cells(3, 8).Value
        .BT_3.Caption = Tabelle6.Cells(4, 8).Value
        .BT_4.Caption = Tabelle6.Cells(5, 8).Value
        .BT_5.Caption = Tabelle6.Cells(6, 8).Value
    End With
    
    With Tabelle6
        If .Cells(2, 8).Value = "" Then Auswahl_Bemerkung.BT_1.Visible = False
        If .Cells(3, 8).Value = "" Then Auswahl_Bemerkung.BT_2.Visible = False
        If .Cells(4, 8).Value = "" Then Auswahl_Bemerkung.BT_3.Visible = False
        If .Cells(5, 8).Value = "" Then Auswahl_Bemerkung.BT_4.Visible = False
        If .Cells(6, 8).Value = "" Then Auswahl_Bemerkung.BT_5.Visible = False
    End With
    
    Auswahl_Bemerkung.LA_1.Caption = "Bitte dokumentieren Sie den Grund der durchzuführenden Erststückprüfung"
    Auswahl_Bemerkung.Show
    
    'Durch das OK wird die Charge nicht mehrmals im Sap Dokumentiert
    Tabelle6.Cells(21, 5).Value = "OK"
End If

'Zeitintervallüberwachung
If Tabelle6.Cells(10, 10).Value <> 0 Then 'Bei Merkmal_1 ist ein Prüfinterval hinterlegt
     
     'Button Kommentare Zeit
    With Auswahl_Bemerkung
        .BT_1.Caption = Tabelle6.Cells(2, 7).Value
        .BT_2.Caption = Tabelle6.Cells(3, 7).Value
        .BT_3.Caption = Tabelle6.Cells(4, 7).Value
        .BT_4.Caption = Tabelle6.Cells(5, 7).Value
        .BT_5.Caption = Tabelle6.Cells(6, 7).Value
    End With
    
        If Tabelle6.Cells(3, 10).Value <> 0 Then 'Merkmal Aktiv
            If time2 <> "01.01.1999" Then  'Keine Zeit Vorhanden V6.06 Neu
                'time2 = Tabelle6.Cells(Rows.count, 14 + Remark_spalte * 5).End(xlUp).Value
                Zeit_min = Tabelle6.Cells(10, 10).Value
                Toleranz_min = Tabelle6.Cells(11, 10).Value
                Diff = DateDiff("n", CDate(time1), CDate(time2))
                If Zeit_min <> 0 Then 'Keine Überwachung eingestellt
                    If CLng(Diff * -1) > CLng(Zeit_min) + CLng(Toleranz_min) Then
                    Auswahl_Bemerkung.LA_1.Caption = "Messinterval nicht eingehalten" & vbCrLf & "SOLL: " & Zeit_min & " +" & Toleranz_min & "minuten" & vbCrLf & "IST: " & Diff * -1 & " minuten" & vbCrLf & "Bitte Bemerkung eintragen."
                    Auswahl_Bemerkung.Show
                    End If
                End If
            End If
        End If
End If


'Auswahl Bemerkung
If Abbruch Then Exit Sub

Call Datentransfer(NIO_ZA)

End Sub

' >>> Python: 02_software/src/ramex/messplatz.py: MessService.uebertragen()
Sub Datentransfer(ByVal Nio As Boolean)

Dim i As Integer
Dim X As Integer
Dim bestatSAP As String
Dim bestatMSSQL As String
Dim Teilenummer As String
Dim Auftragsnummer As String
Dim Chargennummer(100) As String
Dim Vorgang As String
Dim Anzahl_R As Integer
Dim Anzeige As Integer
Dim komma As Integer
Dim letzteüber As Integer
Dim AnzeigeSap As Boolean
Dim Rechner_name As String
Dim Punkt As Boolean

Dim Anzeigetext As String

Rechner_name = Environ("COMPUTERNAME")
AnzeigeSap = False
Vorgang = Tabelle6.Cells(9, 2).Value
Teilenummer = Tabelle6.Cells(6, 2).Value
Auftragsnummer = Tabelle6.Cells(4, 2).Value
komma = Tabelle6.Cells(15, 2).Value
W_Anzahl = 0


'Anzahl übertragunen zählen und letzte übertragung
For i = 1 To 30
    If Tabelle6.Cells(3, 5 + i * 5) = "2" Or Tabelle6.Cells(3, 5 + i * 5) = "1" Then
        W_Anzahl = W_Anzahl + 1
        letzteüber = i
    End If
Next i

'''Prüfer welches Trennzeichen hinterlegt ist
If Application.International(xlDecimalSeparator) = "." Then
    Punkt = True ''  UserForm.Controls("TextBox" & 1).Value = Replace(UserForm.Controls("TextBox" & 1).Value, ",", ".")
Else
    Punkt = False
End If

''Hier geht die Übertragung los'''
Wh = 0
For i = 1 To 30

    Anzahl_Wert(i) = Tabelle6.Cells(6, 5 + i * 5).Value 'Anzahl Werte pro Merkmal
    
    If Tabelle6.Cells(3, 5 + i * 5) = 2 Then
        
        ' Meskmalsnummer ins Array speichern
        Merkmalsnummer_A(i) = Tabelle6.Cells(14, 5 + i * 5).Value
         
         'Auswahl Quantitatives oder Qualitatives Merkmal (Muss das wort prüfung enthalten)
         If InStr(LCase(Tabelle1.Cells(4, i + 1).Value), "prüfung") > 0 Then
            Q_Merkmal(i) = True
         Else
            Q_Merkmal(i) = False
         End If
               
        Anzeige = Tabelle6.Cells(9, 5 + i * 5).Value
        
        'ExcelSperre*
        If Anzeige = 2 Then Anzeige = 0
        
        
        For X = 1 To Anzahl_Wert(i)
            
            If Tabelle1.Cells(6 + X, 1 + i).Value = "X" Then
                
                'RAM-EX
                 Messwerte(i, X) = "X"
                    
            Else
                'Wenn Wert leer dann
                If Tabelle1.Cells(6 + X, 1 + i).Value = "" Then
                    Messwerte(i, X) = ""
               
                Else
            
                   If Punkt = True Then
                       Messwerte(i, X) = Math.Round(Replace(Tabelle1.Cells(6 + X, 1 + i).Value, ",", "."), 4)
                   Else
                       Messwerte(i, X) = Math.Round(CDbl(Tabelle1.Cells(6 + X, 1 + i).Value), 4)
                   End If
                   
                End If
            End If
            
            'Avg_Array(X - 1) = CDbl(Tabelle1.Cells(6 + X, 1 + i).Value)
        Next X
         
'        ' Anezeige Grafik
'        If Tabelle6.Cells(9, 5 + i * 5) = 1 Then
'            Wh = Wh + 1
'            Angabe(Wh) = Tabelle6.Cells(18, 5 + i * 5).Value
'        End If
                           
    End If
Next i


' DATENÜBERTRAGUNG Start ************************************************************************************************************************************************************

    bestatMSSQL = ""
    bestatMSSQL = Mess_Daten_SQL(Auftragsnummer, Vorgang)

      
    If bestatMSSQL <> "True" Then
        ' MSSQL-Server hat ein Fehler zurückgegeben, die Messwerter konnten nicht gesichert werden
    
        MsgBox "Datenübertragung nicht erfolgreich.", vbExclamation, "Datenübertragung MSSQL Fehler"
    Else
          
        ' Prüfen ob SPC Anzeige aktiv
        Dim mySPC As Boolean
        mySPC = False
        
        MsgBox "Datenübertragung erfolgreich.", vbInformation, "Datenübertragung MSSQL"
        
        For i = 0 To 29
            If Tabelle6.Cells(9, 10 + i * 5).Value = 1 Then
                
                mySPC = True
                
               
                Exit For
                
            End If
        Next i
               
        If mySPC Then
            ' SPC Grafik anzeien
            ' Erste Regelkarte anzeigen
            CPK_Auswertung.start2
            
            Tabelle1.Activate
           
        End If
            
    End If


'Auftragsdaten senden
If Tabelle6.Cells(18, 2).Value = 1 Then
    Call DB_update_LK
End If

'Timestamp senden
If Tabelle6.Cells(8, 5).Value <> 0 Then

    Dim DoTimeStamp As Boolean
    DoTimeStamp = True
    
    'Only Ram Biegeprüfung
    For i = 3 To 6
        
        
        'Prüfen oben die Biegeprüfung vorhanden ist
        If Tabelle1.Cells(4, i).Value = "Biegeprüfung" Then
        
            Dim j As Integer
            Dim k As Integer
            
            DoTimeStamp = False
            
            'Only Ram Biegeprüfung
            For j = 2 To 6
            
                Dim myCounter As Integer
                myCounter = 0
                 'Prüfen oben Außen vorhanden ist
                 
                If InStr(1, Tabelle1.Cells(4, j).Value, "Außen", vbTextCompare) > 0 Then
                    For k = 7 To 20
                    
                        'Sobald ein Messwert gefunden wird , wird der Zeitstempel gesetzt
                        If Tabelle1.Cells(k, j) <> "" Then
                            DoTimeStamp = True
                            Exit For
                        End If
                    
                    Next k
                Else
                
               
                End If
            
            Next j
            
        End If
    
    Next i
    
    If DoTimeStamp Then
        Call DB_timestamp
    End If
  
End If


'Zähler Übertragung +1
Tabelle6.Cells(16, 2).Value = Tabelle6.Cells(16, 2).Value + 1

'Tabelle1 Aktivieren
Tabelle1.Activate

'Werte Löschen
Call Tools.werte_löschen

'Speichern
Application.DisplayAlerts = False
Dim dateipfad As String
dateipfad = Application.ActiveWorkbook.Path + "\" + Application.ActiveWorkbook.Name
ActiveWorkbook.SaveAs Filename:=dateipfad

End Sub
