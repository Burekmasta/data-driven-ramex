' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : DB_Schnittstelle
' Zweck       : Alle Zugriffe auf EKTB_Messwerte, EKTB_Leistungskennwerte, EKTB_SPC_Teilenummer.
' Ersetzt durch: 02_software/src/ramex/messwerterfassung.py: SpcRepo, MesswerteRepo, LkMessRepo
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 9 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Public Const DVersion As String = "9.02"
Public Const Servername As String = "<entfernt>"
Public Const DBMesswerte As String = "EKTB_Messwerte"
Public Const DBLeistung As String = "EKTB_Leistungskennwerte"
Public Const DBDichtkegel As String = "EKTB_Dichtkegel_Stabnummern"
Public Const DBTeilenummer As String = "EKTB_SPC_Teilenummer"
Public Const ServerTimeout As String = "4"
Public Const DBConMesswerte As String = "PROVIDER=SQLOLEDB; Data Source=" & Servername & ";Initial Catalog=" & DBMesswerte & ";Trusted_Connection=no;Timeout=" & ServerTimeout & ";user id=<entfernt>;Password=<entfernt>"
Public Const DBConLeistung As String = "PROVIDER=SQLOLEDB; Data Source=" & Servername & ";Initial Catalog=" & DBLeistung & ";Trusted_Connection=no;Timeout=" & ServerTimeout & ";user id=<entfernt>;Password=<entfernt>"
Public Const DBConDichtkegel As String = "PROVIDER=SQLOLEDB; Data Source=" & Servername & ";Initial Catalog=" & DBDichtkegel & ";Trusted_Connection=no;Timeout=" & ServerTimeout & ";user id=<entfernt>;Password=<entfernt>"
Public Const DBConTeilenummer As String = "PROVIDER=SQLOLEDB; Data Source=" & Servername & ";Initial Catalog=" & DBTeilenummer & ";Trusted_Connection=no;Timeout=" & ServerTimeout & ";user id=<entfernt>;Password=<entfernt>"
Public con As New ADODB.Connection
Public result As New ADODB.Recordset
Public TL_array() As String
Dim Befehl As String
' >>> Python: 02_software/src/ramex/messwerterfassung.py: MesswerteRepo.speichern()
Public Function Mess_Daten_SQL(Auftrag As String, Vorgang As String) As String

    Dim myCharge As String
    Dim myMaschine As String
    Dim TNR As String
    Dim firstInsertID As Long

    myCharge = Tabelle6.Cells(8, 2).Value ' 18 Zeichen Charge
    myMaschine = Tabelle6.Cells(5, 2).Value ' 10,1 Zeichen Maschine
    TNR = Tabelle6.Cells(3, 2).Value
    
    On Error GoTo trans_Error
    
    con.Open DBConMesswerte
    con.BeginTrans
    
    ' Führe den ersten Insert aus und speichere die ID
    Befehl = " INSERT INTO Messwerte " _
        & "(Auftrag,SAP_Merkmal,SAP_Vorgang,Datum,Teilenummer,Maschine,Charge,Messwert,KommentarESP,KommentarZeit,Messfolge,Messreihe)" _
        & " OUTPUT INSERTED.ID " _
        & " VALUES " _
        & "('" & Auftrag & "','" & Merkmalsnummer_A(1) & "','" & Vorgang & "',GETDATE()," _
        & "'" & TNR & "','" & myMaschine & "','" & myCharge & "','" & Messwerte(1, 1) & "'," _
        & "'" & Remark_ESP & "','" & Remark_Zeit & "',NULL,'1');"
    
    Set result = con.Execute(Befehl)
    firstInsertID = result(0)
    result.Close
    
    ' Aktualisiere die Messfolge des ersten Inserts
    Befehl = " UPDATE Messwerte SET Messfolge = " & firstInsertID & " WHERE ID = " & firstInsertID
    con.Execute (Befehl)
    
    ' Führe die restlichen Inserts aus und trage die ID des ersten Inserts in die Spalte Messfolge ein
    For i = 1 To 30
        For Y = 1 To Anzahl_Wert(i)
            ' Überspringe den ersten Wert, da er bereits eingefügt wurde
            If Not (i = 1 And Y = 1) And Messwerte(i, Y) <> "" Then
                Befehl = " INSERT INTO Messwerte " _
                    & "(Auftrag,SAP_Merkmal,SAP_Vorgang,Datum,Teilenummer,Maschine,Charge,Messwert,KommentarESP,KommentarZeit,Messfolge,Messreihe)" _
                    & " VALUES " _
                    & "('" & Auftrag & "','" & Merkmalsnummer_A(i) & "','" & Vorgang & "',GETDATE()," _
                    & "'" & TNR & "','" & myMaschine & "','" & myCharge & "','" & Messwerte(i, Y) & "'," _
                    & "'" & Remark_ESP & "','" & Remark_Zeit & "','" & firstInsertID & "','" & Y & "');"
                
                con.Execute (Befehl)
            End If
        Next Y
    Next i
    
    con.CommitTrans
    con.Close
    Set con = Nothing
    
    Mess_Daten_SQL = "True"
    Exit Function
    
trans_Error:
    MsgBox "Error Mess_Daten_SQL", vbCritical
    con.RollbackTrans
    Mess_Daten_SQL = "False"
    Set con = Nothing
End Function

' >>> Python: 02_software/src/ramex/messwerterfassung.py: MesswerteRepo.cpk_werte()
Function DB_GET_CPK_Value(ByVal myAuftrag As String, ByVal myVorgang As String, ByVal myMerkmalsnummer As String, ByVal myMaschine As String) As Variant
    On Error GoTo trans_Error
    
    Dim arr() As Variant
    Dim i As Integer
    i = 1
    
    Dim myCommand As String
    Dim countCommand As String
    Dim anzahl_messwerte As Long
    'Count auslesen falls die Anzahl Messwerte nicht definiert ist

        countCommand = "SELECT COUNT(*) FROM Messwerte WHERE Maschine = '" & myMaschine & "' AND Auftrag =  '" & myAuftrag & "' AND SAP_Vorgang =  '" & myVorgang & "' AND SAP_Merkmal =  '" & myMerkmalsnummer & "'"
        con.Open DBConMesswerte
        Set result = con.Execute(countCommand)
            anzahl_messwerte = result(0)
        result.Close
        con.Close
         
        ReDim arr(1 To anzahl_messwerte, 0 To 1) ' Dimensionierung des zweidimensionalen Arrays

    
    myCommand = "SELECT Messwert, Messfolge FROM Messwerte WHERE Maschine = '" & myMaschine & "' AND Auftrag =  '" & myAuftrag & "' AND SAP_Vorgang =  '" & myVorgang & "' AND SAP_Merkmal =  '" & myMerkmalsnummer & "' ORDER BY ID ASC"
    
    con.Open DBConMesswerte
    Set result = con.Execute(myCommand)
    
    Do While Not result.EOF
        arr(i, 0) = result("Messwert") ' Messwert
        arr(i, 1) = result("Messfolge") ' Messfolge
        i = i + 1
        result.MoveNext
    Loop
    
    result.Close
    con.Close
    Set con = Nothing
    
    DB_GET_CPK_Value = arr
    Exit Function
    
trans_Error:
    MsgBox "Ein Fehler ist aufgetreten: " & Err.Description, vbExclamation, "Fehler"
    DB_GET_CPK_Value = False
    Set con = Nothing
End Function



' >>> Python: entfällt (SAP-RFC wird nicht verwendet)
Public Sub SAPErrorLog(Teilenummer As String, Auftrag As String, Fehler As String)

Dim myCharge As String
Dim myMaschine As String
Dim TNR As String

myCharge = Tabelle6.Cells(8, 2).Value ' 18 Zeichen Charge
myMaschine = Tabelle6.Cells(5, 2).Value ' 10 Zeichen Maschine
TNR = Tabelle6.Cells(3, 2).Value
            
    On Error GoTo trans_Error
    
    con.Open DBConMesswerte
         
        Befehl = " INSERT INTO ErrorLog " _
        & "(Teilenummer,Auftrag,Fehler,Datum)" _
        & " VALUES " _
        & "('" & Teilenummer & "','" & Auftrag & "','" & Fehler & "',GETDATE());"

        con.Execute (Befehl)
                                                    
    con.Close
    
    Set con = Nothing
    
    Exit Sub
    
trans_Error:
MsgBox Error, vbCritical

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: SpcRepo.teileliste()
Sub DB_Teilenummer_laden()

con.Open DBConTeilenummer

    Befehl = "SELECT Teilenummer,Arbeitsgang,Prüfart FROM Data ORDER BY Teilenummer ASC"
    
    Set result = con.Execute(Befehl)

    i = 0
    
    Do While Not result.EOF
        'in Array Eintragen
        ReDim Preserve TL_array(2, i)
        TL_array(0, i) = (result(0))
        TL_array(1, i) = (result(1))
        TL_array(2, i) = (result(2))
        result.MoveNext
        i = i + 1
    Loop

    result.Close
    
    con.Close
    Set con = Nothing
    
On Error Resume Next

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.prozessstatus() / letzte_zeit()
Function DB_Prozessfreigabe_TimeESP() As Integer

Dim Maschinennum As String
Dim Auftragsnum As String
Dim myStatus As String
Dim TNR As String
Dim Freigabe As Boolean

Maschinennum = Tabelle6.Cells(5, 2).Value
Auftragsnum = Tabelle6.Cells(4, 2).Value
TNR = Tabelle6.Cells(3, 2).Value

DB_Prozessfreigabe_TimeESP = 0
Kommentar = ""

     con.Open DBConLeistung
     
     On Error GoTo trans_Error
     
    'Freigabe suchen
    Set result = con.Execute("SELECT id,Status FROM NIOArchiv WHERE Auftrag =  '" & Auftragsnum & "' AND Teilenummer =  '" & TNR & "' AND Maschine =  '" & Maschinennum & "'")
    Do While Not result.EOF
        Tabelle6.Cells(9, 5).Value = result(0) ' ID NIO Archiv
        myStatus = result(1) ' Status
    result.MoveNext
    Loop
   
    result.Close
    
    If myStatus = "Prozess gesperrt" Then
        DB_Prozessfreigabe_TimeESP = 1
    End If
    
    ' Gemeinsame Zeitintervallüberwachung ESP mit ZP Synchronisiert
    If Tabelle6.Cells(11, 5).Value = 1 Then
        Set result = con.Execute("SELECT Datum FROM ZeitArchiv WHERE Auftrag =  '" & Auftragsnum & "' AND Maschine =  '" & Maschinennum & "' ORDER BY ID")
    Else
        Set result = con.Execute("SELECT Datum FROM ZeitArchiv WHERE Auftrag =  '" & Auftragsnum & "' AND Maschine =  '" & Maschinennum & "' AND PPlan =  'ZP' ORDER BY ID")
    End If

    time2 = "01.01.1999" 'Erste messung des Auftrags
    Do While Not result.EOF
        time2 = result(0)
        result.MoveNext
    Loop
      
    result.Close
    con.Close
    Set con = Nothing

    Exit Function

trans_Error:

Abbruch = True

End Function
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.neuer_auftrag()
Function DbNewAuftrag(dName As String, Maschine As String) As String()

Dim NewAuftrag(0 To 2) As String

    con.Open DBConLeistung

        If Left(dName, 1) = 0 Then
            'Bsp. 017211 AMD-ESP-Maschinen haben eine "0" vorangestellt zur Unterscheidung ZP-ESP
            Befehl = "SELECT Auftrag,Charge,Teilenummer FROM Data WHERE Maschine =  '" & Maschine & "' AND Plangruppe = 'AMD'"
        Else
            If Tabelle6.Cells(2, 2).Value = 2 Then
                If Tabelle6.Cells(8, 5).Value = 1 Then
                    'Timestamp ESP
                    Befehl = "SELECT Auftrag,Charge,Teilenummer FROM Data WHERE Maschine =  '" & Maschine & "' AND Plangruppe = 'CNC-Automotive'"
                ElseIf 2 Then
                    'Timestamp Zp
                    Befehl = "SELECT Auftrag,Charge,Teilenummer FROM Data WHERE Maschine =  '" & Maschine & "' AND Plangruppe = 'CNC-Automotive - ESP'"
                End If
            End If
          
            If Tabelle6.Cells(2, 2).Value = 3 Then
                Befehl = "SELECT Auftrag,Charge,Teilenummer FROM Data WHERE Maschine =  '" & Maschine & "' AND Plangruppe = 'Insel 1 RWDR - ESP'"
            End If
        End If
                         
        Set result = con.Execute(Befehl)
            
        Do While Not result.EOF
            NewAuftrag(0) = result(0)
            NewAuftrag(2) = result(1)
            NewAuftrag(1) = result(2)
            result.MoveNext
        Loop
     
    result.Close
    con.Close
    Set con = Nothing
                        
    DbNewAuftrag = NewAuftrag
        
End Function
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.email_nio()
Function DbEmail(myInsel As String) As String

    con.Open DBConLeistung
    
    Select Case myInsel
            
        Case Is = 1
            Befehl = "SELECT EMAIL_NIO_INSEL1 FROM Settings WHERE id = '1'"
        Case Is = 2
            Befehl = "SELECT EMAIL_NIO_INSEL2 FROM Settings WHERE id = '1'"
        Case Is = 3
            Befehl = "SELECT EMAIL_NIO_INSEL3 FROM Settings WHERE id = '1'"
        Case Is = 4
            Befehl = "SELECT EMAIL_NIO_INSEL4 FROM Settings WHERE id = '1'"
        Case Else
            Befehl = "SELECT EMAIL_NIO_INSEL4 FROM Settings WHERE id = '1'"
    End Select
           
        Set result = con.Execute(Befehl)
            
        Do While Not result.EOF
            DbEmail = result(0)
            result.MoveNext
        Loop
     
    result.Close
    con.Close
    Set con = Nothing
        
End Function
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.neuer_auftrag()
Sub DbTableUpdate(myMaschine As String, myOrdner As String)

Dim myUpdateTime As String
myUpdateTime = Format(Now, "yyyy.mm.dd hh:MM")

con.Open DBConLeistung
    
    
    'Version in die Übersicht eintragen
    con.Execute "UPDATE DATA SET " _
        & "Version = '" & DVersion & " | " & myUpdateTime & "' " _
        & "WHERE Maschine = '" & myMaschine & "' AND Abteilung = '" & myOrdner & "';"
    
    
    Befehl = "SELECT Data.Auftrag,Data.Teilenummer,Data.Charge" _
    & ",Data.Maschine,data.Abteilung" _
    & ",Plangruppe.Pfad_LK_DB,Plangruppe.Pfad_Menu,Plangruppe.Insel" _
    & ",Plangruppe.Data_Senden,Plangruppe.Timestamp,Plangruppe.Sonderlosung" _
    & ",Plangruppe.QuadraXY,Plangruppe.Kommentare_ESP,Plangruppe.RWDR_Import" _
    & ",Plangruppe.RWDR_Import_Pfad,Plangruppe.HAP_NIO FROM Data " _
    & "INNER JOIN Plangruppe ON Data.PlanGruppe = Plangruppe.Planname WHERE" _
    & "(data.Maschine = '" & myMaschine & "' AND (data.Abteilung = '" & myOrdner & "'))"
    
    Set result = con.Execute(Befehl)
    
    'Auftragsdaten und Settings laden
    Do While Not result.EOF
        'Auftrag.TB_Auftrag.Text = Result(0)
        'Auftrag.TB_TL.Text = Result(1)
        'Auftrag.TB_Charge.Text = Result(2)
        With Tabelle6
            .Cells(13, 2) = result(6) 'PFMAIN
            .Cells(14, 2) = result(7) 'Insel
            .Cells(18, 2) = result(8) 'Data_Senden
            .Cells(8, 5) = result(9) 'Timestamp
            .Cells(2, 2) = result(10) 'Sonder AMD CNC
            .Cells(19, 2) = result(11) 'Quadra
            .Cells(2, 5) = result(12) 'KOM ESP
            .Cells(3, 5) = result(13) 'RWDR
            .Cells(4, 5) = result(14) 'RWDR Pfad
            .Cells(11, 5) = result(15) 'HAP
        End With
        result.MoveNext
    Loop

    result.Close
    con.Close
    Set con = Nothing

End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.neuer_auftrag()
Sub DB_NeuerAuftrag(Aufnum As String, TNR As String, Charge As String)
'Bei neuem Auftrag werden die Daten resetet und Zyklusgrenzen eingelesen

Dim Maschinennum As String
Dim Zyklus As Long
Dim myZyklus As Long
Dim Datum As String
Dim Auftragvorhanden As Boolean

Maschinennum = Tabelle6.Cells(5, 2).Value
Datum = Now
myZyklus = 0
Auftragvorhanden = False


'Ordner/ Abteilung auslesen
Dim pos1 As Integer
Dim Abteilung As String

pos1 = InStrRev(ThisWorkbook.Path, "\")
Abteilung = Mid(ThisWorkbook.Path, pos1 + 1)
   
    On Error GoTo trans_Error
    
    con.Open DBConLeistung
    
        'Update DB Maschinenummer -> Reset & Teilezyklen einspielen
        con.Execute "UPDATE DATA SET " _
        & "Auftrag = '" & Aufnum & "', Teilenummer = '" & TNR & "', " _
        & "CPK_1 = '', CPK_2 = '', CPK_3 = '', CPK_4 = '', CPK_5 = ''," _
        & "CPK_6 = '', CPK_7 = '', CPK_8 = '', CPK_9 = '', CPK_10 = ''," _
        & "CPK_11 = '', CPK_12 = '', CPK_13 = '', CPK_14 = '', CPK_15 = ''," _
        & "CPK_16 = '', CPK_17 = '', CPK_18 = '', CPK_19 = '', CPK_20 = ''," _
        & "CPK_21 = '', CPK_22 = '', CPK_23 = '', CPK_24 = '', CPK_25 = ''," _
        & "CPK_26 = '', CPK_27 = '', CPK_28 = '', CPK_29 = '', CPK_30 = ''," _
        & "UpdateTime = '" & Datum & "',Charge = '" & Charge & "'" _
        & "WHERE Maschine = '" & Maschinennum & "' AND Abteilung = '" & Abteilung & "';"
    
    con.Close
    Set con = Nothing

Exit Sub

trans_Error:
MsgBox "Error Neuer Auftrag", vbCritical
End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.zeitstempel()
Sub DB_timestamp()

Dim Maschinennum As String
Dim Auftragsnum As String
Dim Datum As String
Dim PTyp As String
Dim TNR As String

Maschinennum = Tabelle6.Cells(5, 2).Value
Auftragsnum = Tabelle6.Cells(4, 2).Value
TNR = Tabelle6.Cells(6, 2).Value
 

Select Case Tabelle6.Cells(8, 5).Value
    Case 1
        PTyp = "ESP"
    Case 2
        PTyp = "ZP"
End Select

    On Error GoTo trans_Error
    
    con.Open DBConLeistung
      
    con.Execute " INSERT INTO ZeitArchiv " _
        & "(Auftrag,Teilenummer,Maschine,PPlan,Datum)" _
        & " VALUES " _
        & "('" & Auftragsnum & "','" & TNR & "','" & Maschinennum & "','" & PTyp & "',GETDATE());"
      
    con.Close
    Set con = Nothing

Exit Sub

trans_Error:

MsgBox "TimeStamp Error", vbCritical

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.nio_sperren()
Sub DB_NIO_Gesperrt()
    
Dim Maschinennum As String
Dim Auftragsnum As String
Dim Datum As String
Dim PTyp As String
Dim TNR As String
Dim Bemerk As String
Dim myMassn As String
Dim myStatus As String

Maschinennum = Tabelle6.Cells(5, 2).Value
Auftragsnum = Tabelle6.Cells(4, 2).Value
Datum = Now
TNR = Tabelle6.Cells(3, 2).Value
Bemerk = ""
myMassn = ""
myStatus = "Prozess gesperrt"

    On Error GoTo trans_Error
    
    con.Open DBConLeistung
      
    con.Execute " INSERT INTO NioArchiv " _
        & "(Auftrag,Teilenummer,Maschine,Kommentar,Datum,Massnahme,Status)" _
        & " VALUES " _
        & "('" & Auftragsnum & "','" & TNR & "','" & Maschinennum & "','" & Bemerk & "','" & Datum & "','" & myMassn & "','" & myStatus & "');"
      
    con.Close
    Set con = Nothing
    
Exit Sub

trans_Error:

MsgBox "Error INSERT NioArchiv", vbCritical

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.nio_freigeben()
Sub DB_Nio_Bemerkung_Update(comment As String)

Dim myID As String
Dim Datum As String

Datum = Now
Bemerk = comment
myID = Tabelle6.Cells(9, 5).Value
 
    On Error GoTo trans_Error
    
    con.Open DBConLeistung
      
    con.Execute "UPDATE NioArchiv SET " _
         & "Massnahme = '" & comment & "' , Status = 'Prozess Freigabe' , Datum_Massnahme =  '" & Datum & "'" _
         & "WHERE ID LIKE '" & myID & "';"
         
    con.Close
    Set con = Nothing

Exit Sub

trans_Error:

MsgBox "Error UPDATE NioArchiv", vbCritical

End Sub
' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.cpk_senden()
Sub DB_update_LK()

Dim Maschinennum As String
Dim Auftragsnum As String
Dim Datum As String
Dim CPKW(30) As String

Maschinennum = Tabelle6.Cells(5, 2).Value
Auftragsnum = Tabelle6.Cells(4, 2).Value
Datum = Now

'Ordner/ Abteilung auslesen
Dim pos1 As Integer
Dim Abteilung As String

pos1 = InStrRev(ThisWorkbook.Path, "\")
Abteilung = Mid(ThisWorkbook.Path, pos1 + 1)

Dim i As Integer

For i = 0 To 29
    CPKW(i + 1) = Tabelle6.Cells(17, 10 + i * 5).Value
Next i
  

    On Error GoTo trans_Error
    
    con.Open DBConLeistung
             
   'Update DB CPK Werte & Messzyklus
   con.Execute "UPDATE DATA SET " _
   & "CPK_1 =  '" & CPKW(1) & "' , CPK_2 =  '" & CPKW(2) & "', CPK_3 =  '" & CPKW(3) & "', CPK_4 =  '" & CPKW(4) & "', CPK_5 =  '" & CPKW(5) & "'," _
   & "CPK_6 =  '" & CPKW(6) & "' , CPK_7 =  '" & CPKW(7) & "', CPK_8 =  '" & CPKW(8) & "', CPK_9 =  '" & CPKW(9) & "', CPK_10 =  '" & CPKW(10) & "'," _
   & "CPK_11 = '" & CPKW(11) & "', CPK_12 =  '" & CPKW(12) & "', CPK_13 =  '" & CPKW(13) & "', CPK_14 =  '" & CPKW(14) & "', CPK_15 =  '" & CPKW(15) & "'," _
   & "CPK_16 =  '" & CPKW(16) & "' , CPK_17 =  '" & CPKW(17) & "', CPK_18 =  '" & CPKW(18) & "', CPK_19 =  '" & CPKW(19) & "', CPK_20 =  '" & CPKW(20) & "'," _
   & "CPK_21 =  '" & CPKW(21) & "' , CPK_22 =  '" & CPKW(22) & "', CPK_23 =  '" & CPKW(23) & "', CPK_24 =  '" & CPKW(24) & "', CPK_25 =  '" & CPKW(25) & "'," _
   & "CPK_26 = '" & CPKW(26) & "', CPK_27 =  '" & CPKW(27) & "', CPK_28 =  '" & CPKW(28) & "', CPK_29 =  '" & CPKW(29) & "', CPK_30 =  '" & CPKW(30) & "'," _
   & "UpdateTime = '" & Datum & "'" _
   & "WHERE Maschine = '" & Maschinennum & "' AND Abteilung = '" & Abteilung & "';"
         
    con.Close
    Set con = Nothing

Exit Sub

trans_Error:

MsgBox "Error UPDATE", vbCritical

End Sub

' >>> Python: entfällt (Stabnummer, nicht RAM-Ex)
Public Sub DkStabnummer(myAuftragsnummer As String, Stabnummer As String, myMaschine As String)
            
On Error GoTo trans_Error
    
    con.Open DBConDichtkegel
                 
        Befehl = "INSERT INTO data " _
                & "(Auftrag,Stabnummer,Maschine,Datum)" _
                & " VALUES " _
                & "('" & myAuftragsnummer & "','" & Stabnummer & "','" & myMaschine & "',GETDATE());"
        con.Execute (Befehl)
                                    
    con.Close
    
    Set con = Nothing
    
    Exit Sub

trans_Error:

MsgBox "Error DkStabnummer", vbCritical

End Sub
' >>> Python: entfällt (Farbmarkierung, nicht RAM-Ex)
Public Sub DB_FarbCharge(myAuftragsnummer As String, myCharge As String, myMaschine As String, myTeilenummer As String)
            
On Error GoTo trans_Error

    con.Open DBConMesswerte
    
        Befehl = "INSERT INTO FarbmarkierungCharge " _
                & "(Auftrag,Teilenummer,Charge,Maschine,Datum)" _
                & " VALUES " _
                & "('" & myAuftragsnummer & "','" & myTeilenummer & "','" & myCharge & "','" & myMaschine & "',GETDATE());"
        con.Execute (Befehl)
                                    
    con.Close
    
    Set con = Nothing
    
    Exit Sub

trans_Error:

MsgBox "Error DB_FarbCharge" & vbNewLine & Err.Description, vbCritical

End Sub
' >>> Python: entfällt (Farbmarkierung, nicht RAM-Ex)
Sub DbGetFarbCharge(myAuftragsnummer As String)

Dim myText As String
Dim i As Integer
i = 0

Befehl = "SELECT Charge FROM FarbmarkierungCharge WHERE Auftrag =  '" & myAuftragsnummer & "'"

    On Error GoTo trans_Error
    con.Open DBConMesswerte
 
        Set result = con.Execute(Befehl)
    
        Do While Not result.EOF
            myText = myText & result(0) & vbNewLine
            i = i + 1
            result.MoveNext
        Loop
    
    result.Close
    con.Close
    Set con = Nothing
    
    If i = 0 Then
        Exit Sub
    ElseIf i = 1 Then
        myText = "Für diesen Auftrag wurde folgende Charge bereits dokumentiert:" & vbNewLine & myText
    ElseIf i > 1 Then
        myText = "Für diesen Auftrag wurden folgende Chargen bereits dokumentiert:" & vbNewLine & myText
    End If
    
    MsgBox myText, vbInformation
    
    Exit Sub

trans_Error:

MsgBox "Error DbGetFarbCharge" & vbNewLine & Err.Description, vbCritical

End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: SpcRepo.teiledaten()
Public Function DbGetTeiledaten(Teilenummer As String)

Dim i As Integer
Dim Anzahl_DB_spalten As Integer
Dim StrSplitter(0 To 41) As String
Anzahl_DB_spalten = 41
            
    StrSplitter(0) = "False" 'Default falls keinee Teilenummer vorhanden ist
    
    On Error GoTo trans_Error
    
    con.Open DBConTeilenummer
                 
        Befehl = "SELECT * FROM Data WHERE Teilenummer =  '" & Teilenummer & "'"
        
        Set result = con.Execute(Befehl) ' db.OpenRecordset(Befehl, dbOpenDynaset)
    
        'Teilenummer suchen
        Do While Not result.EOF
            For i = 0 To Anzahl_DB_spalten
                StrSplitter(i) = result(i)
            Next i
            Tabelle6.Cells(17, 2).Value = result(46) 'Tranmission Type| SAP = 0 | MSSQL = 1 | Aus = 2
            Tabelle6.Cells(10, 5).Value = result(47) '100%Prüfung
            Tabelle6.Cells(12, 5).Value = result(48) 'Raster
            result.MoveNext
        Loop
    
    result.Close
    con.Close
    Set con = Nothing
    
    'Datenübertragung Aus Button unsichtbar
    If Tabelle6.Cells(17, 2).Value = 2 Then
        Tabelle1.Shapes("Gestreifter Pfeil nach rechts 2").Visible = False
    Else
        Tabelle1.Shapes("Gestreifter Pfeil nach rechts 2").Visible = True
    End If
    
    DbGetTeiledaten = StrSplitter
    
    Exit Function

trans_Error:

MsgBox "Error DbGetTeiledaten", vbCritical

End Function

' >>> Python: 02_software/src/ramex/messwerterfassung.py: SpcRepo.kommentare_esp()
Public Sub DbGetKommentare(Select_Befehl As String)

Dim i As Integer
i = 0
    
    On Error GoTo trans_Error
    con.Open DBConTeilenummer
 
        Set result = con.Execute(Select_Befehl)
    
        'Kommentare in die Excel eintragen
        Do While Not result.EOF
            Tabelle6.Cells(2 + i, 8).Value = result(0)
            result.MoveNext
            i = i + 1
        Loop
    
    result.Close
    con.Close
    Set con = Nothing
    
    Exit Sub

trans_Error:

MsgBox "Error DbGetKommentare", vbCritical

End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: MesswerteRepo.verlauf()
Sub DB_Messwerte_Anzeigen(ByVal Auftragsnummer As String, ByVal Teilenummer As String, ByVal myMaschinennummer As String, ByVal Merkmalnummer As String)

    Dim Befehl As String
    Dim FeldCount As Integer
    Dim Daten() As String
    Dim Header() As String
    Dim i As Long, j As Long
    Dim ZeilenCount As Long

    con.Open DBConMesswerte

    ' SQL-Befehl
    If Merkmalnummer = "" Then
        Befehl = "SELECT * FROM Messwerte WHERE KommentarZeit <> 'ZeissImporter' AND Auftrag = '" & Auftragsnummer & "' AND Teilenummer = '" & Teilenummer & "' AND Maschine = '" & myMaschinennummer & "' ORDER BY ID DESC"
    Else
        Befehl = "SELECT * FROM Messwerte WHERE KommentarZeit <> 'ZeissImporter' AND Auftrag = '" & Auftragsnummer & "' AND Teilenummer = '" & Teilenummer & "' AND Maschine = '" & myMaschinennummer & "' AND SAP_Merkmal = '" & Merkmalnummer & "' ORDER BY ID DESC"
    End If

    Set result = con.Execute(Befehl)
    FeldCount = result.Fields.count

    ' Prüfen ob Daten vorhanden sind
    If result.EOF Then
        MsgBox "Keine Daten gefunden."
        result.Close: con.Close: Exit Sub
    End If

    ' Anzahl der Zeilen ermitteln
    ZeilenCount = 0
    Do While Not result.EOF
        ZeilenCount = ZeilenCount + 1
        result.MoveNext
    Loop

    ' Recordset zurücksetzen
    result.MoveFirst

    ' Arrays vorbereiten
    ReDim Daten(1 To ZeilenCount, 1 To FeldCount)
    Header = Split("ID|Auftrag|Merkmal|Vorgang|Maschine|Datum|Teil|Kommentar|Messwert|Kommentar2|Charge|Messfolge|Messreihe", "|")


    ' Daten in Array schreiben + ComboBox füllen
    i = 1
    Do While Not result.EOF
        For j = 1 To FeldCount
            If IsNull(result(j - 1)) Then
                Daten(i, j) = ""
            Else
                Daten(i, j) = CStr(result(j - 1))
            End If
        Next j

        'Merkmalnummer in ComboBox einfügen (wie vorher)
        If Merkmalnummer = "" Then
            Dim MerkmalVorhanden As Boolean
            MerkmalVorhanden = False

            For k = 0 To Meldung.ComboBox1.ListCount - 1
                If Meldung.ComboBox1.List(k) = Daten(i, 3) Then
                    MerkmalVorhanden = True
                    Exit For
                End If
            Next k

            If Not MerkmalVorhanden And Daten(i, 3) <> "" Then
                Meldung.ComboBox1.AddItem Daten(i, 3)
            End If
        End If
        
        i = i + 1
        result.MoveNext
    Loop

    ' ListBox1 konfigurieren und Array zuweisen
    With Meldung.ListBox1
        .Clear
        .ColumnCount = FeldCount
        .List = Daten
    End With

      

    ' ListBox2 (Header) als Array
    Dim HeaderArray() As String
    ReDim HeaderArray(1 To 1, 1 To FeldCount)
    For j = 1 To FeldCount
        If j <= UBound(Header) + 1 Then
            HeaderArray(1, j) = Header(j - 1)
        Else
            HeaderArray(1, j) = ""
        End If
    Next j

    With Meldung.ListBox2
        .Clear
        .ColumnCount = FeldCount
        .List = HeaderArray
    End With

    result.Close
    con.Close
    Set con = Nothing

End Sub

' >>> Python: 02_software/src/ramex/messwerterfassung.py: SpcRepo.insel()
Public Function DbGetArbeitsgangRAM(Teilenummer As String) As Boolean
   
    DbGetArbeitsgangRAM = False 'Default falls keinee Teilenummer vorhanden ist
    
    On Error GoTo trans_Error
    
    con.Open DBConTeilenummer
                 
        Befehl = "SELECT Arbeitsgang FROM Data WHERE Teilenummer =  '" & Teilenummer & "' AND Arbeitsgang like '%Ram%'"
        
        Set result = con.Execute(Befehl)
    
        'Teilenummer suchen
        Do While Not result.EOF
            DbGetArbeitsgangRAM = True
            result.MoveNext
        Loop
    
    result.Close
    con.Close
    Set con = Nothing
    
    
    Exit Function

trans_Error:

MsgBox "Error DbGetArbeitsgang", vbCritical

End Function

' >>> Python: 02_software/src/ramex/messwerterfassung.py: LkMessRepo.email_nio()
Public Function DbGetNIO_EMAIL(Teilenummer As String)

  'Anhand der TL wird die Insel ausgelesen, anschließend wird der passende Email-Verteiler ausgelesen
     
Dim myInsel As String
Dim EmailGroup As String

    On Error GoTo trans_Error
    
    con.Open DBConTeilenummer
                 
        Befehl = "SELECT Insel FROM Data WHERE Teilenummer =  '" & Teilenummer & "'"
        
        Set result = con.Execute(Befehl) ' db.OpenRecordset(Befehl, dbOpenDynaset)
    
        'Teilenummer suchen
        Do While Not result.EOF
            myInsel = result(0)
            result.MoveNext
        Loop
    
    result.Close
    
    Dim myID As Integer
        
    Select Case myInsel
        
        Case Is = "1"
            myID = 1
                
        Case Is = "2"
            myID = 2
            
        Case Is = "3"
            myID = 3
            
        Case Is = "4"
            myID = 3
            
        Case Else
            myID = 3
       
    End Select
    
    
    con.Close
    Set con = Nothing
    
    con.Open DBConLeistung
                 
        Befehl = "SELECT TOP 1 EmailTo FROM EmailTable WHERE ID =  '" & myID & "'"
        
        Set result = con.Execute(Befehl) ' db.OpenRecordset(Befehl, dbOpenDynaset)
    
        'Teilenummer suchen
        Do While Not result.EOF
            EmailGroup = result(0)
            result.MoveNext
        Loop
    
    result.Close
    
    
    con.Close
    Set con = Nothing
    
    DbGetNIO_EMAIL = EmailGroup
    Exit Function

trans_Error:

MsgBox "Error DbGetNIO_EMAIL", vbCritical

End Function
