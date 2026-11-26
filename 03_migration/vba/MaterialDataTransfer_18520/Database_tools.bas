' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Database_tools
' Zweck       : Alle Datenbankzugriffe der Materialdatenbank.
' Ersetzt durch: 02_software/src/ramex/db.py: Repository
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/db.py: Repository.dsc_ablegen()
Sub DB_add_DSC_File(strFileName As Variant, strFilePath As Variant, myP As String)

    Dim con As New ADODB.Connection
    Dim objStream As New ADODB.Stream
    
  
    'create the stream
    objStream.Type = adTypeBinary
    objStream.Open
    objStream.LoadFromFile strFilePath
   
    con.Open DBConStr
    
        Result.Open "Select * from dbo.DSC", con, adOpenDynamic, adLockOptimistic
     
        Result.AddNew
        Result!PROBEID = myP
        Result!fileName = strFileName
        Result!DSCFile = objStream.Read
        Result!Datum = Format(Now, "dd-mm-yyyy")
        Result.Update

    Result.Close
    objStream.Close
    
    con.Close
    
    'Connection schliessen
    Set Result = Nothing
    Set con = Nothing
    
End Sub

' >>> Python: 02_software/src/ramex/db.py: Repository.dsc_ablegen()
Sub ReadFile(strFileName As String, strFilePath As String, newFilename)
    
    Dim con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    Dim objStream As New ADODB.Stream
   
    'Database Connection
    constring = "Provider=SQLOLEDB;" & _
    "Data Source=" & SQL_Server & ";" & _
    "Initial Catalog=" & DB_Name & ";" & _
    "Trusted_connection=yes"
   
    'create the stream
    objStream.Type = adTypeBinary
    objStream.Open
   
    con.Open constring
    rs.Open "Select * from dbo.WPZ where Filename = '" & strFileName & "'", con, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
        objStream.Write rs!Data
        objStream.SaveToFile strFilePath & "\" & newFilename, adSaveCreateOverWrite
        objStream.Close
    End If
    
    rs.Close
    con.Close
    
    'Connection schliessen
    Set rs = Nothing
    Set con = Nothing
End Sub
' >>> Python: 02_software/src/ramex/db.py: Repository.probe_kopf() / probe_existiert()
Function CHECK_ProbenID(myPID As String) As Variant()

Dim returnVal(0 To 4) As Variant

returnVal(0) = False

con.Open DBConStr

befehl = "SELECT DATUM,AUFTRAG,MATERIAL,CHARGE FROM Messungen_Material WHERE PROBEID = '" & myPID & "' ORDER BY ID DESC"
    
Set Result = con.Execute(befehl)

Do While Not Result.EOF
    returnVal(0) = True
    returnVal(1) = Result(0)
    returnVal(2) = Result(1)
    returnVal(3) = Result(2)
    returnVal(4) = Result(3)
    Exit Do
Loop

Result.Close
con.Close
Set con = Nothing
    
CHECK_ProbenID = returnVal
    
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.naechste_pid() (SQL-Sequenz)
Function nextFreePID() As String
    
    Dim myPID As Long
    con.Open DBConStr
    
    'SELECT LETZTER EINTRAG PROBENID
    Set Result = con.Execute("SELECT TOP(1) PROBEID FROM Messungen_Material ORDER BY ID DESC")
    
    Do While Not Result.EOF
        nextFreePID = Result(0)
        Result.MoveNext
    Loop

    Result.Close
    con.Close
    Set con = Nothing
     
    'PROBENID + 1
    myPID = CLng(Mid(nextFreePID, 2, 7)) + 1
    Tabelle2.Cells(6, 3).Value = "P" & myPID
    
    'Return
    nextFreePID = "P" & myPID
    
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.material_spec()
Function Material_vorhanden(myMaterial As String, myVerfahren As String) As Boolean
     
    Material_vorhanden = False
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT * FROM Stamm_Material where MATERIAL = '" & myMaterial & "' AND PROCESS = '" & myVerfahren & "'")
    
    Do While Not Result.EOF
        Material_vorhanden = True
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
  
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.material_spec()
Function getMaterialSpec(myMaterial As String, myVerfahren As String) As Variant()
    
    'Zuordnung myMSpec()
      '0   [ID]                             55
      '1   [MATERIAL]                       56
      '2   [PROCESS]                        57
      '3   [DICHTE]                         58
      '4   [DICHTEMIN]                      59
      '5   [DICHTEMAX]                      60
      '6   [DICHTESINGLEMIN]                61
      '7   [ZUGFESTIGKEIT_QUER]             62
      '8   [ZUGFESTIGKEIT_QUERMIN]          63
      '9   [ZUGFESTIGKEIT_QUERMAX]          64
      '10  [ZUGFESTIGKEIT_QUERSINGLEMIN]    65
      '11  [BRUCHDEHNUNG_QUER]              66
      '12  [BRUCHDEHNUNG_QUERMIN]           67
      '13  [BRUCHDEHNUNG_QUERMAX]           68
      '14  [BRUCHDEHNUNG_QUERSINGLEMIN]
      '15  [KUGELDRUCK]
      '16  [KUGELDRUCKMIN]
      '17  [KUGELDRUCKMAX]
      '18  [KUGELDRUCKSINGLEMIN]
      '19  [SHORE]
      '20  [SHOREMIN]
      '21  [SHOREMAX]
      '22  [SHORESINGLEMIN]
      '23  [ZUGFESTIGKEIT_LAENGS]
      '24  [ZUGFESTIGKEIT_LAENGSMIN]
      '25  [ZUGFESTIGKEIT_LAENGSMAX]
      '26  [ZUGFESTIGKEIT_LAENGSSINGLEMIN]
      '27  [BRUCHDEHNUNG_LAENGS]
      '28  [BRUCHDEHNUNG_LAENGSSMIN]
      '29  [BRUCHDEHNUNG_LAENGSMAX]
      '30  [BRUCHDEHNUNG_LAENGSSINGLEMIN]
      '31  [STRECKSPANNUNG]
      '32  [STRECKSPANNUNGMIN]
      '33  [STRECKSPANNUNGMAX]
      '34  [STRECKSPANNUNGSINGLEMIN]
      '35  [STRECKDEHNUNG]
      '36  [STRECKDEHNUNGMIN]
      '37  [STRECKDEHNUNGMAX]
      '38  [STRECKDEHNUNGSINGLEMIN]
      '39  [EMODUL]
      '40  [EMODULMIN]
      '41  [EMODULMAX]
      '42  [EMODULSINGLEMIN]
      '43  [BRUCHSPANNUNG_MOLDFLON]
      '44  [BRUCHSPANNUNG_MOLDFLONMIN]
      '45  [BRUCHSPANNUNG_MOLDFLONMAX]
      '46  [BRUCHSPANNUNG_MOLDFLONSINGLEMIN]
      '47  [BRUCHDEHNUNG_MOLDFLON]
      '48  [BRUCHDEHNUNG_MOLDFLONMIN]
      '49  [BRUCHDEHNUNG_MOLDFLONMAX]
      '50  [BRUCHDEHNUNG_MOLDFLONSINGLEMIN]
      '51  [KOMBI_SM_SB_QUER]
      '52  [KOMBI_EM_EB_QUER]
      '53  [KOMBI_SM_SB_LAENGS]
      '54  [KOMBI_EM_EB_LAENGS]
      
    Dim i As Integer
    
    Dim returnVal(0 To 54) As Variant
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT * FROM Stamm_Material where MATERIAL = '" & myMaterial & "' AND PROCESS = '" & myVerfahren & "'")
    
    Do While Not Result.EOF
        For i = 0 To 54
            
            If IsNull(Result(i)) = True Then
                 returnVal(i) = ""
            Else
                 returnVal(i) = Result(i)
            End If
                     
        Next i
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
    
    getMaterialSpec = returnVal
      
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.teil_stamm()
Function getTeilenummerSpec(myTeilenummer As String) As Variant()
    
    'Zuordnung mySpecArray()
      '0   [ID]
      '1   [Teilenummer]
      '2   [KOMBI_FL_RI_RÜ]
      '3   [ZUGFESTIGKEIT_RINGE]
      '4   [ZUGFESTIGKEIT_RINGEMIN]
      '5   [ZUGFESTIGKEIT_RINGEMAX]
      '6   [ZUGFESTIGKEIT_RINGESINGLEMIN]
      '7   [BRUCHDEHNUNG_RINGE]
      '8   [BRUCHDEHNUNG_RINGEMIN]
      '9   [BRUCHDEHNUNG_RINGEMAX]
      '10  [BRUCHDEHNUNG_RINGESINGLEMIN]
      '11  [FORCE4S]
      '12  [FORCE4SMIN]
      '13  [FORCE4SMAX]
      '14  [FORCE4SSINGLEMIN]
      '15  [BRUCHSPANNUNG_RINGE]
      '16  [BRUCHSPANNUNG_RINGEMIN]
      '17  [BRUCHSPANNUNG_RINGEMAX]
      '18  [BRUCHSPANNUNG_RINGESINGLEMIN]
      '19  [DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE]
      '20  [DEHNUNG_BEI_ZUGFESTIGKEIT_RINGEMIN]
      '21  [DEHNUNG_BEI_ZUGFESTIGKEIT_RINGEMAX]
      '22  [DEHNUNG_BEI_ZUGFESTIGKEIT_RINGESINGLEMIN]
      '23  [ZUGSPANNUNG_RINGE_50PROZENT]
      '24  [ZUGSPANNUNG_RINGE_50PROZENTSMIN]
      '25  [ZUGSPANNUNG_RINGE_50PROZENTMAX]
      '26  [ZUGSPANNUNG_RINGE_50PROZENTSINGLEMIN]
      '
     
    Dim i As Integer

    Dim returnVal(0 To 26) As Variant
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT * FROM Stamm_Teilenummer where Teilenummer = '" & myTeilenummer & "'")
    
    Do While Not Result.EOF
        For i = 0 To 26
            
            If IsNull(Result(i)) = True Then
                 returnVal(i) = ""
            Else
                 returnVal(i) = Result(i)
            End If
                     
        Next i
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
    
    getTeilenummerSpec = returnVal
      
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.teil_stamm()
Function Teilenummer_vorhanden(myTeilenummmer As String) As Boolean
     
    'Default kein Eintrag vorhanden
    Teilenummer_vorhanden = False
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT * FROM Stamm_Teilenummer WHERE Teilenummer = '" & myTeilenummmer & "'")
    
    Do While Not Result.EOF
        Teilenummer_vorhanden = True
        If Result(0) = True Then
            Teilenummer_vorhanden = True
        End If
        
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
  
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.teil_spec_log() (Upsert)
Function DB_KOMBI_FL_RI_RÜ(myTeilenummmer As String) As Boolean
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT KOMBI_FL_RI_RÜ FROM Stamm_Teilenummer WHERE Teilenummer = '" & myTeilenummmer & "'")
    
    Do While Not Result.EOF
        DB_KOMBI_FL_RI_RÜ = Result(0)
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
  
End Function

' >>> Python: 02_software/src/ramex/db.py: Repository.fuege_messungen_ein() in einer Transaktion
Sub transmission(myProbenid As String, strText() As String, ByVal Xcou As Integer, ByVal Ycou As Integer, strHead() As String, Prüfmethode As String)

Dim i As Integer
Dim befehl_values As String
Dim myKennwert As String
Dim myNest As String
Dim nestcounter(30) As Integer
Dim befehl2 As String

For i = 1 To 30
    nestcounter(i) = 0
Next i

For i = 3 To Ycou
   
    Select Case Prüfmethode
    
    Case Is = "Ringzug"
        
        If Vorschau.Caption = "Vorschau Ringzug" Then
            'Nur Ringzug benötigt Daten in MessungMaterial
            befehl2 = "INSERT INTO Messungen_Material (PROBEID,NEST,NESTLFDNR,DATUM,TEILENUMMER,AUFTRAG,CHARGE,MATERIAL,PRUFER,MASCHINE,PRUEFKOERPER,BEMERKUNG,VERFAHREN,PROBENANNAHME)"
            
            befehl2 = befehl2 & " VALUES ('" & myProbenid & "','1','" & i - 2 & "',GETDATE(),'" & strText(1) & "','" & strText(2) & "','" & strText(3) & "', '" & strText(4) & "'," & _
            "'" & strText(5) & "','" & Vorschau.ComboBox1.Text & "','" & strText(6) & "','" & Vorschau.TextBox1.Text & "'," & _
            "'" & strText(7) & "','" & Vorschau.TB_Datum.Text & "')"
            
            'Dummynummer für Nest und Nestlfdnr ->Dataviewer Join
            befehl = "INSERT INTO Messungen_Ring (PROBEID,NEST,NESTLFDNR,DATUM,TEILENUMMER,AUFTRAG,CHARGE,PRUFER,MASCHINE,PRUEFKOERPER,BEMERKUNG,PRUEFMETHODE,PROBENANNAHME,"
             
            befehl_values = ") VALUES ('" & myProbenid & "','1','" & i - 2 & "',GETDATE(),'" & strText(1) & "','" & strText(2) & "','" & strText(3) & "'," & _
            "'" & strText(5) & "','" & Vorschau.ComboBox1.Text & "','" & strText(6) & "','" & Vorschau.TextBox1.Text & "'," & _
            "'" & Prüfmethode & "','" & Vorschau.TB_Datum.Text & "',"
        
        
        
        Else
            'Nestzuordnung über Export-Datei (LF RI RÜ)
            befehl = "INSERT INTO Messungen_Ring (PROBEID,DATUM,TEILENUMMER,AUFTRAG,CHARGE,PRUFER,MASCHINE,PRUEFKOERPER,BEMERKUNG,PRUEFMETHODE,PROBENANNAHME,"
             
            befehl_values = ") VALUES ('" & myProbenid & "',GETDATE(),'" & strText(1) & "','" & strText(2) & "','" & strText(3) & "'," & _
            "'" & strText(5) & "','" & Vorschau.ComboBox1.Text & "','" & strText(6) & "','" & Vorschau.TextBox1.Text & "'," & _
            "'" & Prüfmethode & "','" & Vorschau.TB_Datum.Text & "',"
        
        End If
        
    Case Is = "Rückstellverhalten"
        
        befehl = "INSERT INTO Messungen_Rueck (PROBEID,DATUM,TEILENUMMER,AUFTRAG,CHARGE,PRUFER,MASCHINE,PRUEFKOERPER,BEMERKUNG,PRUEFMETHODE,PROBENANNAHME,"
             
        befehl_values = ") VALUES ('" & myProbenid & "',GETDATE(),'" & strText(1) & "','" & strText(2) & "','" & strText(3) & "'," & _
        "'" & strText(5) & "','" & Vorschau.ComboBox1.Text & "','" & strText(6) & "','" & Vorschau.TextBox1.Text & "'," & _
        "'" & Prüfmethode & "','" & Vorschau.TB_Datum.Text & "',"
        
    Case Else
        
        befehl = "INSERT INTO Messungen_Material (PROBEID,DATUM,TEILENUMMER,AUFTRAG,CHARGE,MATERIAL,PRUFER,MASCHINE,PRUEFKOERPER,BEMERKUNG,VERFAHREN,PROBENANNAHME,"
        
        befehl_values = ") VALUES ('" & myProbenid & "',GETDATE(),'" & strText(1) & "','" & strText(2) & "','" & strText(3) & "', '" & strText(4) & "'," & _
        "'" & strText(5) & "','" & Vorschau.ComboBox1.Text & "','" & strText(6) & "','" & Vorschau.TextBox1.Text & "'," & _
        "'" & strText(7) & "','" & Vorschau.TB_Datum.Text & "',"
        
    End Select
    

    For j = 1 To Xcou
                  
        myKennwert = Tools.getKennwerte(strHead(j))
            
        If myKennwert <> "nohit" Then
                   
            'Befehl_values mit Werten aus der Tabelle füllen
            wert = Tabelle1.Cells(i, j).Value
            
            If IsNumeric(wert) Then
            
                wert = Math.Round(wert, 3)
                
                'DataViewer eindeutige definition n.i.o. Werte
                If Tabelle1.Cells(i, j).Font.ColorIndex = 3 Then
                    wert = wert & "*"
                End If
                
            End If
                   
                   
            'Laufende NR. dem Nest zuweiesen
            If myKennwert = "NEST" Then
                
                nestcounter(wert) = nestcounter(wert) + 1
                
                befehl = befehl & Tools.getKennwerte(strHead(j)) & ",NESTLFDNR,"
                
                befehl_values = befehl_values & "'" & wert & "','" & nestcounter(wert) & "'" & ","
                      
            Else
                
                'Kennwerte nicht NEST
                befehl = befehl & Tools.getKennwerte(strHead(j)) & ","
                    
                If wert = "" Then
                    befehl_values = befehl_values & "''" & ","
                Else
                    befehl_values = befehl_values & "'" & wert & "'" & ","
                End If
                
            End If
            
        End If
                    
    Next j
            
    'Befehl Ende & Letztes Komma abschneiden
    Dim laenge As Integer
    Dim laenge2 As Integer
        
    laenge = Len(befehl)
    laenge2 = Len(befehl_values)
    befehl = Left(befehl, laenge - 1) & Left(befehl_values, laenge2 - 1)
    befehl = befehl & ")"
        
    'Daten übertragen ohne Status!
    con.Open DBConStr

    If Vorschau.Caption = "Vorschau Ringzug" Then
        con.Execute (befehl2)
    End If
    
    con.Execute (befehl)
                    
    con.Close
                                           
Next i

End Sub
' >>> Python: 02_software/src/ramex/db.py: Repository.material_spec_log() / teil_spec_log()
Sub DB_ToleranzLog(myProbenid As String, Prüfmethode As String, MSpec() As Variant, TSpec() As Variant)

Dim befehl2 As String

befehl2 = ""

Select Case Prüfmethode
    
    Case Is = "Ringzug"
        
        If Vorschau.Caption = "Vorschau Ringzug" Then
            befehl2 = "INSERT INTO TeilenummerSpecLog (PROBEID) VALUES ('" & myProbenid & "')"
        End If
        
        befehl = "UPDATE TeilenummerSpecLog SET " _
        & "Datum_Ring = GETDATE(), " _
        & "ZUGFESTIGKEIT_RINGE = '" & TSpec(3) & "', " _
        & "ZUGFESTIGKEIT_RINGEMIN = '" & TSpec(4) & "', " _
        & "ZUGFESTIGKEIT_RINGEMAX = '" & TSpec(5) & "'," _
        & "ZUGFESTIGKEIT_RINGESINGLEMIN = '" & TSpec(6) & "'," _
        & "BRUCHDEHNUNG_RINGE = '" & TSpec(7) & "', " _
        & "BRUCHDEHNUNG_RINGEMIN = '" & TSpec(8) & "', " _
        & "BRUCHDEHNUNG_RINGEMAX = '" & TSpec(9) & "'," _
        & "BRUCHDEHNUNG_RINGESINGLEMIN = '" & TSpec(10) & "'," _
        & "BRUCHSPANNUNG_RINGE = '" & TSpec(15) & "', " _
        & "BRUCHSPANNUNG_RINGEMIN = '" & TSpec(16) & "', " _
        & "BRUCHSPANNUNG_RINGEMAX = '" & TSpec(17) & "'," _
        & "BRUCHSPANNUNG_RINGESINGLEMIN = '" & TSpec(18) & "'," _
        & "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE = '" & TSpec(19) & "', " _
        & "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGEMIN = '" & TSpec(20) & "', " _
        & "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGEMAX = '" & TSpec(21) & "'," _
        & "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGESINGLEMIN = '" & TSpec(22) & "'," _
        & "ZUGSPANNUNG_RINGE_50PROZENT = '" & TSpec(23) & "', " _
        & "ZUGSPANNUNG_RINGE_50PROZENTMIN = '" & TSpec(24) & "', " _
        & "ZUGSPANNUNG_RINGE_50PROZENTMAX = '" & TSpec(25) & "'," _
        & "ZUGSPANNUNG_RINGE_50PROZENTSINGLEMIN = '" & TSpec(26) & "'" _
        & " WHERE PROBEID = '" & myProbenid & "';"
     
    Case Is = "Rückstellverhalten"
        
        befehl = "UPDATE TeilenummerSpecLog SET " _
        & "Datum_Rueck = GETDATE(), " _
        & "FORCE4S = '" & TSpec(11) & "', " _
        & "FORCE4SMIN = '" & TSpec(12) & "', " _
        & "FORCE4SMAX = '" & TSpec(13) & "'," _
        & "FORCE4SSINGLEMIN = '" & TSpec(14) & "'" _
        & " WHERE PROBEID = '" & myProbenid & "';"
               
    Case Else
        
        If Vorschau.Caption = "Vorschau Flach, Ring und Rück" Then
            'Eintrag für Ringzug und Rückstellverhalten
            befehl2 = "INSERT INTO TeilenummerSpecLog (PROBEID) VALUES ('" & myProbenid & "')"
        End If
        
        befehl = "INSERT INTO MaterialSpecLog (PROBEID,DATUM,DICHTE,DICHTEMIN,DICHTEMAX,DICHTESINGLEMIN," & _
        " ZUGFESTIGKEIT_QUER, ZUGFESTIGKEIT_QUERMIN, ZUGFESTIGKEIT_QUERMAX, ZUGFESTIGKEIT_QUERSINGLEMIN," & _
        " BRUCHDEHNUNG_QUER, BRUCHDEHNUNG_QUERMIN, BRUCHDEHNUNG_QUERMAX, BRUCHDEHNUNG_QUERSINGLEMIN," & _
        " KUGELDRUCK, KUGELDRUCKMIN, KUGELDRUCKMAX, KUGELDRUCKSINGLEMIN," & _
        " SHORE, SHOREMIN, SHOREMAX, SHORESINGLEMIN," & _
        " ZUGFESTIGKEIT_LAENGS, ZUGFESTIGKEIT_LAENGSMIN, ZUGFESTIGKEIT_LAENGSMAX, ZUGFESTIGKEIT_LAENGSSINGLEMIN," & _
        " BRUCHDEHNUNG_LAENGS, BRUCHDEHNUNG_LAENGSMIN, BRUCHDEHNUNG_LAENGSMAX, BRUCHDEHNUNG_LAENGSSINGLEMIN," & _
        " STRECKSPANNUNG, STRECKSPANNUNGMIN, STRECKSPANNUNGMAX, STRECKSPANNUNGSINGLEMIN," & _
        " STRECKDEHNUNG, STRECKDEHNUNGMIN, STRECKDEHNUNGMAX, STRECKDEHNUNGSINGLEMIN," & _
        " EMODUL, EMODULMIN, EMODULMAX, EMODULSINGLEMIN," & _
        " BRUCHSPANNUNG_MOLDFLON, BRUCHSPANNUNG_MOLDFLONMIN, BRUCHSPANNUNG_MOLDFLONMAX, BRUCHSPANNUNG_MOLDFLONSINGLEMIN," & _
        " BRUCHDEHNUNG_MOLDFLON, BRUCHDEHNUNG_MOLDFLONMIN, BRUCHDEHNUNG_MOLDFLONMAX, BRUCHDEHNUNG_MOLDFLONSINGLEMIN," & _
        " KOMBI_SM_SB_QUER, KOMBI_EM_EB_QUER, KOMBI_SM_SB_LAENGS, KOMBI_EM_EB_LAENGS" & _
        " ) VALUES "
        
        befehl = befehl & "('" & myProbenid & "',GETDATE()," & _
        "'" & MSpec(3) & "', '" & MSpec(4) & "','" & MSpec(5) & "','" & MSpec(6) & "'," & _
        "'" & MSpec(7) & "', '" & MSpec(8) & "','" & MSpec(9) & "','" & MSpec(10) & "'," & _
        "'" & MSpec(11) & "', '" & MSpec(12) & "','" & MSpec(13) & "','" & MSpec(14) & "'," & _
        "'" & MSpec(15) & "', '" & MSpec(16) & "','" & MSpec(17) & "','" & MSpec(18) & "'," & _
        "'" & MSpec(19) & "', '" & MSpec(20) & "','" & MSpec(21) & "','" & MSpec(22) & "'," & _
        "'" & MSpec(23) & "', '" & MSpec(24) & "','" & MSpec(25) & "','" & MSpec(26) & "'," & _
        "'" & MSpec(27) & "', '" & MSpec(28) & "','" & MSpec(29) & "','" & MSpec(30) & "'," & _
        "'" & MSpec(31) & "', '" & MSpec(32) & "','" & MSpec(33) & "','" & MSpec(34) & "'," & _
        "'" & MSpec(35) & "', '" & MSpec(36) & "','" & MSpec(37) & "','" & MSpec(38) & "'," & _
        "'" & MSpec(39) & "', '" & MSpec(40) & "','" & MSpec(41) & "','" & MSpec(42) & "'," & _
        "'" & MSpec(43) & "', '" & MSpec(44) & "','" & MSpec(45) & "','" & MSpec(46) & "'," & _
        "'" & MSpec(47) & "', '" & MSpec(48) & "','" & MSpec(49) & "','" & MSpec(50) & "',"
  
        befehl = befehl & "'" & conBool(MSpec(51)) & "', '" & conBool(MSpec(52)) & "','" & conBool(MSpec(53)) & "','" & conBool(MSpec(54)) & "')"
      
End Select
        
'Daten übertragen ohne Status!
con.Open DBConStr
    
If befehl2 <> "" Then con.Execute (befehl2)
    
con.Execute (befehl)
                    
con.Close

End Sub
' >>> Python: 02_software/src/ramex/auswertung.py: ist_wahr()
Function conBool(myValue As Variant) As String

If myValue = "Falsch" Then
    conBool = "0"
    Exit Function
End If

If myValue = "Wahr" Then
    conBool = "1"
    Exit Function
End If

End Function

' >>> Python: 02_software/src/ramex/db.py: Repository.hat_ringzug()
Function Ringzug_vorhanden(myPID As String) As Boolean
     
    Ringzug_vorhanden = False
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT PRUEFMETHODE FROM Messungen_Ring where PROBEID = '" & myPID & "' AND PRUEFMETHODE = 'Ringzug'")
    
    Do While Not Result.EOF
        Ringzug_vorhanden = True
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
  
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.hat_rueck()
Function Rueckstell_vorhanden(myPID As String) As Boolean
     
    Rueckstell_vorhanden = False
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT PRUEFMETHODE FROM Messungen_Rueck where PROBEID = '" & myPID & "' AND PRUEFMETHODE = 'Rückstellverhalten'")
    
    Do While Not Result.EOF
        Rueckstell_vorhanden = True
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
  
End Function
' >>> Python: 02_software/src/ramex/db.py: Repository.gesperrte_nester()
Function getNestStatus(myProbenid As String) As Boolean()
    
    Dim returnVal(1 To 20) As Boolean
     
    con.Open DBConStr
    
    Set Result = con.Execute("SELECT NEST,STATUS FROM Messungen_Material where PROBEID = '" & myProbenid & "'")
    
    Do While Not Result.EOF
        
        If Result(1) = "Gesperrt" Then
            returnVal(Result(0)) = False
        Else
            returnVal(Result(0)) = True
        End If
       
        Result.MoveNext
    Loop
    
    Result.Close
    con.Close
    Set con = Nothing
    
    getNestStatus = returnVal
      
End Function
