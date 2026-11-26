' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Spezification
' Zweck       : Spezifikationsprüfung je Prüfmethode und Auswertemethode M1/MN2–MN6/M7.
' Ersetzt durch: 02_software/src/ramex/auswertung.py, 02_software/src/ramex/kennwerte.py,
'                02_software/src/ramex/pruefplan.py
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/auswertung.py: werte_aus() + 02_software/src/ramex/pruefplan.py
Function SpezifikationsCheck(ByVal myVerfahren As String, ByVal Werkstoff As String, ByVal Nestspalte As Integer, _
ByVal Xcou As Integer, ByVal Ycou As Integer, strHead() As String, ByVal myProbenid As String, _
ByVal myAuftrag As String, ByVal Prüfmethode As String, ByVal myTeilenummer As String, MSpec() As Variant, TSpec() As Variant, myPrüfkörper As String, strText() As String) As String
           
    Dim mySpalte As Integer
    Dim NIO_HIT As Boolean
    Dim strNIO As String
      
    Dim i As Integer
    Dim m As Integer
    Dim x As Integer
    
    'Mit Nest
    Dim myStatus As String

    'Kein Schlechtteil Reset
    NIO_HIT = False
    strNIO = ""
    Dim Neststatus() As Boolean
    
    'Schriftfarbe Default to black
    Tabelle1.Range(Cells(3, 1), Cells(Ycou, Xcou)).Font.ColorIndex = 1
    
    'Prüfung mit Nest
    Dim PNest As Boolean
    
    If Vorschau.Caption = "Vorschau Ringzug" Then
        PNest = False
    Else
        PNest = True
    End If
    
    'Prüfen ob Flachzug, Ringzug und Rückstellverhalten geprüft werden müssen
    Select Case Vorschau.Caption
        
        Case Is = "Vorschau Flach, Ring und Rück"
            'Prüfen welche prüfungen bereits erfolgt sind
            'FL IO    ->Nur Flachzug
            'FL RÜ IO ->Flachzug und Rückstellverhalten
            'FL RI IO ->Flachzug und Ringzug
            Select Case Prüfmethode
                
                Case Is = "Flachzug"
                    myStatus = "FL IO"
                    'Alle Nester auf I.O setzten
                    ReDim Neststatus(1 To 20)
                    For i = 1 To 20
                        Neststatus(i) = True
                    Next i
                    
                Case Is = "Ringzug"
                
                    Neststatus = Database_tools.getNestStatus(myProbenid)
                    
                    If Database_tools.Rueckstell_vorhanden(myProbenid) Then
                        myStatus = "Frei"
                    Else
                        myStatus = "FL RI IO"
                    End If
                    
                Case Is = "Rückstellverhalten"
                    
                    Neststatus = Database_tools.getNestStatus(myProbenid)
                    
                    If Database_tools.Ringzug_vorhanden(myProbenid) Then
                        myStatus = "Frei"
                    Else
                        myStatus = "FL RÜ IO"
                    End If
            
            End Select
            
        Case Is = "Vorschau Flach und Ring"
             
             Select Case Prüfmethode
                
                Case Is = "Flachzug"
                    myStatus = "FL IO"
                    'Alle Nester auf I.O setzten
                    ReDim Neststatus(1 To 20)
                    For i = 1 To 20
                        Neststatus(i) = True
                    Next i
                Case Is = "Ringzug"
                
                    Neststatus = Database_tools.getNestStatus(myProbenid)
                    
                    myStatus = "Frei"
                  
            End Select
            
        Case Else
            'z.B. nur Flachzug
            'Alle Nester auf I.O setzten
            ReDim Neststatus(1 To 20)
            For i = 1 To 20
                Neststatus(i) = True
            Next i
            myStatus = "Frei"
            
    End Select
    
     
        
    Select Case Prüfmethode
        
          
        '****************************************************
        Case Is = "Schlauchzug"
        '****************************************************
                         
                 'Dichte
                mySpalte = Tools.getSpalte(strHead(), "Dichte", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(3), MSpec(4), MSpec(5), MSpec(6), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(3), MSpec(4), MSpec(5), MSpec(6), "Dichte")
                
                
                'ZUGFESTIGKEIT_LAENGS
                If MSpec(53) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sM", "s-M", "sB", "s-B", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sM", "s-M", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(23), MSpec(24), MSpec(25), MSpec(26), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(23), MSpec(24), MSpec(25), MSpec(26), "Zugfestigkeit längs")
                 
                 
                'ZUGFESTIGKEIT_QUER
                If MSpec(51) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sMQ", "s-MQ", "sBQ", "s-BQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sMQ", "s-MQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(7), MSpec(8), MSpec(9), MSpec(10), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(7), MSpec(8), MSpec(9), MSpec(10), "Zugfestigkeit quer")
            
            
                'BRUCHDEHNUNG_LAENGS
                If MSpec(54) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eB", "e-B", "eM", "e-M", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "eb", "e-B", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(27), MSpec(28), MSpec(29), MSpec(30), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(27), MSpec(28), MSpec(29), MSpec(30), "Bruchdehnung längs")
                 
                'BRUCHDEHNUNG_QUER
                If MSpec(52) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eBQ", "e-BQ", "eMQ", "e-MQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "ebQ", "e-BQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(11), MSpec(12), MSpec(13), MSpec(14), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(11), MSpec(12), MSpec(13), MSpec(14), "Bruchdehnung quer")
                
                'Kugeldruck
                mySpalte = Tools.getSpalte(strHead(), "Kugel", "", Xcou)
                If mySpalte <> "0" Then
                    Call MethodenAuswahl(mySpalte, MSpec(15), MSpec(16), MSpec(17), MSpec(18), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                    strNIO = NIOString(strNIO, MSpec(15), MSpec(16), MSpec(17), MSpec(18), "Kugel-Härte")
                End If
                
                'Shore
                mySpalte = Tools.getSpalte(strHead(), "Shore", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(19), MSpec(20), MSpec(21), MSpec(22), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(19), MSpec(20), MSpec(21), MSpec(22), "Shore-Härte")
                
                'E-Modul
                mySpalte = Tools.getSpalte(strHead(), "E-Modul", "Emod", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(39), MSpec(40), MSpec(41), MSpec(42), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(39), MSpec(40), MSpec(41), MSpec(42), "E-Modul")
        
        
        '****************************************************
        Case Is = "Flachzug"
        '****************************************************
        
            Select Case myPrüfkörper 'Prüfkörper
            
                '****************************************************
                Case Is = "Flachzug gestanzt"
                '****************************************************
                 
                 'Dichte
                mySpalte = Tools.getSpalte(strHead(), "Dichte", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(3), MSpec(4), MSpec(5), MSpec(6), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(3), MSpec(4), MSpec(5), MSpec(6), "Dichte")
                
                
                'ZUGFESTIGKEIT_LAENGS
                If MSpec(53) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sM", "s-M", "sB", "s-B", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sM", "s-M", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(23), MSpec(24), MSpec(25), MSpec(26), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(23), MSpec(24), MSpec(25), MSpec(26), "Zugfestigkeit längs")
                 
                 
                'ZUGFESTIGKEIT_QUER
                If MSpec(51) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sMQ", "s-MQ", "sBQ", "s-BQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sMQ", "s-MQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(7), MSpec(8), MSpec(9), MSpec(10), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(7), MSpec(8), MSpec(9), MSpec(10), "Zugfestigkeit quer")
            
            
                'BRUCHDEHNUNG_LAENGS
                If MSpec(54) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eB", "e-B", "eM", "e-M", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "eb", "e-B", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(27), MSpec(28), MSpec(29), MSpec(30), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(27), MSpec(28), MSpec(29), MSpec(30), "Bruchdehnung längs")
                 
                'BRUCHDEHNUNG_QUER
                If MSpec(52) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eBQ", "e-BQ", "eMQ", "e-MQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "ebQ", "e-BQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(11), MSpec(12), MSpec(13), MSpec(14), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(11), MSpec(12), MSpec(13), MSpec(14), "Bruchdehnung quer")
                
                'Kugeldruck
                mySpalte = Tools.getSpalte(strHead(), "Kugel", "", Xcou)
                If mySpalte <> "0" Then
                    Call MethodenAuswahl(mySpalte, MSpec(15), MSpec(16), MSpec(17), MSpec(18), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                    strNIO = NIOString(strNIO, MSpec(15), MSpec(16), MSpec(17), MSpec(18), "Kugel-Härte")
                End If
                
                'Shore
                mySpalte = Tools.getSpalte(strHead(), "Shore", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(19), MSpec(20), MSpec(21), MSpec(22), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(19), MSpec(20), MSpec(21), MSpec(22), "Shore-Härte")
                
                'E-Modul
                mySpalte = Tools.getSpalte(strHead(), "E-Modul", "Emod", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(39), MSpec(40), MSpec(41), MSpec(42), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(39), MSpec(40), MSpec(41), MSpec(42), "E-Modul")
        

                         
            '****************************************************
            Case Is = "Flachzug gespritzt"
            '****************************************************
        
                PNest = False
                
                'Dichte
                mySpalte = Tools.getSpalte(strHead(), "Dichte", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(3), MSpec(4), MSpec(5), MSpec(6), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(3), MSpec(4), MSpec(5), MSpec(6), "Dichte")
                
                'ZUGFESTIGKEIT_LAENGS
                If MSpec(53) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sM", "s-M", "sB", "s-B", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sM", "s-M", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(23), MSpec(24), MSpec(25), MSpec(26), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(23), MSpec(24), MSpec(25), MSpec(26), "Zugfestigkeit längs")
                
                'ZUGFESTIGKEIT_QUER
                If MSpec(51) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "sMQ", "s-MQ", "sBQ", "s-BQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "sMQ", "s-MQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(7), MSpec(8), MSpec(9), MSpec(10), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(7), MSpec(8), MSpec(9), MSpec(10), "Zugfestigkeit quer")
                
                'BRUCHDEHNUNG_LAENGS
                If MSpec(54) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eB", "e-B", "eM", "e-M", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "eb", "e-B", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(27), MSpec(28), MSpec(29), MSpec(30), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(27), MSpec(28), MSpec(29), MSpec(30), "Bruchdehnung längs")
                
                'BRUCHDEHNUNG_QUER
                If MSpec(52) Then
                    mySpalte = get_Mittelwert_Spalte(strHead(), "eBQ", "e-BQ", "eMQ", "e-MQ", Xcou, Ycou)
                Else
                    mySpalte = Tools.getSpalte(strHead(), "ebQ", "e-BQ", Xcou)
                End If
                Call MethodenAuswahl(mySpalte, MSpec(11), MSpec(12), MSpec(13), MSpec(14), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(11), MSpec(12), MSpec(13), MSpec(14), "Bruchdehnung quer")
                
                'Kugeldruck
                mySpalte = Tools.getSpalte(strHead(), "Kugel", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(15), MSpec(16), MSpec(17), MSpec(18), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(15), MSpec(16), MSpec(17), MSpec(18), "Kugel-Härte")
                
                'Shore
                mySpalte = Tools.getSpalte(strHead(), "Shore", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(19), MSpec(20), MSpec(21), MSpec(22), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(19), MSpec(20), MSpec(21), MSpec(22), "Shore")
                
                'E-Modul
                mySpalte = Tools.getSpalte(strHead(), "E-Modul", "", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(39), MSpec(40), MSpec(41), MSpec(42), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(39), MSpec(40), MSpec(41), MSpec(42), "E-Modul")
                
                'Streckspannung
                mySpalte = Tools.getSpalte(strHead(), "sY", "s-Y", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(31), MSpec(32), MSpec(33), MSpec(34), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(31), MSpec(32), MSpec(33), MSpec(34), "Streckspannung")
                
                'Streckdehnung
                mySpalte = Tools.getSpalte(strHead(), "eY", "e-Y", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(35), MSpec(36), MSpec(37), MSpec(38), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(35), MSpec(36), MSpec(37), MSpec(38), "Streckdehnung")
                
                'BRUCHSPANNUNG_MOLDFLON
                mySpalte = Tools.getSpalte(strHead(), "sB", "s-B", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(43), MSpec(44), MSpec(45), MSpec(46), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(43), MSpec(44), MSpec(45), MSpec(46), "Bruchspannung MF")
                
                'BRUCHDEHNUNG_MOLDFLON
                mySpalte = Tools.getSpalte(strHead(), "eB", "e-B", Xcou)
                Call MethodenAuswahl(mySpalte, MSpec(47), MSpec(48), MSpec(49), MSpec(50), NIO_HIT, Ycou, Neststatus(), Nestspalte)
                strNIO = NIOString(strNIO, MSpec(47), MSpec(48), MSpec(49), MSpec(50), "Bruchdehnung MF")
                   
       
        End Select
        
    '****************************************************
    Case Is = "Rückstellverhalten"
     '****************************************************
        
        'Kraft (4sec)
        mySpalte = Tools.getSpalte(strHead(), "F(4 s)", "", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(11), TSpec(12), TSpec(13), TSpec(14), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(11), TSpec(12), TSpec(13), TSpec(14), "Kraft (4sec)")
            
        
    '****************************************************
    Case Is = "Ringzug"
    '****************************************************
    
        'ZUGFESTIGKEIT RINGE
        mySpalte = Tools.getSpalte(strHead(), "smax", "Fmax", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(3), TSpec(4), TSpec(5), TSpec(6), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(3), TSpec(4), TSpec(5), TSpec(6), "ZUGFESTIGKEIT RINGE")
               
        'BRUCHDEHNUNG_RINGE
        mySpalte = Tools.getSpalte(strHead(), "eR", "", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(7), TSpec(8), TSpec(9), TSpec(10), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(7), TSpec(8), TSpec(9), TSpec(10), "BRUCHDEHNUNG RINGE")
        
        'BRUCHSPANNUNG_RINGE
        mySpalte = Tools.getSpalte(strHead(), "sR", "", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(15), TSpec(16), TSpec(17), TSpec(18), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(15), TSpec(16), TSpec(17), TSpec(18), "BRUCHSPANNUNG_RINGE")
        
        'DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE
        mySpalte = Tools.getSpalte(strHead(), "dL bei Fmax", "", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(19), TSpec(20), TSpec(21), TSpec(22), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(19), TSpec(20), TSpec(21), TSpec(22), "DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE")
        
        'ZUGSPANNUNG_RINGE_50PROZENT
        mySpalte = Tools.getSpalte(strHead(), "s50", "", Xcou)
        Call MethodenAuswahl(mySpalte, TSpec(23), TSpec(24), TSpec(25), TSpec(26), NIO_HIT, Ycou, Neststatus(), Nestspalte)
        strNIO = NIOString(strNIO, TSpec(23), TSpec(24), TSpec(25), TSpec(26), "ZUGSPANNUNG_RINGE_50PROZENT")
               
    End Select
    
    
    'Messungen in die Datenbank übertragen
    Call Database_tools.transmission(myProbenid, strText(), Xcou, Ycou, strHead(), Prüfmethode)
    
    
'Mit oder ohne Nest
If PNest Then
            
    'Status Eintragen nach Nest
    con.Open DBConStr
    con.Execute ("UPDATE Messungen_Material SET Status = ('" & myStatus & "') WHERE PROBEID = '" & myProbenid & "'")
              
    For i = 1 To 20
        If Neststatus(i) = False Then
            con.Execute ("UPDATE Messungen_Material SET Status = ('Gesperrt') WHERE PROBEID = '" & myProbenid & "' AND NEST = '" & i & "'")
        End If
    Next i
        
    con.Close
    Set con = Nothing
                
                
    If NIO_HIT = True Then
        Nest_max = Tabelle1.Cells(Ycou, Nestspalte).Value
                        
        x = 0
        strNest = " Folgende Nester sind gesperrt: "
        For i = 1 To Nest_max
            If Neststatus(i) = False Then
                strNest = strNest & "Nest " & i & " | "
                x = x + 1
            End If
        Next i
                        
        If x = 1 Then strNest = Replace(strNest, " Folgende Nester sind gesperrt: ", " Folgendendes Nest ist gesperrt: ")
                
        SpezifikationsCheck = "Datenübertragung erfolgreich / N.I.O Werte gefunden / " & strNest & vbNewLine & vbNewLine & strNIO

    Else
        If myStatus = "Frei" Then
            SpezifikationsCheck = "io"
        Else
            SpezifikationsCheck = "Übertragung io"
        End If
    End If
        
    'V5.41
    'Prüft ob bei vorangegangenen prüfungen N.i.O. Werte vorhanden sind und setzt NIO_HIT für die E-Mail
    
    Nest_max = Tabelle1.Cells(Ycou, Nestspalte).Value
    
     x = 0
        strNest = " Folgende Nester sind gesperrt: "
        For i = 1 To Nest_max
            If Neststatus(i) = False Then
                strNest = strNest & "Nest " & i & " | "
                x = x + 1
            End If
        Next i
                        
    If x = 1 Then strNest = Replace(strNest, " Folgende Nester sind gesperrt: ", " Folgendendes Nest ist gesperrt: ")
    
    For i = 1 To Nest_max
        If Neststatus(i) = False Then
            NIO_HIT = True
        End If
    Next i
        
    'Email automatisch versenden
    If NIO_HIT Then
        Call Tools.email_senden_NIO(myAuftrag, myProbenid, strNest, Werkstoff, Prüfmethode, myStatus, PNest)
    Else
        If myStatus = "Frei" And Prüfmethode <> "Schlauchzug" Then
            Call Tools.email_senden_IO(myAuftrag, myProbenid, Werkstoff)
        End If
    End If
        
Else

    'Status Eintragen
    con.Open DBConStr
    
    If NIO_HIT Then
        con.Execute ("UPDATE Messungen_Material SET Status = ('Gesperrt') WHERE PROBEID = '" & myProbenid & "'")
    Else
        con.Execute ("UPDATE Messungen_Material SET Status = ('Frei') WHERE PROBEID = '" & myProbenid & "'")
    End If
        
    con.Close
    Set con = Nothing
        
    If NIO_HIT Then
    
        SpezifikationsCheck = "Datenübertragung erfolgreich / N.I.O Werte gefunden / Material ist gesperrt" & _
        vbNewLine & vbNewLine & strNIO
            
    Else
        SpezifikationsCheck = "io"
    End If
                   
        
    'Email automatisch versenden
    If NIO_HIT Then
        Call Tools.email_senden_NIO(myAuftrag, myProbenid, strNIO, Werkstoff, Prüfmethode, myStatus, PNest)
    Else
        Call Tools.email_senden_IO(myAuftrag, myProbenid, Werkstoff)
    End If

End If
    
End Function
' >>> Python: 02_software/src/ramex/auswertung.py: pruefe_merkmal()
Sub MethodenAuswahl(ByVal mySpalte As Integer, ByVal myMethode As String, ByVal myMin As String, ByVal myMax As String, ByVal mySMin As String, _
ByRef NIO_HIT As Boolean, ByVal Ycou As Integer, ByRef Neststatus() As Boolean, ByVal Nestspalte As Integer)

Dim i As Integer
Dim g As Integer

Dim Messwert As Double
Dim nestanfang As Integer
Dim nestende As Integer
Dim strNest As String
Dim aktuellesnest As Integer
Dim Nest_max As Integer

aktuellesnest = 1000
nestanfang = 3
Nest_max = 0

Select Case myMethode
            
    Case Is = "M1"
        
        Messwert = Application.Average(Range(Cells(3, mySpalte), Cells(Ycou, mySpalte)))
        
        If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                'N.I.O
                NIO_HIT = True
                Tabelle1.Range(Cells(3, mySpalte), Cells(Ycou, mySpalte)).Font.ColorIndex = 3
               
'                'DataViewer definition n.i.o. Werte
'                For Each myCell In Tabelle1.Range(Cells(3, mySpalte), Cells(Ycou, mySpalte))
'                    myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                Next
               
        End If
  
    Case Is = "MN2"
    
        For i = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(i, Nestspalte).Value Then
                aktuellesnest = Tabelle1.Cells(i, Nestspalte).Value
                nestanfang = i
                nestende = i + 2
                              
                'Nest Mittelwert
                Messwert = Application.Average(Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)))
                                 
                If Messwert <> 0 Then
                    If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                        'N.I.O
                        NIO_HIT = True
                        Neststatus(aktuellesnest) = False
                        Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                         
'                        'DataViewer definition n.i.o. Werte
'                        For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                            myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                        Next
                    End If
                End If
                                                                 
            End If
        Next i
            
    Case Is = "MN3"
    
        For i = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(i, Nestspalte).Value Then
                aktuellesnest = Tabelle1.Cells(i, Nestspalte).Value
                nestanfang = i
                nestende = i + 2
                              
                'Nest Einzelwerte (Single Min)
                For g = 0 To 2
                    
                    Messwert = Tabelle1.Cells(i + g, mySpalte).Value
                    If Messwert <> 0 Then
                        If Messwert < CDbl(mySMin) Then
                            'N.I.O
                            NIO_HIT = True
                            Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                            Neststatus(aktuellesnest) = False
                            
'                            'DataViewer definition n.i.o. Werte
'                            For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                                myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                            Next
                        End If
                    End If
                    
                Next g
                              
                'Nest Mittelwert
                Messwert = Application.Average(Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)))
                                 
                If Messwert <> 0 Then
                    If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                        'N.I.O
                        NIO_HIT = True
                        Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                        Neststatus(aktuellesnest) = False
                        
'                        'DataViewer definition n.i.o. Werte
'                        For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                            myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                        Next
                    End If
                End If
                                                                                                                                       
            End If
        Next i
    
    Case Is = "MN4"
    
        For i = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(i, Nestspalte).Value Then
                aktuellesnest = Tabelle1.Cells(i, Nestspalte).Value
                nestanfang = i
                nestende = i + 2
                              
                'Nest Einzelwerte (Single Min)
                For g = 0 To 2
                    
                    Messwert = Tabelle1.Cells(i + g, mySpalte).Value
                    If Messwert <> 0 Then
                        If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                            'N.I.O
                            NIO_HIT = True
                            Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                            Neststatus(aktuellesnest) = False
'
'                            'DataViewer definition n.i.o. Werte
'                            For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                                myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                            Next
                        End If
                    End If
                    
                Next g
            End If
        Next i
        
    Case Is = "MN5"
    
          For i = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(i, Nestspalte).Value Then
                aktuellesnest = Tabelle1.Cells(i, Nestspalte).Value
                                    
                nestanfang = i
                nestende = i + 2
                
                '1 Werte pro Nest!
                Messwert = Tabelle1.Cells(nestanfang, mySpalte).Value
                                    
                If Messwert <> 0 Then
                    If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                                            
                        'N.I.O
                        Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                        NIO_HIT = True
                        Neststatus(aktuellesnest) = False
                        
'                         'DataViewer definition n.i.o. Werte
'                        For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                            myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                        Next
                    End If
                                   
                End If
                                
            End If
        Next i
            
    Case Is = "MN6"
    
        For i = 3 To Ycou
            If aktuellesnest <> Tabelle1.Cells(i, Nestspalte).Value Then
                aktuellesnest = Tabelle1.Cells(i, Nestspalte).Value
                                    
                nestanfang = i
                nestende = i + 2
                                    
                '2 Werte pro Nest!
                Messwert = Application.Average(Range(Cells(nestanfang, mySpalte), Cells(nestanfang + 1, mySpalte)))
                                    
                If Messwert <> 0 Then
                    If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                                            
                        'N.I.O
                        Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte)).Font.ColorIndex = 3
                        NIO_HIT = True
                        Neststatus(aktuellesnest) = False
                        
'                        'DataViewer definition n.i.o. Werte
'                        For Each myCell In Tabelle1.Range(Cells(nestanfang, mySpalte), Cells(nestende, mySpalte))
'                            myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                        Next
                    End If
                                   
                End If
                                
            End If
        Next i
        
    Case Is = "M7"
    
        Messwert = Application.Average(Range(Cells(3, mySpalte), Cells(5, mySpalte)))
        
        If Messwert < CDbl(myMin) Or Messwert > CDbl(myMax) Then
                'N.I.O
                Tabelle1.Range(Cells(3, mySpalte), Cells(Ycou, mySpalte)).Font.ColorIndex = 3
                NIO_HIT = True
                
'                'DataViewer definition n.i.o. Werte
'                For Each myCell In Tabelle1.Range(Cells(3, mySpalte), Cells(Ycou, mySpalte))
'                    myCell.Value = Replace(myCell.Value, "*", "") & "*"
'                Next
        End If
    Case Is = "None"
        'Keine Spezifikationsprüfung
End Select

End Sub
' >>> Python: entfällt (Testroutine)
Sub myTest()
Dim MyArray(1 To 12) As String

MyArray(1) = ""
MyArray(2) = "Nest"
MyArray(3) = "P"
MyArray(4) = "D"
MyArray(5) = "B"
MyArray(6) = "E"
MyArray(7) = "Ey"
MyArray(8) = "s-B"
MyArray(9) = "s-M"
MyArray(10) = "e-B"
MyArray(11) = "e-B"
MyArray(12) = "S0"
Debug.Print get_Mittelwert_Spalte(MyArray(), "sM", "s-M", "sB", "s-B", 11, 12)

End Sub
' >>> Python: 02_software/src/ramex/auswertung.py: waehle_kennwert() (KOMBI-Spalte)
Function get_Mittelwert_Spalte(strHead() As String, MyWert1_1 As String, MyWert1_2 As String, MyWert2_1 As String, MyWert2_2 As String, myXcou As Integer, myYcou As Integer)

Dim j As Integer
Dim avg_1 As Double
Dim avg_2 As Double
Dim avg_B As Integer
Dim avg_M As Integer
Dim avg_ziel As Integer

avg_1 = 0
avg_2 = 0

For j = 1 To myXcou

    If strHead(j) = MyWert1_1 Or strHead(j) = MyWert1_2 Then
        avg_1 = Application.Average(Range(Cells(3, j), Cells(myYcou, j)))
        avg_B = j
    End If

    If strHead(j) = MyWert2_1 Or strHead(j) = MyWert2_2 Then
        avg_2 = Application.Average(Range(Cells(3, j), Cells(myYcou, j)))
        avg_M = j
    End If

Next j

If avg_2 >= avg_1 Then
    get_Mittelwert_Spalte = avg_M
Else
    get_Mittelwert_Spalte = avg_B
End If

End Function

' >>> Python: 02_software/src/ramex/auswertung.py: Auswertung.nio_text()
Function NIOString(ByVal myNioStr As String, ByVal myMethode As String, ByVal myMin As String, ByVal myMax As String, ByVal mySingleMin As String, ByVal Bezeichnung) As String

NIOString = myNioStr

If Left(myMethode, 1) = "M" Then
    NIOString = myNioStr & Bezeichnung & " Min: " & myMin & " | " & "Max: " & myMax & " | " & "SingleMin:" & mySingleMin & vbNewLine
End If

End Function
