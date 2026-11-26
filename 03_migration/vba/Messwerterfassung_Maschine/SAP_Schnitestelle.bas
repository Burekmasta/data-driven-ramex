' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : SAP_Schnitestelle
' Zweck       : SAP-RFC-Anbindung (Messdaten nach SAP).
' Ersetzt durch: nicht übernommen – wird im VBA nirgends aufgerufen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 3 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Declare PtrSafe Function apiGetClassName Lib "User32" Alias "GetClassNameA" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function apiGetDesktopWindow Lib "User32" Alias "GetDesktopWindow" () As Long
Private Declare PtrSafe Function apiGetWindow Lib "User32" Alias "GetWindow" (ByVal hWnd As Long, ByVal wCmd As Long) As Long
Private Declare PtrSafe Function apiGetWindowLong Lib "User32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function apiGetWindowText Lib "User32" Alias "GetWindowTextA" (ByVal hWnd As Long, ByVal lpString As String, ByVal aint As Long) As Long
Private Const mcGWCHILD = 5
Private Const mcGWHWNDNEXT = 2
Private Const mcGWLSTYLE = (-16)
Private Const mcWSVISIBLE = &H10000000
Private Const mconMAXLEN = 255
Private Const WM_CLOSE = &H10

#If VBA7 Then
'  Code is running in the new VBA7 editor
     #If Win64 Then
     '  Code is running in 64-bit version of Microsoft Office
        Private Declare PtrSafe Function FindWindow Lib "User32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
        Private Declare PtrSafe Function PostMessage Lib "User32" Alias "PostMessageA" (ByVal hWnd As LongPtr, ByVal wMsg As LongPtr, ByVal wParam As LongPtr, lParam As Any) As LongPtr

        Private Declare PtrSafe Function GetWindowText Lib "User32" Alias "GetWindowTextA" (ByVal hWnd As LongPtr, ByVal lpString As String, ByVal cch As LongPtr) As LongPtr
        Private Declare PtrSafe Function GetWindowTextLength Lib "User32" Alias "GetWindowTextLengthA" (ByVal hWnd As LongPtr) As LongPtr
        Private Declare PtrSafe Function GetWindow Lib "User32" (ByVal hWnd As LongPtr, ByVal wCmd As LongPtr) As LongPtr
        Private Declare PtrSafe Function IsWindowVisible Lib "User32" (ByVal hWnd As LongPtr) As Boolean
           
     #Else
     '  Code is running in 32-bit version of Microsoft Office
        Private Declare Function FindWindow Lib "User32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
        Private Declare Function PostMessage Lib "User32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

        Private Declare Function GetWindowText Lib "User32" Alias "GetWindowTextA" (ByVal hWnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
        Private Declare Function GetWindowTextLength Lib "User32" Alias "GetWindowTextLengthA" (ByVal hWnd As Long) As Long
        Private Declare Function GetWindow Lib "User32" (ByVal hWnd As Long, ByVal wCmd As Long) As Long
        Private Declare Function IsWindowVisible Lib "User32" (ByVal hWnd As Long) As Boolean
       
     #End If
#Else
' Code is running in VBA version 6 or earlier
#End If



Private Const GW_HWNDNEXT = 2
Public Function Mess_Daten_SAP(Prueflos As String, Material As String, Werk As String, Auftrag As String, _
Vorgang As String, Pruefpunkt As String, Benutzer As String, Rechner_name As String, _
Teile_Nr As String, Regelkarte As Integer) As String

On Error GoTo F
Dim i As Integer, j As Long, Y As Integer, sap_zeile As Integer
Dim Column_Name(150) As String
Dim returnFunc As Boolean
Dim FunctionCtrl  As Object, theFunc As Object
Dim customers As Object, MARA As Object
Dim oBAPICtrl As Object, Columne As Object
Dim objh As Object
Dim anz As Integer
Dim Antwort As String
Dim return_t As Object
Dim return_s As Object
Dim Auftrag_Daten As Object
Dim AV_Vorgang As Object
Dim Prufmerkmale As Object
Dim Auftragsnummer(99) As String
Dim Prüflose(99) As String
Dim Datum(99) As String
Dim k As Integer
Dim LaufNR As String
Dim Steuer_sch As String
Dim Q_Bewertung As String
Dim Counter As Integer
Dim SPCData As Object
Dim Pfad As String

Dim myCharge As String
Dim myMaschine As String
Dim kom1(0) As String
Dim kom2(0) As String

kom1(0) = Remark_ESP
kom2(0) = Remark_Zeit
myCharge = Tabelle6.Cells(8, 2).Value ' 18 Zeichen Charge
myMaschine = Tabelle6.Cells(5, 2).Value ' 10 Zeichen Maschine

RFC_nochmal:

    ' Eröffnen des SAP Objects 'Functions'
    Set FunctionCtrl = CreateObject("SAP.Functions")

    ' Objekt 'SAP.Functions' bei SAP anmelden (hier in der T01)
    i = LOGIN_RFC(FunctionCtrl, "P01")

    'RFC aufrufen
    Set theFunc = FunctionCtrl.Add("ZBAPI_QE51N")
    Set sap_tabelle = theFunc.Tables.Item("SINGLE_RESULTS")

    theFunc.exports("INSPLOT") = Prueflos
    theFunc.exports("MATNR") = Material
    theFunc.exports("WERKS") = Werk
    theFunc.exports("AUFNR") = Auftrag
    theFunc.exports("INSPOPER") = Vorgang
    theFunc.exports("INSPPOINT") = Pruefpunkt
    theFunc.exports("INSP_NEW") = "T" 'Neues Prüflos
    theFunc.exports("UNAME") = Benutzer
    theFunc.exports("PCNAME") = Rechner_name
         
       
    'Neu ab Verwsion 6.10 / Neue SAP Felder für Charge (USERC1) und Maschinennummer (USERC2)
    theFunc.exports("USERC2") = myMaschine ' 10 Zeichen Maschine
    theFunc.exports("USERC1") = myCharge ' 18 Zeichen Charge
          
     sap_zeile = 0
     For i = 1 To 30
        For Y = 1 To Anzahl_Wert(i)
            If Messwerte(i, Y) <> "" Then
                sap_tabelle.AppendRow
                sap_zeile = sap_zeile + 1
                sap_tabelle.Value(sap_zeile, "INSPCHAR") = Merkmalsnummer_A(i)
                sap_tabelle.Value(sap_zeile, "INSPSAMPLE") = Stichp(i)

                'Auswahl Quantitatives oder Qualitatives Merkmal
                If Q_Merkmal(i) = True Then
                    If Messwerte(i, Y) = 1 Then
                        sap_tabelle.Value(sap_zeile, "CODE1") = "0011"
                    Else
                        sap_tabelle.Value(sap_zeile, "CODE1") = "0012"
                    End If
                    sap_tabelle.Value(sap_zeile, "CODE_GRP1") = "ATT"
                Else
                    sap_tabelle.Value(sap_zeile, "RES_VALUE") = Messwerte(i, Y)
                End If
                
                sap_tabelle.Value(sap_zeile, "REMARK") = kom1(0) 'Kommentar -> Grund der Erststückprüfung
                sap_tabelle.Value(sap_zeile, "ADD_INFO1") = kom2(0) 'Kommentar -> Grund der Zeitüberschreitung
                sap_tabelle.Value(sap_zeile, "RES_NO") = Y

            End If
        Next Y
    Next i
          
         
    ' RFC ausführen

    Set return_t = theFunc.Tables.Item("RETURN_T")
    Set return_s = theFunc.imports("RETURN")
    Set SPCData = theFunc.Tables.Item("QRESULTS_T")

    returnFunc = theFunc.Call

    
    ' Pfad für die SAP Regelkarte
    If Dir("C:\Program Files (x86)\SAP\FrontEnd\SAPgui\SAPGui.exe") = "" Then
      If Dir("C:\Program Files\SAP\FrontEnd\SAPgui\SAPGui.exe") = "" Then
          MsgBox ("File not found")
      Else
          Pfad = "C:\Program Files\SAP\FrontEnd\SAPgui\"
      End If

   Else
      Pfad = "C:\Program Files (x86)\SAP\FrontEnd\SAPgui\"
   End If

    ' CPK/CP Werte von der SAP Schnittestelle
    If SPCData.Rows.count > 1 Then
          For i = 1 To SPCData.Rows.count
            SAPReturn(i, 1) = SPCData.Cell(i, 5)
            SAPReturn(i, 2) = SPCData.Cell(i, 6)
            SAPReturn(i, 3) = Pfad + SPCData.Cell(i, 4)
            SAPReturn(i, 4) = SPCData.Cell(i, 3)
         Next i
    End If
    
    
    
    'Fehlerdokumentation
    Dim ReturnValue As String
    
    If return_t.Rows.count = 0 Then ' And Not (Rueck = 2 Or Rueck = 3) Then
       ReturnValue = "True"
    Else
       For i = 1 To return_t.Rows.count
          If return_t.Cell(i, 4) = "Prüflos nicht vorhanden" Then
            ReturnValue = "Prüflos nicht vorhanden"
          Else
            ReturnValue = ReturnValue & return_t.Cell(i, 4) & Chr(13)
          End If
       Next i
    End If
  
    ' Objekt schliessen
    Set theFunc = Nothing
    
    Mess_Daten_SAP = ReturnValue
    
Exit Function

F:

Mess_Daten_SAP = Error
On Error Resume Next

End Function
Public Function LOGIN_RFC(FunctionCtrl As Object, Maschine As String)
 Dim oLogonCtrl As Object
    Set oLogonCtrl = CreateObject("SAP.Logoncontrol.1")
    Set FunctionCtrl.Connection = oLogonCtrl.NewConnection
    FunctionCtrl.Connection.client = "<entfernt>"
    FunctionCtrl.Connection.User = "<entfernt>"
    FunctionCtrl.Connection.Password = "<entfernt>"
    FunctionCtrl.Connection.Destination = Maschine
    FunctionCtrl.Connection.system = Maschine
    FunctionCtrl.Connection.usedefaultsystem = True
    FunctionCtrl.Connection.Language = "DE"
    FunctionCtrl.Connection.autologon = 1
    FunctionCtrl.Connection.usesaplogonini = True
    FunctionCtrl.Connection.systemnumber = 30
    
    If Maschine = "T01" Then
      FunctionCtrl.Connection.systemid = "Integration- / Testsystem (T01)"
    End If
    If Maschine = "P01" Then
      FunctionCtrl.Connection.systemid = "Matwirt. + Vertrieb (P01)"
    End If
    If Maschine = "E01" Then
      FunctionCtrl.Connection.systemid = "Entwicklungsmaschine (E01)"
    End If
    
    'user logon to R/3
    If FunctionCtrl.Connection.IsConnected = 1 Then
       Exit Function
    End If
    
    'oBAPICtrl.defaultconnection.autologon = 1
    If FunctionCtrl.Connection.IsConnected = 0 Then
      If FunctionCtrl.Connection.Logon(0, True) = False Then
       MsgBox "R/3 connection failed"
       Exit Function
      End If
    End If
End Function
Private Function fGetCaption(hWnd As Long) As String
    Dim strBuffer As String
    Dim intCount As Integer

    strBuffer = String$(mconMAXLEN - 1, 0)
    intCount = apiGetWindowText(hWnd, strBuffer, mconMAXLEN)
    If intCount > 0 Then
        fGetCaption = Left$(strBuffer, intCount)
    End If
End Function
Public Sub SAP_Anwendung_Erstes_Fenster_löschen(prüfen As Boolean)
Dim lngx As Long, lngLen As Long
Dim lngStyle As Long, strCaption As String
Dim anz As Long
    anz = 0
    
    lngx = apiGetDesktopWindow()
    lngx = apiGetWindow(lngx, 5)
        
     Do While Not lngx = 0
        strCaption = fGetCaption(lngx)
        If Len(strCaption) > 0 Then
            lngStyle = apiGetWindowLong(lngx, mcGWLSTYLE)
           
            If lngStyle And mcWSVISIBLE Then
                 If Left(fGetCaption(lngx), 3) = "P01" Then
                     anz = anz + 1
                 End If
            End If
        End If
        lngx = apiGetWindow(lngx, mcGWHWNDNEXT)
     Loop
     
     
    lngx = apiGetDesktopWindow()
    lngx = apiGetWindow(lngx, 5)
    lngx = apiGetWindow(lngx, 1)
    
''    3.01 (Übertragung ohne SAP mit Rückmeldung möglich)
''    If prüfen Then
''        If anz = 0 Then
''        SAP_Open = False
''        MsgBox "Bitte öffnen Sie SAP und Starten die übertragung erneut."
''        Exit Sub
''        End If
''    End If
    
    If anz = 6 Then
      Do While Not lngx = 0
        strCaption = fGetCaption(lngx)
        If Len(strCaption) > 0 Then
            lngStyle = apiGetWindowLong(lngx, mcGWLSTYLE)
                       If lngStyle And mcWSVISIBLE Then
                 If Left(fGetCaption(lngx), 3) = "P01" Then
                    PostMessage lngx, WM_CLOSE, 0&, 0&
                    Exit Do
                 End If
            End If
        End If
        lngx = apiGetWindow(lngx, 3)
     Loop
    End If
End Sub
