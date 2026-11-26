' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Email
' Zweck       : Mailversand per CDO/SMTP (n.i.O., Freigabe, RAM-Stundenleistung).
' Ersetzt durch: 02_software/src/ramex/benachrichtigung.py: Mailer, 02_software/src/ramex/messplatz.py
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 5 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

' >>> Python: 02_software/src/ramex/benachrichtigung.py: Mailer.sende()
Public Function SendEMail(ByVal myHtmlbody As String, ByVal myMailTo As String, ByVal myMailCC As String, ByVal mySubject As String)

 On Error GoTo ErrorHandler

    Dim smtpServer As String
    Dim smtpUser As String
    Dim smtpPort As Long
    Dim smtpPass As String
    Dim smtpTimeoutSec As Long
    
    Dim myFrom As String
    myFrom = "<E-Mail>"
    
    smtpServer = "<entfernt>"
    smtpUser = "<entfernt>"
    smtpPass = "<entfernt>"
    smtpPort = 2529
    smtpTimeoutSec = 10

    Dim iMsg As Object          ' CDO.Message
    Dim iConf As Object         ' CDO.Configuration
    Dim flds As Object          ' Fields

    Set iMsg = CreateObject("CDO.Message")
    Set iConf = CreateObject("CDO.Configuration")

    iConf.Load -1  ' CDO Source Defaults
    Set flds = iConf.Fields


    ' --- CDO SMTP Einstellungen (STARTTLS über 2529) ---
    With flds
        .Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2          ' SMTP via Network
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = smtpServer
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = smtpPort
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1   ' Basic auth (username/password)
        .Item("http://schemas.microsoft.com/cdo/configuration/sendusername") = smtpUser
        .Item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = smtpPass
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout") = smtpTimeoutSec
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = False    ' Kein Implicit-SSL, da STARTTLS
        .Item("http://schemas.microsoft.com/cdo/configuration/sendtls") = True
        .Update
    End With

    ' --- Nachricht aufbauen ---
    With iMsg
        Set .Configuration = iConf
        .To = myMailTo
        .CC = myMailCC
        .BCC = ""
        .From = IIf(myFrom <> "", myFrom, smtpUser)   ' Fallback: From = smtpUser
        .Subject = mySubject
        .HTMLBody = myHtmlbody
        .Send
    End With

    SendEMail = True
    Exit Function

ErrorHandler:
    SendEMail = False
    MsgBox "Fehler beim Senden via SMTP: " & vbCrLf & Err.number & " - " & Err.Description, vbExclamation, "CDO SMTP Fehler"


End Function

' >>> Python: 02_software/src/ramex/messplatz.py (Mail an ramex.toml ram_eg_empfaenger bei Eingriffsgrenze)
Sub sendmail_RAM(Strbody As String, myTeilenummer As String, myMaschine As String, myAuftrag As String)

  Strbody = "<body bgcolor=""#ffffff"">" & "<font color = #FFB90F ><font size=14><b>EKTB Messwerterfassung<sub></sub></i></b></font></font><br><br>" & "</body>" & _
            "<html><body>" & _
            "Teilenummer: " & myTeilenummer & "<br>" & _
            "Maschine: " & myMaschine & vbNewLine & "<br>" & _
            "Auftrag: " & myAuftrag & vbNewLine & "<br><br>" & _
            "Fehlertext: " & "<br><br>" & Strbody & "<br><br>" & _
            "Diese E-Mail wurde automatisch erstellt." & _
            "</body></html>"


            Call SendEMail(Strbody, "<E-Mail>", "", "RAM-Ex Stundenleistung")

End Sub

' >>> Python: 02_software/src/ramex/messplatz.py + LkMessRepo.email_nio()
Sub sendmail_NIO(Strbody As String, myTeilenummer As String, myMaschine As String, myAuftrag As String)

 Strbody = "<body bgcolor=""#ffffff"">" & "<font color = #FF0000 ><font size=14><b>EKTB Messwerterfassung<sub></sub></i></b></font></font><br><br>" & "</body>" & _
            "<html><body>" & _
            "Teilenummer: " & myTeilenummer & "<br>" & _
            "Maschine: " & myMaschine & vbNewLine & "<br>" & _
            "Auftrag: " & myAuftrag & vbNewLine & "<br><br>" & _
            "Fehlertext: " & "<br><br>" & Strbody & "<br><br>" & _
            "Diese E-Mail wurde automatisch erstellt." & _
            "</body></html>"
            
            Dim EmailTo As String
          
            EmailTo = DbEmail(Tabelle6.Cells(14, 2).Value)

            Call SendEMail(Strbody, EmailTo, "", "Messwerte außerhalb der Spezifikation")

End Sub

' >>> Python: 02_software/src/ramex/messplatz.py + LkMessRepo.email_freigabe()
Sub sendmail_IO(Strbody As String, myTeilenummer As String, myMaschine As String, myAuftrag As String)

Strbody = "<body bgcolor=""#ffffff"">" & "<font color = #00cd00 ><font size=14><b>EKTB Messwerterfassung<sub></sub></i></b></font></font><br><br>" & "</body>" & _
            "<html><body>" & _
            "Teilenummer: " & myTeilenummer & "<br>" & _
            "Maschine: " & myMaschine & vbNewLine & "<br>" & _
            "Auftrag: " & myAuftrag & vbNewLine & "<br><br>" & _
            "Massnahme: " & "<br><br>" & Strbody & "<br><br>" & _
            "Diese E-Mail wurde automatisch erstellt." & _
            "</body></html>"

            Dim EmailTo As String
            
            EmailTo = DB_Schnittstelle.DbGetNIO_EMAIL(myTeilenummer)
            Call SendEMail(Strbody, EmailTo, "", "Messwerte außerhalb der Spezifikation")
            
End Sub
