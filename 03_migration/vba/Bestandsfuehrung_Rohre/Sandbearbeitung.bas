' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Sandbearbeitung
' Zweck       : Sandbestand buchen, Nachbestellmail unter Mindestbestand.
' Ersetzt durch: 02_software/src/ramex/rohre.py: artikel_buchen(), 02_software/src/ramex/web/rohre.py (Mail an
'                ramex.toml [mail.empfaenger] nachbestellen)
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 1 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Dim anzahl As Integer
Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
Dim dbPath As String
        
' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.artikel_buchen()
Sub Sandbearbeitung()
    ' Verbindung mit der Access-Datenbank herstellen
    Set wsp = DBEngine(0)
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    ' Datensatz für den Sandsack abfragen
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung = 'Sand'")
    
    If rs.RecordCount > 0 Then
        ' Wert des Labels mit dem Datenbankwert aktualisieren
        Sand.lbAnzahl.Caption = rs.Fields("Anzahl").Value
        
        anzahl = rs.Fields("Anzahl").Value
    End If
    
    rs.Close
    Set rs = Nothing
    db.Close
    Set db = Nothing
End Sub


' >>> Python: 02_software/src/ramex/web/rohre.py: Nachbestell-Mail
Sub SendEmailNotification()
    Dim objOutlook As Object
    Dim objMail As Object
    
    Set objOutlook = CreateObject("Outlook.Application")
    Set objMail = objOutlook.CreateItem(0)
    
    ' E-Mail-Inhalt festlegen
    With objMail
        .Subject = "Sand nachbestellen!"
        .HTMLBody = "<p style=""font-size:40px; font-weight:bold; color:red;"">Achtung!</p>" & _
                    "<p>Die Anzahl der Sandsäcke ist auf unter 5 gefallen! Bitte nachbestellen.</p>"
        .To = "<E-Mail>" ' Empfänger-E-Mail-Adresse anpassen
        .Send ' E-Mail senden
    End With
    
    ' Objekte freigeben
    Set objMail = Nothing
    Set objOutlook = Nothing
End Sub

' >>> Python: 02_software/src/ramex/web/rohre.py: Nachbestell-Mail
Sub Nachbestellen()
    Call Sandbearbeitung
    
    If anzahl < 5 Then
        Debug.Print "anzahl: " & anzahl ' Wert von anzahl überprüfen (in der VBA-Entwicklungsumgebung sichtbar)
        Call SendEmailNotification
    End If
End Sub

' >>> Python: Anzeige im Browser
Sub UpdateLabelValue()
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    Dim dbPath As String
    
    ' Verbindung mit der Access-Datenbank herstellen
    Set wsp = DBEngine(0)
    dbPath = "C:\Users\DEN8278\OneDrive - ElringKlinger AG\Praxisarbeit\Bachelorarbeit\Bestandsführung\Bestandsführung_Test.accdb"
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    ' Datensatz für den Sandsack abfragen
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung = 'Sand'")
    
    If rs.RecordCount > 0 Then
        ' Wert des Labels mit dem Datenbankwert aktualisieren
        Sand.lbAnzahl.Caption = rs.Fields("Anzahl").Value
    End If
    
    rs.Close
    Set rs = Nothing
    db.Close
    Set db = Nothing
End Sub
