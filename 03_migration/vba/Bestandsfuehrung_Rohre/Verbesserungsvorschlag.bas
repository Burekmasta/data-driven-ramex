' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Verbesserungsvorschlag
' Zweck       : Verbesserungsvorschlag erfassen und mailen.
' Ersetzt durch: nicht übernommen
' Status      : entfällt / nicht übernommen
' Übersicht   : 03_migration/README.md
' Bereinigt   : 2 Stelle(n) mit Zugangsdaten/personenbezogenen Daten durch <entfernt>, <E-Mail>, <Name> ersetzt.
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
    Dim db As DAO.Database
    Dim strSQL As String
    Dim hyperlink As String
    Dim hyperlinkText As String

    ' Dateipfad der Access-Datenbank angeben
    Dim dbPath As String
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Verbesserungsvorschläge\Verbesserungsvorschläge.accdb" ' Ersetzen Sie dies durch den Pfad zu Ihrer Access-Datenbank

    ' Verbindung zur Access-Datenbank herstellen
    Set db = OpenDatabase(dbPath)

    ' SQL-Anweisung zum Einfügen der Daten in Tabelle1
    strSQL = "INSERT INTO Tabelle1 (Potenzial, Prio, Status, Datum, Thema) VALUES ('" & TextBox1.Value & "', '" & GetOptionButtonCaption() & "', '0', '" & Date & "', '" & TextBox2.Value & "')"

    ' SQL-Anweisung ausführen
    db.Execute strSQL

    ' Verbindung zur Datenbank NICHT schließen

    ' Speicher freigeben
    Set db = Nothing

    Unload Verbesserungsvorschlag
    MsgBox "Danke für Deinen Vorschlag. Weiter so! :)", vbInformation

    Dim objOutlook As Object
    Dim objMail As Object

    Set objOutlook = CreateObject("Outlook.Application")
    Set objMail = objOutlook.CreateItem(0)

    Thema = TextBox2.Value
    hyperlink = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.xlsm"
    hyperlinkText = "Bestandsführung"

    ' E-Mail-Inhalt festlegen
    With objMail
        .Subject = "Verbesserungsvorschlag Bestandsführung"
        .HTMLBody = "<p style=""font-size:40px; font-weight:bold; color:red;"">Hinweis!</p>" & _
                    "<p>Es wurde ein neuer Verbesserungsvorschlag eingereicht.</p>" & _
                    "<p style=""font-weight:bold"">Thema: </p><p>" & Thema & "</p>" & _
                    "Datei öffnen: <a href='" & hyperlink & "'>" & hyperlinkText & "</a>"
        .To = "<E-Mail>" ' Empfänger-E-Mail-Adresse anpassen
        .CC = "<E-Mail>"
        .Send ' E-Mail senden
    End With

    ' Objekte freigeben
    Set objMail = Nothing
    Set objOutlook = Nothing
End Sub

Function GetOptionButtonCaption() As String
    If OptionButton1.Value Then
        GetOptionButtonCaption = "1"
    ElseIf OptionButton2.Value Then
        GetOptionButtonCaption = "2"
    ElseIf OptionButton3.Value Then
        GetOptionButtonCaption = "3"
    Else
        GetOptionButtonCaption = ""
    End If
End Function

Private Sub UserForm_Initialize()
    Call Initilize.BildschirmgrößeFilter
End Sub
