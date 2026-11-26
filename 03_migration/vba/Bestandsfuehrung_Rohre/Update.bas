' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Update
' Zweck       : Schreibt Aktionen nach Access, feste Kardex-Fächer je Maß.
' Ersetzt durch: 02_software/src/ramex/rohre.py: RohrRepo.aktion(), standard_tablar()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Modul für die UserForm "Bearbeiten"

' >>> Python: 02_software/src/ramex/rohre.py: RohrRepo.aktion() + standard_tablar() (Kardex-Fach jetzt Stammdatum)
Sub update_access()
    'Verbinung mit der Access Datenbank
    Dim db As DAO.Database, rs As DAO.Recordset, wsp As DAO.Workspace
    
    Set wsp = DBEngine(0)
    
    dbPath = "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
    
    Set db = wsp.OpenDatabase(dbPath, False, False, "MS Access")
    
    Set rs = db.OpenRecordset("SELECT * FROM Tabelle1 WHERE Bezeichnung ='" & Bearbeiten.Label3.Caption & "'")
    

    'Hier werden die Kardex Tablare für die einzelnen Werkzeuge definiert
    Dim Fach As String

    If Bearbeiten.Label3.Caption Like "8*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "114"
    ElseIf Bearbeiten.Label3.Caption Like "9,7*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "115"
    ElseIf Bearbeiten.Label3.Caption Like "10*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "116"
    ElseIf Bearbeiten.Label3.Caption Like "12*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "117"
    ElseIf Bearbeiten.Label3.Caption Like "13*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "118"
    ElseIf Bearbeiten.Label3.Caption Like "15*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "119"
    ElseIf Bearbeiten.Label3.Caption Like "16*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "120"
    ElseIf Bearbeiten.Label3.Caption Like "17*" And Bearbeiten.Label3.Caption Like "*10x*" Then
        Fach = "121"
        
    ElseIf Bearbeiten.Label3.Caption Like "8*" And Bearbeiten.Label3.Caption Like "*12x*" And rs.Fields("Satz") < 6 Then
        Fach = "114"
    ElseIf Bearbeiten.Label3.Caption Like "8*" And Bearbeiten.Label3.Caption Like "*12x*" And rs.Fields("Satz") > 5 Then
        Fach = "113"
    End If

    

    
'Bearbeiten der Datenbank in Abhängigkeit der ComboBox
    With rs
        .Edit
        .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Value
        .Update
        
        If Bearbeiten.ComboBox1.Value = "Einbauen" Then
            .Edit
            
            If IsNull(.Fields("Sand").Value) Then
                MsgBox "Das Werkzeug muss zunächst gesandstrahlt werden!", vbCritical
            Else
            
                If IsNull(.Fields("Einbau").Value) Then
                    .Fields("Einbau").Value = Date
                Else
                    .Fields("Einbau").Value = .Fields("Einbau").Value & " & " & Date
                End If
                
                .Fields("Ort").Value = "Extruder " & Bearbeiten.ComboBox2.Value
                .Fields("Zustand").Value = "aktiv"
                .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
                
                If Trim(Bearbeiten.tbAuftrag.Text) <> "" Then
                    If IsNull(.Fields("Auftragsnummer").Value) Then
                        .Fields("Auftragsnummer").Value = Bearbeiten.tbAuftrag.Text
                    Else
                        .Fields("Auftragsnummer").Value = .Fields("Auftragsnummer").Value & " & " & Bearbeiten.tbAuftrag.Text
                    End If
                End If
                
                If Trim(Bearbeiten.tbMaterial.Text) <> "" Then
                    If IsNull(.Fields("Material").Value) Then
                        .Fields("Material").Value = Bearbeiten.tbMaterial.Text
                    Else
                        .Fields("Material").Value = .Fields("Material").Value & " & " & Bearbeiten.tbMaterial.Text
                    End If
                End If
    
                MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " befindet sich im: Extruder " & Bearbeiten.ComboBox2.Value, vbInformation
                Unload Bearbeiten
                
            End If
            .Update


        ElseIf Bearbeiten.ComboBox1.Value = "Sandstrahlen & Einbauen" Then
            .Edit
            
            .Fields("Sand").Value = .Fields("Sand").Value + 1
            
            If IsNull(.Fields("Einbau").Value) Then
                .Fields("Einbau").Value = Date
            Else
                .Fields("Einbau").Value = .Fields("Einbau").Value & " & " & Date
            End If
            
            If IsNull(.Fields("StrahlungsDatum").Value) Then
                .Fields("StrahlungsDatum").Value = Date
            Else
                .Fields("StrahlungsDatum").Value = .Fields("StrahlungsDatum").Value & " & " & Date
            End If
            
            .Fields("Ort").Value = "Extruder " & Bearbeiten.ComboBox2.Value
            .Fields("Zustand").Value = "aktiv"
            .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
            
            If Trim(Bearbeiten.tbAuftrag.Text) <> "" Then
                If IsNull(.Fields("Auftragsnummer").Value) Then
                    .Fields("Auftragsnummer").Value = Bearbeiten.tbAuftrag.Text
                Else
                    .Fields("Auftragsnummer").Value = .Fields("Auftragsnummer").Value & " & " & Bearbeiten.tbAuftrag.Text
                End If
            End If
            
            If Trim(Bearbeiten.tbMaterial.Text) <> "" Then
                If IsNull(.Fields("Material").Value) Then
                    .Fields("Material").Value = Bearbeiten.tbMaterial.Text
                Else
                    .Fields("Material").Value = .Fields("Material").Value & " & " & Bearbeiten.tbMaterial.Text
                End If
            End If

            MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " befindet sich im: Extruder " & Bearbeiten.ComboBox2.Value, vbInformation
            Unload Bearbeiten

            .Update
    
            
        ElseIf Bearbeiten.ComboBox1.Value = "Neuer Fertigungsauftrag" Then
            .Edit
            
            If .Fields("Zustand").Value = "entsorgt" Then
                MsgBox "Fehler: Das Werkzeug wurde bereits entsorgt!", vbCritical

            ElseIf Not .Fields("Ort").Value Like "Extruder*" Then
                MsgBox "Fehler: Das Werkzeug befindet sich in keinem Extruder!", vbCritical
            Else
            
                If Trim(Bearbeiten.tbAuftrag.Text) <> "" Then
                    If IsNull(.Fields("Auftragsnummer").Value) Then
                        .Fields("Auftragsnummer").Value = Bearbeiten.tbAuftrag.Text
                    Else
                        .Fields("Auftragsnummer").Value = .Fields("Auftragsnummer").Value & " & " & Bearbeiten.tbAuftrag.Text
                    End If
                End If
                
                If Trim(Bearbeiten.tbMaterial.Text) <> "" Then
                    If IsNull(.Fields("Material").Value) Then
                        .Fields("Material").Value = Bearbeiten.tbMaterial.Text
                    Else
                        .Fields("Material").Value = .Fields("Material").Value & " & " & Bearbeiten.tbMaterial.Text
                    End If
                End If
            .Update

            
                Unload Bearbeiten
                Laufzeit.Show
            End If
            
            
        ElseIf Bearbeiten.ComboBox1.Value = "In anderen Extruder einbauen" Then
            .Edit
            
            .Fields("Ort").Value = "Extruder " & Bearbeiten.ComboBox2.Value
            .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
            
            If Trim(Bearbeiten.tbAuftrag.Text) <> "" Then
                If IsNull(.Fields("Auftragsnummer").Value) Then
                    .Fields("Auftragsnummer").Value = Bearbeiten.tbAuftrag.Text
                Else
                    .Fields("Auftragsnummer").Value = .Fields("Auftragsnummer").Value & " & " & Bearbeiten.tbAuftrag.Text
                End If
            End If
            
            If Trim(Bearbeiten.tbMaterial.Text) <> "" Then
                If IsNull(.Fields("Material").Value) Then
                    .Fields("Material").Value = Bearbeiten.tbMaterial.Text
                Else
                    .Fields("Material").Value = .Fields("Material").Value & " & " & Bearbeiten.tbMaterial.Text
                End If
            End If
            
            .Update
            
            Unload Bearbeiten
            Laufzeit.Show
                       
                       
        ElseIf Bearbeiten.ComboBox1.Value = "Ausbauen" Then
            .Edit
            
            If IsNull(.Fields("Ausbau").Value) Then
                .Fields("Ausbau").Value = Date
            Else
                .Fields("Ausbau").Value = .Fields("Einbau").Value & " & " & Date
            End If
            
            .Fields("Ort").Value = "Ramex"
            .Fields("Zustand") = "Bereit zum Sandstrahlen"
            
            .Update
            Unload Bearbeiten
            Laufzeit.Show


        ElseIf Bearbeiten.ComboBox1.Value = "Sandstrahlen & Einlagern" Then
            .Edit
            If .Fields("Zustand").Value = "entsorgt" Then
                MsgBox "Fehler: Das Werkzeug wurde bereits entsorgt!", vbCritical

            ElseIf .Fields("Ort").Value Like "Extruder*" Then
                MsgBox "Fehler: Das Werkzeug muss znächst ausgebaut werden!", vbCritical

            Else
                .Fields("Sand").Value = .Fields("Sand").Value + 1
                .Fields("Ort").Value = "Kardex Tablar " & Fach
                .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
                
                If IsNull(.Fields("StrahlungsDatum").Value) Then
                    .Fields("StrahlungsDatum").Value = Date
                Else
                    .Fields("StrahlungsDatum").Value = .Fields("StrahlungsDatum").Value & " & " & Date
                End If
                                
                MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " wurde gestrahlt. Bitte in Kardex Tablar " & Fach & " einlagern. ", vbInformation
                If .Fields("Sand").Value > 1 Then
                    .Fields("Zustand").Value = "gebraucht"
                Else
                    .Fields("Zustand").Value = "neu"
                End If
                Unload Bearbeiten
                .Update
            End If
            
            
        ElseIf Bearbeiten.ComboBox1.Value = "Einlagern" Then
            .Edit
            If .Fields("Zustand").Value = "entsorgt" Then
                MsgBox "Fehler: Das Werkzeug wurde bereits entsorgt!", vbCritical

            ElseIf .Fields("Ort").Value Like "Kardex*" Then
                MsgBox "Fehler: Das Werkzeug befindet sich bereits im Kardex!", vbCritical

            Else
                .Fields("Ort").Value = "Kardex Tablar " & Fach
                .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
                MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " wurde im Kardex Tablar " & Fach & " eingelagert.", vbInformation
                Unload Bearbeiten
            End If
            .Update
                
        ElseIf Bearbeiten.ComboBox1.Value = "Entsorgen" Then
            If .Fields("Zustand").Value = "aktiv" Then
                Laufzeit.Show
            Else
                .Edit
                .Fields("Ort").Value = "-"
                .Fields("Zustand").Value = "entsorgt"
                
                If IsNull(.Fields("Ausbau").Value) Then
                    .Fields("Ausbau").Value = Date
                Else
                    .Fields("Ausbau").Value = .Fields("Einbau").Value & " & " & Date
                End If
                
                .Fields("Bezeichnung").Value = .Fields("Bezeichnung").Value & "-e"
                .Fields("Bemerkung").Value = Bearbeiten.TextBox1.Text
                .Fields("Entsorgungsgrund").Value = Bearbeiten.ComboBox2.Value
                .Fields("Entsorgungsdatum").Value = Date
                MsgBox "Update erfolgreich. Das Werkzeug " & Bearbeiten.Label3 & " befindet sich im: " & Startseite.ListView1.selectedItem.SubItems(3), vbInformation
                Unload Bearbeiten
                .Update
            End If
        End If
        
        Unload Bearbeiten
        
    End With
    
    wsp.Close
    
    
Set wsp = Nothing
Set db = Nothing
Set rs = Nothing
    
End Sub
