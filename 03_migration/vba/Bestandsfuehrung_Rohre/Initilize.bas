' ====================================================================================================
' Altsystem   : Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)
' Modul       : Initilize
' Zweck       : Aufbau der Listen und Formulare, Bildschirmgrößen.
' Ersetzt durch: 02_software/src/ramex/web/templates/rohre*.html
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

'Diese Zeilen greifen auf das System des PC's zu. Das wird benötigt, um den Namen des Computers rauszubekommen und somit Einstellungen individuell anzupassen
#If VBA7 Then
    Private Declare PtrSafe Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
#Else
    Private Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
#End If

'Festlegen aller wichtigen Funktionen, wie ListView Überschriften oder Bildschirmgrößen, Inhalte der ComboBoxen,...

'Hier wird die ListView angepasst. Z.B. Spaltenbreite, Schriftgröße,...
Sub initilize1()

Startseite.lbWerkzeugkavität.Visible = False
Startseite.ComboBox1.Visible = False

With Startseite.ListView1
    .Gridlines = True
    .Font.Size = 12
    .Sorted = False
    .SortKey = 0
    .Sorted = True
End With

With Startseite.ComboBox1
    .AddItem "1x"
    .AddItem "4x"
    .AddItem "6x"
    .AddItem "10x"
    .AddItem "12x"
End With

With Startseite.cbWerkzeugart
    .AddItem "Rohr"
'    .AddItem "Kern"
'    .AddItem "Sand"
End With

End Sub

Sub HeaderListView()
    With Startseite.ListView1
        Dim columnWidth As Integer
        columnWidth = .Width / 13
        
        .ColumnHeaders.Clear
        
        Select Case Startseite.cbWerkzeugart.Value
            Case "Rohr"
                .ColumnHeaders.Add , , "Bezeichnung", columnWidth * 1
                .ColumnHeaders.Add , , "Eingangsdatum", columnWidth * 0.9
                .ColumnHeaders.Add , , "Zustand", columnWidth * 0.8
                .ColumnHeaders.Add , , "Ort", columnWidth * 1.2
                .ColumnHeaders.Add , , "Anzahl Sandstrahlungen", columnWidth * 0.75
                .ColumnHeaders.Add , , "Strahlungsdatum", columnWidth
                .ColumnHeaders.Add , , "Einbau", columnWidth
                .ColumnHeaders.Add , , "Ausbau", columnWidth
                .ColumnHeaders.Add , , "Produzierte Meter", columnWidth
                .ColumnHeaders.Add , , "Auftragsnummer", columnWidth
                .ColumnHeaders.Add , , "Material", columnWidth * 0.6
                .ColumnHeaders.Add , , "Bemerkung", columnWidth * 3

            Case "Sand"
                .ColumnHeaders.Add , , "Bezeichnung", columnWidth * 1.2
                .ColumnHeaders.Add , , "Anzahl Sandsäcke", columnWidth * 1.2
                .ColumnHeaders.Add , , "Gesamtgewicht", columnWidth * 1.2
                .ColumnHeaders.Add , , "Bemerkung", columnWidth * 3
                
            Case Else
                .ColumnHeaders.Add , , "Bezeichnung", columnWidth * 1
                .ColumnHeaders.Add , , "Eingangsdatum", columnWidth * 0.9
                .ColumnHeaders.Add , , "Zustand", columnWidth * 0.8
                .ColumnHeaders.Add , , "Ort", columnWidth * 1.2
                .ColumnHeaders.Add , , "Anzahl Sandstrahlungen", columnWidth * 0.75
                .ColumnHeaders.Add , , "Strahlungsdatum", columnWidth
                .ColumnHeaders.Add , , "Einbau", columnWidth
                .ColumnHeaders.Add , , "Ausbau", columnWidth
                .ColumnHeaders.Add , , "Produzierte Meter", columnWidth
                .ColumnHeaders.Add , , "Auftragsnummer", columnWidth
                .ColumnHeaders.Add , , "Material", columnWidth * 0.6
                .ColumnHeaders.Add , , "Bemerkung", columnWidth * 3
                            
        End Select
    End With
End Sub

'Hier wird das Label 3 von der Startseite definiert. Dieses kommt zum Vorschein, wenn nach dem Kardex gefiltert wird, um anzuzeigen, wie viel Platz noch im Tablar ist.
Sub UpdateLabel()
    With Startseite
        If .ListView1.ListItems.Count = 0 Then
            .Label3.Caption = "0"
        Else
            .Label3.Caption = .ListView1.ListItems.Count
        End If
        
        If Filter.obKardex.Value = True Then
            .Label4.Caption = 7 - .ListView1.ListItems.Count
        Else
            .Label4.Caption = "7"
        End If
    End With
End Sub

Sub Werkzeugmaße()
    With Neues_Werkzeug
    .ComboBox1.Clear
    
    ' Füge je nach Auswahl von ComboBox2 die entsprechenden Elemente zu ComboBox1 hinzu
    Select Case .ComboBox2.Value
        Case "1x"
            With .ComboBox1
                .AddItem "8"
                .AddItem "10"
                .AddItem "11"
                .AddItem "11,5"
                .AddItem "12,5"
                .AddItem "13"
                .AddItem "14"
                .AddItem "14,3"
                .AddItem "15"
                .AddItem "15,5"
                .AddItem "16,5"
                .AddItem "17"
                .AddItem "18"
                .AddItem "18,8"
                .AddItem "19"
                .AddItem "19,8"
                .AddItem "20"
                .AddItem "20,3"
                .AddItem "20,8"
                .AddItem "21,5"
                .AddItem "22"
                .AddItem "22,5"
                .AddItem "23"
                .AddItem "23,3"
                .AddItem "24"
                .AddItem "24,5"
                .AddItem "25"
                .AddItem "26"
                .AddItem "26,5"
                .AddItem "28"
                .AddItem "28,3"
                .AddItem "29"
                .AddItem "30"
                .AddItem "31,3"
                .AddItem "31,5"
                .AddItem "32"
                .AddItem "32,8"
                .AddItem "33"
                .AddItem "33,2"
                .AddItem "35"
                .AddItem "36"
                .AddItem "38"
                .AddItem "40"
                .AddItem "42"
                .AddItem "43"
                .AddItem "44"
                .AddItem "46"
                .AddItem "47"
                .AddItem "47,5"
                .AddItem "50"
                .AddItem "52"
                .AddItem "53,5"
                .AddItem "55"
                .AddItem "56"
                .AddItem "56,5"
                .AddItem "60"
                .AddItem "61"
                .AddItem "62"
                .AddItem "63"
            End With
            
        Case "4x"
            With .ComboBox1
                .AddItem "31,5x50x1200"
                .AddItem "35x50x1450"
                .AddItem "35,5x50x1200"
                .AddItem "36x50x1200"
            End With
            
        Case "6x"
            With .ComboBox1
                .AddItem "7x40x"
                .AddItem "7,8x40x"
                .AddItem "9,1x40x"
                .AddItem "10,3x40x"
                .AddItem "12x40x"
                .AddItem "12,8x40x"
                .AddItem "14,1x40x"
                .AddItem "14,3x40x"
                .AddItem "14,5x40x"
                .AddItem "15x40x"
                .AddItem "16x40x"
                .AddItem "18x40x"
                .AddItem "18,3x40x"
                .AddItem "19,3x40x"
                .AddItem "19,4x40x"
                .AddItem "20x40x"
                .AddItem "20,3x40x"
                .AddItem "20,5x40x"
                .AddItem "21x40x"
                .AddItem "21,5x40x"
                .AddItem "23,3x40x"
                .AddItem "23,6x40x"
                .AddItem "23,8x40x"
                .AddItem "26x40x"
                .AddItem "26,5x40x"
                .AddItem "26,8x40x"
            End With
            
        Case "10x"
            With .ComboBox1
                .AddItem "8x25x1160"
                .AddItem "9,7x28x1160"
                .AddItem "10x28x1160"
                .AddItem "12x28x1160"
                .AddItem "13x28x1160"
                .AddItem "15x28x1160"
                .AddItem "16x28x1160"
                .AddItem "17x28x1160"
            End With
        
        Case "12x"
            .ComboBox1.AddItem "8x22x1160"
            
        Case Else

    End Select
    End With
End Sub

'Hier werden die ComboBox vom Formular Bearbeiten beschrieben.
Sub Initilize_cbBearbeiten()
    
    With Bearbeiten.ComboBox1
        .Clear
 
        If Bearbeiten.Label6.Caption = "neu" Then
            If Bearbeiten.Label7.Caption = "0" Then
                .AddItem "Sandstrahlen & Einbauen"
                .AddItem "Einlagern"
                .AddItem "Sandstrahlen & Einlagern"
                .AddItem "Entsorgen"
            Else
                .AddItem "Einbauen"
                .AddItem "Sandstrahlen & Einbauen"
                .AddItem "Einlagern"
                .AddItem "Sandstrahlen & Einlagern"
                .AddItem "Entsorgen"
            End If
        ElseIf Bearbeiten.Label6.Caption = "gebraucht" Then
            .AddItem "Einbauen"
            .AddItem "Sandstrahlen & Einbauen"
            .AddItem "Einlagern"
            .AddItem "Sandstrahlen & Einlagern"
            .AddItem "Entsorgen"

        ElseIf Bearbeiten.Label6.Caption = "Bereit zum Sandstrahlen" Then
            .AddItem "Einbauen"
            .AddItem "Sandstrahlen & Einbauen"
            .AddItem "Einlagern"
            .AddItem "Sandstrahlen & Einlagern"
            .AddItem "Entsorgen"

        ElseIf Bearbeiten.Label6.Caption = "aktiv" Then
            .AddItem "Neuer Fertigungsauftrag"
            .AddItem "In anderen Extruder einbauen"
            .AddItem "Ausbauen"
            .AddItem "Entsorgen"

        End If
    
    End With
    
End Sub

'Wenn beim Bearbeiten "Einbauen" ausgewählt sind, sollen die TextBox und der dazugehörige Label sichtbar werden
Sub cbVisible()

    Bearbeiten.ComboBox2.Visible = False
    Bearbeiten.Label4.Visible = False
    
    Bearbeiten.tbAuftrag.Visible = False
    Bearbeiten.lbAuftrag.Visible = False
    
    Bearbeiten.lbMaterial.Visible = False
    Bearbeiten.tbMaterial.Visible = False
    
    If Bearbeiten.ComboBox1.Value = "Einbauen" Or Bearbeiten.ComboBox1.Value = "Sandstrahlen & Einbauen" Or Bearbeiten.ComboBox1.Value = "In anderen Extruder einbauen" Then
        Bearbeiten.ComboBox2.Visible = True
        Bearbeiten.Label4.Visible = True
        Bearbeiten.Label4.Caption = "Extruder"
        Bearbeiten.tbAuftrag.Visible = True
        Bearbeiten.lbAuftrag.Visible = True
        Bearbeiten.lbMaterial.Visible = True
        Bearbeiten.tbMaterial.Visible = True
        
        With Bearbeiten.ComboBox2
            .Clear
            .AddItem "01"
            .AddItem "02"
            .AddItem "03"
            .AddItem "04"
            .AddItem "05"
            .AddItem "06"
            .AddItem "07"
            .AddItem "08"
            .AddItem "09"
            .AddItem "10"
            .AddItem "11"
            .AddItem "12"
            .AddItem "13"
            .AddItem "14"
        End With
        
    End If
    
    If Bearbeiten.ComboBox1.Value = "Neuer Fertigungsauftrag" Then
        Bearbeiten.tbAuftrag.Visible = True
        Bearbeiten.lbAuftrag.Visible = True
        Bearbeiten.lbMaterial.Visible = True
        Bearbeiten.tbMaterial.Visible = True
    End If
    
    If Bearbeiten.ComboBox1.Value = "Entsorgen" Then
        Bearbeiten.ComboBox2.Visible = True
        Bearbeiten.Label4.Visible = True
        Bearbeiten.Label4.Caption = "Grund"
        
        With Bearbeiten.ComboBox2
            .Clear
            .AddItem "Hubrisse"
            .AddItem "Maßlich"
            .AddItem "Physikalische Kennwerte"
            .AddItem "Sonstiges"
        End With
        
    End If
    
End Sub

'Hier werden die ComboBoxen vom Formular Neues_Werkzeug beschrieben
Sub initilize2()
    
With Neues_Werkzeug.ComboBox2
    .AddItem "1x"
    .AddItem "4x"
    .AddItem "6x"
    .AddItem "10x"
    .AddItem "12x"
End With

With Neues_Werkzeug.ComboBox3
    .AddItem "1"
    .AddItem "2"
    .AddItem "3"
    .AddItem "4"
    .AddItem "5"
    .AddItem "6"
    .AddItem "7"
    .AddItem "8"
    .AddItem "9"
    .AddItem "10"
End With

End Sub

'Hier werden die ComboBoxen vom Filter beschrieben
Sub OptionButton2_10()

With Filter.cbMaße
    .Clear
    .AddItem "8x22x1160"
    .AddItem "8x25x1160"
    .AddItem "9,7x28x1160"
    .AddItem "10x28x1160"
    .AddItem "12x28x1160"
    .AddItem "13x28x1160"
    .AddItem "15x28x1160"
    .AddItem "16x28x1160"
    .AddItem "17x28x1160"
End With

With Filter.cbKardex
    .Clear
    .AddItem "Tablar 113"
    .AddItem "Tablar 114"
    .AddItem "Tablar 115"
    .AddItem "Tablar 116"
    .AddItem "Tablar 117"
    .AddItem "Tablar 118"
    .AddItem "Tablar 119"
    .AddItem "Tablar 120"
    .AddItem "Tablar 121"
End With



End Sub


'Hier wird die Größe vom Formular Startseite an den Bildschirm angepasst
Sub Bildschirmgröße2()
    Dim breite      As Integer
    Dim breite2     As Integer
    Dim höhe        As Integer
    Dim höhe2       As Integer
    Dim ftop        As Integer
    Dim fleft       As Integer
    Dim zoomfa      As Double
    Dim randabstand As Integer
    Dim controlWidth As Long
    Dim controlHeight As Long
' Computername abrufen
    Dim computerName As String
    computerName = Environ("COMPUTERNAME")
    
    ' Überprüfen, ob der Computername dem gewünschten Gerätenamen entspricht
    If StrComp(computerName, "BIETB0040", vbTextCompare) = 0 Then
        
        With Startseite
            breite = .Width
            höhe = .Height
            

            .ComboBox1.Left = 110
            .lbWerkzeugkavität.Left = 110
            
            controlWidth = breite * 0.14
            controlHeight = höhe * 0.07
            
'            .CommandButton1.Width = controlWidth
'            .CommandButton1.Height = controlHeight
'
'            .CommandButton2.Width = controlWidth
'            .CommandButton2.Height = controlHeight
'
'            .CommandButton4.Width = controlWidth
'            .CommandButton4.Height = controlHeight
'
'            .cmdVerbesserung.Width = controlWidth
'            .cmdVerbesserung.Height = controlHeight
'
'            .CommandButton3.Width = controlHeight
'            .CommandButton3.Height = controlHeight
            
'             ' Verringerten Abstand zwischen den Buttons festlegen
'            Dim buttonSpacing As Integer
'            buttonSpacing = 20 ' Hier kannst du den gewünschten Abstand einstellen
'
'            ' Position des ersten Buttons
'            .CommandButton1.Left = 270 ' Hier kannst du die gewünschte horizontale Position einstellen
'            .CommandButton1.Top = 25 ' Hier kannst du die gewünschte vertikale Position einstellen
'
'            ' Position des zweiten Buttons
'            .CommandButton2.Left = .CommandButton1.Left + .CommandButton1.Width + buttonSpacing
'            .CommandButton2.Top = .CommandButton1.Top
'
'            .CommandButton3.Left = .CommandButton2.Left + .CommandButton2.Width + buttonSpacing
'            .CommandButton3.Top = .CommandButton1.Top
            
            
            breite2 = Application.Width * 0.935
            höhe2 = Application.Height * 0.935
            ftop = Application.Top
            fleft = Application.Left
            
            randabstand = 0
        
            .StartUpPosition = 0
            .Left = fleft + randabstand
            .Top = ftop + randabstand
            .Width = breite2 - 2 * randabstand
            .Height = höhe2 - 2 * randabstand
        End With
    
    ElseIf StrComp(computerName, "BIENB0175", vbTextCompare) = 0 Then
        With Startseite
            breite = .Width
            höhe = .Height
            
            controlWidth = breite * 0.11
            controlHeight = höhe * 0.06
            
            .CommandButton1.Width = controlWidth
            .CommandButton1.Height = controlHeight

            .CommandButton2.Width = controlWidth
            .CommandButton2.Height = controlHeight

            .CommandButton4.Width = controlWidth
            .CommandButton4.Height = controlHeight
            
            .cmdVerbesserung.Width = controlWidth
            .cmdVerbesserung.Height = controlHeight
            
            .cmdHilfe.Width = controlHeight
            .cmdHilfe.Height = controlHeight
            
            .CommandButton3.Width = controlHeight
            .CommandButton3.Height = controlHeight

'            ' Position des ersten Buttons
            .CommandButton1.Left = 385 ' Hier kannst du die gewünschte horizontale Position einstellen
            .CommandButton1.Top = 12 ' Hier kannst du die gewünschte vertikale Position einstellen
'
            buttonSpacing = 5
'
'            ' Position des zweiten Buttons
            .CommandButton2.Left = .CommandButton1.Left
            .CommandButton2.Top = .CommandButton1.Top + .CommandButton1.Height + buttonSpacing

            .CommandButton4.Left = .CommandButton2.Left + .CommandButton2.Width + buttonSpacing * 2
            .CommandButton4.Top = .CommandButton1.Top
            
            .cmdVerbesserung.Left = .CommandButton2.Left + .CommandButton2.Width + buttonSpacing * 2
            .cmdVerbesserung.Top = .CommandButton1.Top + .CommandButton1.Height + buttonSpacing
            
            .cmdHilfe.Left = .CommandButton4.Left + .CommandButton2.Width + buttonSpacing * 5
            .cmdHilfe.Top = .CommandButton2.Top
            
            .CommandButton3.Left = .CommandButton4.Left + .CommandButton2.Width + buttonSpacing * 5
            .CommandButton3.Top = .CommandButton1.Top
            
            breite2 = Application.Width
            höhe2 = Application.Height
            ftop = Application.Top
            fleft = Application.Left
            
            randabstand = 0
        
            .StartUpPosition = 0
            .Left = fleft + randabstand
            .Top = ftop + randabstand
            .Width = breite2 - 2 * randabstand
            .Height = höhe2 - 2 * randabstand
        End With
    
    Else
        With Startseite
            breite = .Width
            höhe = .Height
            
            controlWidth = breite * 0.11
            controlHeight = höhe * 0.06
            
            .CommandButton1.Width = controlWidth
            .CommandButton1.Height = controlHeight

            .CommandButton2.Width = controlWidth
            .CommandButton2.Height = controlHeight

            .CommandButton4.Width = controlWidth
            .CommandButton4.Height = controlHeight
            
            .cmdVerbesserung.Width = controlWidth
            .cmdVerbesserung.Height = controlHeight
            
            .cmdHilfe.Width = controlHeight
            .cmdHilfe.Height = controlHeight
            
            .CommandButton3.Width = controlHeight
            .CommandButton3.Height = controlHeight
            
'           Position des ersten Buttons
            .CommandButton1.Left = 385 ' Hier kannst du die gewünschte horizontale Position einstellen
            .CommandButton1.Top = 12 ' Hier kannst du die gewünschte vertikale Position einstellen

            buttonSpacing = 5

'           Position des zweiten Buttons
            .CommandButton2.Left = .CommandButton1.Left
            .CommandButton2.Top = .CommandButton1.Top + .CommandButton1.Height + buttonSpacing

            .CommandButton4.Left = .CommandButton2.Left + .CommandButton2.Width + buttonSpacing * 2
            .CommandButton4.Top = .CommandButton1.Top
            
            .cmdVerbesserung.Left = .CommandButton2.Left + .CommandButton2.Width + buttonSpacing * 2
            .cmdVerbesserung.Top = .CommandButton1.Top + .CommandButton1.Height + buttonSpacing
            
            
            
            breite2 = Application.Width
            höhe2 = Application.Height
            ftop = Application.Top
            fleft = Application.Left
            
            randabstand = 0
        
            .StartUpPosition = 0
            .Left = fleft + randabstand
            .Top = ftop + randabstand
            .Width = breite2 - 2 * randabstand
            .Height = höhe2 - 2 * randabstand
        End With
    End If
End Sub

Sub Bildschirmgröße4()
    Dim breite As Integer
    Dim höhe As Integer

    ' Gewünschte Prozentsätze der Bildschirmgröße für das Formular
    Dim breitenProz As Double
    Dim höhenProz As Double
    
    ' Festlegen der Prozentsätze
    breitenProz = 0.95 ' 95% der Bildschirmbreite
    höhenProz = 0.6 ' 60% der Bildschirmhöhe

    ' Berechne die gewünschten Größen basierend auf den Prozentsätzen und der aktuellen Bildschirmgröße
    breite = Application.Width * breitenProz
    höhe = Application.Height * höhenProz

    ' Ändere die Größe und Position des Formulars
    With Bearbeiten
        .Width = breite
        .Height = höhe
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2 ' Formular horizontal zentrieren
        .Top = (Application.Height - .Height) / 2 ' Formular vertikal zentrieren
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
        .CommandButton1.Left = (Application.Width - .Width) * 1.3
    End With
End Sub


Sub BildschirmgrößeFilter()
    Dim breite As Integer
    Dim höhe As Integer

    ' Gewünschte Prozentsätze der Bildschirmgröße für das Formular
    Dim breitenProz As Double
    Dim höhenProz As Double
    
    ' Festlegen der Prozentsätze
    breitenProz = 0.3
    höhenProz = 0.45

    ' Berechne die gewünschten Größen basierend auf den Prozentsätzen und der aktuellen Bildschirmgröße
    breite = Application.Width * breitenProz
    höhe = Application.Height * höhenProz


    ' Ändere die Größe des Formulars
    With Filter
        .Width = 370
        .Height = 340
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
    
    With Sand
        .Width = breite * 1.1
        .Height = höhe * 0.9
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
    
    With Laufzeit
        .Width = 380
        .Height = 390
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
      
    With Passwort
        .Width = 390
        .Height = 240
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
    
    With Neues_Werkzeug
        .Width = 880
        .Height = 275
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With

    With Verbesserungsvorschlag
        .Width = breite * 1.6
        .Height = höhe * 1.1
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
    
    With Auswertung
        .Width = 890
        .Height = 580
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 3.5
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
    
    With AuswertungDetails
        breite = .Width
        höhe = .Height
        breite2 = Application.Width
        höhe2 = Application.Height
        ftop = Application.Top
        fleft = Application.Left
        
        randabstand = 0
    
        .StartUpPosition = 0
        .Left = fleft + randabstand
        .Top = ftop + randabstand
        .Width = breite2 - 2 * randabstand
        .Height = höhe2 - 2 * randabstand
        
        .ListView1.Width = AuswertungDetails.Width * 0.92
        .ListView1.Height = AuswertungDetails.Height * 0.85
    End With
    
    With Hilfe
        .Width = Application.Width
        .Height = Application.Height
        
        .MP1.Width = .Width * 0.985
        .MP1.Height = .Height * 0.95
        
        randabstand = 0
        ftop = Application.Top
        fleft = Application.Left
        
        .StartUpPosition = 0
        .Left = fleft + randabstand
        .Top = ftop + randabstand
        
        .ImageStartseite.Width = .MP1.Width * 0.985
        .ImageStartseite.Height = .MP1.Height * 0.9
        
        .ImageAnzeigen.Width = .MP1.Width * 0.985
        .ImageAnzeigen.Height = .MP1.Height * 0.9
        
    End With
End Sub

Sub BildschirmgrößeErweitert()
    Dim breite As Integer
    Dim höhe As Integer

    ' Gewünschte Prozentsätze der Bildschirmgröße für das Formular
    Dim breitenProz As Double
    Dim höhenProz As Double
    
    ' Festlegen der Prozentsätze
    breitenProz = 1
    höhenProz = 0.55

    ' Berechne die gewünschten Größen basierend auf den Prozentsätzen und der aktuellen Bildschirmgröße
    breite = Application.Width * breitenProz
    höhe = Application.Height * höhenProz

    ' Ändere die Größe des Formulars
    With Erweitert
        .Width = 830
        .Height = 560
        .StartUpPosition = 0
        .Left = (Application.Width - .Width) / 2
        .Top = (Application.Height - höhe) / 2
        .Zoom = 100 ' Setze den Zoom-Wert auf 100%
    End With
End Sub

Sub initilize_Auswertung1()
    With Auswertung.cbKavität
        .AddItem "1x"
        .AddItem "4x"
        .AddItem "6x"
        .AddItem "10x"
        .AddItem "12x"
    End With
      
    With Auswertung.cbSandstrahlung
        .AddItem "1"
        .AddItem "2"
        .AddItem "3"
        .AddItem "4"
        .AddItem "5"
    End With
    
    
    With Auswertung
        .lbMaterial.Visible = False
        .cbMaterial.Visible = False
        .checkAusreißer.Visible = False
        .lbInfo.Visible = False
        .cmdDetails.Visible = False
        .lbAnzahlDaten.Visible = False
        .cbSandstrahlung.Visible = False
        .lbSandstrahlung.Visible = False
        .lbGrund.Visible = False
        .cbGrund.Visible = False
        
        .cbSandstrahlung.Value = "1"
    End With
End Sub

Sub initilize_Auswertung2()
    
    With Auswertung
    .cbMaße.Clear
    
    ' Füge je nach Auswahl von ComboBox2 die entsprechenden Elemente zu ComboBox1 hinzu
    Select Case .cbKavität.Value
        Case "1x"
            With .cbMaße
                .AddItem "8"
                .AddItem "10"
                .AddItem "11"
                .AddItem "11,5"
                .AddItem "12,5"
                .AddItem "13"
                .AddItem "14"
                .AddItem "14,3"
                .AddItem "15"
                .AddItem "15,5"
                .AddItem "16,5"
                .AddItem "17"
                .AddItem "18"
                .AddItem "18,8"
                .AddItem "19"
                .AddItem "19,8"
                .AddItem "20"
                .AddItem "20,3"
                .AddItem "20,8"
                .AddItem "21,5"
                .AddItem "22"
                .AddItem "22,5"
                .AddItem "23"
                .AddItem "23,3"
                .AddItem "24"
                .AddItem "24,5"
                .AddItem "25"
                .AddItem "26"
                .AddItem "26,5"
                .AddItem "28"
                .AddItem "28,3"
                .AddItem "29"
                .AddItem "30"
                .AddItem "31,3"
                .AddItem "31,5"
                .AddItem "32"
                .AddItem "32,8"
                .AddItem "33"
                .AddItem "33,2"
                .AddItem "35"
                .AddItem "36"
                .AddItem "38"
                .AddItem "40"
                .AddItem "42"
                .AddItem "43"
                .AddItem "44"
                .AddItem "46"
                .AddItem "47"
                .AddItem "47,5"
                .AddItem "50"
                .AddItem "52"
                .AddItem "53,5"
                .AddItem "55"
                .AddItem "56"
                .AddItem "56,5"
                .AddItem "60"
                .AddItem "61"
                .AddItem "62"
                .AddItem "63"
            End With
            
        Case "4x"
            With .cbMaße
                .AddItem "31,5x50x1200"
                .AddItem "35x50x1450"
                .AddItem "35,5x50x1200"
                .AddItem "36x50x1200"
            End With
            
        Case "6x"
            With .cbMaße
                .AddItem "7x40x"
                .AddItem "7,8x40x"
                .AddItem "9,1x40x"
                .AddItem "10,3x40x"
                .AddItem "12x40x"
                .AddItem "12,8x40x"
                .AddItem "14,1x40x"
                .AddItem "14,3x40x"
                .AddItem "14,5x40x"
                .AddItem "15x40x"
                .AddItem "16x40x"
                .AddItem "18x40x"
                .AddItem "18,3x40x"
                .AddItem "19,3x40x"
                .AddItem "19,4x40x"
                .AddItem "20x40x"
                .AddItem "20,3x40x"
                .AddItem "20,5x40x"
                .AddItem "21x40x"
                .AddItem "21,5x40x"
                .AddItem "23,3x40x"
                .AddItem "23,6x40x"
                .AddItem "23,8x40x"
                .AddItem "26x40x"
                .AddItem "26,5x40x"
                .AddItem "26,8x40x"
            End With
            
        Case "10x"
            With .cbMaße
                .AddItem "8x25x1160"
                .AddItem "9,7x28x1160"
                .AddItem "10x28x1160"
                .AddItem "12x28x1160"
                .AddItem "13x28x1160"
                .AddItem "15x28x1160"
                .AddItem "16x28x1160"
                .AddItem "17x28x1160"
            End With
        
        Case "12x"
            .cbMaße.AddItem "8x22x1160"
            
        Case Else

    End Select
    End With
    
End Sub
