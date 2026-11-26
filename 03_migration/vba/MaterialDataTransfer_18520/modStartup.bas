' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : modStartup
' Zweck       : Prüft Eingangsordner und erlaubt nur eine Exportdatei im Ordner.
' Ersetzt durch: 02_software/src/ramex/watcher.py – jede Datei wird einzeln verarbeitet, die Ein-Datei-Regel entfällt
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

' >>> Python: 02_software/src/ramex/watcher.py: Watcher.laufen()
Public Sub ApplicationStart()

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = "Zwick-Datenübertragung wird initialisiert..."

    'Exportordner prüfen
    If Not FolderExists(ExcelExportPath) Then

        MsgBox "Der Zwick-Exportordner ist nicht erreichbar:" & vbCrLf & vbCrLf & _
               ExcelExportPath, _
               vbCritical, _
               "Zwick Datenübertragung"

        GoTo CleanExit
    End If

    'Anzahl der Excel-Exportdateien prüfen
    Dim fileCount As Long
    Dim exportFile As String

    fileCount = GetExcelFileCount(ExcelExportPath, exportFile)

    Select Case fileCount

        Case 0
            'Keine Datei vorhanden.
            'Excel kann normal gestartet werden.
            
            Application.StatusBar = "Keine Zwick-Exportdatei vorhanden."

        Case 1
            'Genau eine Datei vorhanden -> alles OK
            
            Application.StatusBar = "Zwick-Exportdatei gefunden: " & exportFile

            'Später hier:
            'Call ImportZwickExport(ExcelExportPath & exportFile)

        Case Else
            'Mehrere Dateien -> automatischen Import verhindern
            
            MsgBox _
                "Im Zwick-Exportordner befinden sich " & fileCount & _
                " Excel-Dateien." & vbCrLf & vbCrLf & _
                "Für die automatische Verarbeitung darf nur eine " & _
                "Exportdatei vorhanden sein." & vbCrLf & vbCrLf & _
                "Die Dateien müssen manuell geprüft bzw. übertragen werden." & _
                vbCrLf & vbCrLf & _
                "Ordner:" & vbCrLf & ExcelExportPath, _
                vbCritical, _
                "Mehrere Zwick-Exportdateien vorhanden"

            GoTo CleanExit

    End Select

CleanExit:

    Application.StatusBar = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    Exit Sub

ErrorHandler:

    MsgBox _
        "Fehler beim Start der Zwick-Datenübertragung." & vbCrLf & vbCrLf & _
        "Fehler " & Err.Number & ":" & vbCrLf & _
        Err.Description, _
        vbCritical, _
        "Zwick Datenübertragung"

    Resume CleanExit

End Sub


' >>> Python: 02_software/src/ramex/watcher.py: Watcher (Ordner aus ramex.toml [transfer.eingang])
Private Function FolderExists(ByVal folderPath As String) As Boolean

    On Error GoTo ErrorHandler

    FolderExists = (Len(Dir(folderPath, vbDirectory)) > 0)

    Exit Function

ErrorHandler:
    FolderExists = False

End Function


' >>> Python: entfällt – mehrere Dateien gleichzeitig sind erlaubt
Private Function GetExcelFileCount( _
    ByVal folderPath As String, _
    ByRef foundFileName As String) As Long

    Dim fileName As String
    Dim fileCount As Long

    foundFileName = vbNullString
    fileCount = 0

    'XLSX-Dateien
    fileName = Dir(folderPath & "*.xlsx")

    Do While Len(fileName) > 0

        'Temporäre Excel-Dateien ignorieren
        If Left$(fileName, 2) <> "~$" Then
            fileCount = fileCount + 1
            foundFileName = fileName
        End If

        fileName = Dir()

    Loop

    'XLS-Dateien
    fileName = Dir(folderPath & "*.xls")

    Do While Len(fileName) > 0

        If Left$(fileName, 2) <> "~$" Then
            fileCount = fileCount + 1
            foundFileName = fileName
        End If

        fileName = Dir()

    Loop

    GetExcelFileCount = fileCount

End Function
