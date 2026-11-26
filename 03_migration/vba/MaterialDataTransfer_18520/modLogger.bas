' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : modLogger
' Zweck       : Schreibt eine Logdatei.
' Ersetzt durch: Python-logging (log/ramex.log) + 02_software/src/ramex/db.py: Repository.transfer_log()
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit

Private Const LOG_FOLDER_NAME As String = "LOG"
Private Const LOG_FILE_PREFIX As String = "Zwick_Log_"


'==========================================================
' Schreibt einen Eintrag in die Logdatei
'
' Beispiel:
' WriteLog "INFO", "Programm gestartet"
' WriteLog "ERROR", "Mehrere Exportdateien gefunden"
'==========================================================
' >>> Python: 02_software/src/ramex/db.py: Repository.transfer_log() und logging
Public Sub WriteLog(ByVal LogLevel As String, _
                    ByVal LogMessage As String)

    Dim LogFolder As String
    Dim LogFile As String
    Dim FileNumber As Integer
    Dim LogLine As String

    On Error GoTo ErrorHandler

    '------------------------------------------------------
    ' Logordner festlegen
    '------------------------------------------------------
    LogFolder = ExcelExportPath & LOG_FOLDER_NAME & "\"

    '------------------------------------------------------
    ' Logordner anlegen, falls noch nicht vorhanden
    '------------------------------------------------------
    If Dir(LogFolder, vbDirectory) = vbNullString Then
        MkDir LogFolder
    End If

    '------------------------------------------------------
    ' Eine Logdatei pro Jahr
    ' Beispiel:
    ' Zwick_Log_2026.txt
    '------------------------------------------------------
    LogFile = LogFolder & _
              LOG_FILE_PREFIX & _
              Format$(Date, "yyyy") & _
              ".txt"

    '------------------------------------------------------
    ' Logzeile erstellen
    '------------------------------------------------------
    LogLine = _
        Format$(Now, "dd.mm.yyyy hh:nn:ss") & _
        " | " & _
        UCase$(Trim$(LogLevel)) & _
        " | " & _
        LogMessage

    '------------------------------------------------------
    ' Datei öffnen und Eintrag anhängen
    '------------------------------------------------------
    FileNumber = FreeFile

    Open LogFile For Append As #FileNumber

    Print #FileNumber, LogLine

    Close #FileNumber

    Exit Sub


ErrorHandler:

    'Falls der Logger selbst einen Fehler verursacht,
    'keine weitere Log-Funktion aufrufen!
    
    On Error Resume Next

    If FileNumber > 0 Then
        Close #FileNumber
    End If

    Debug.Print _
        "Fehler im Logger: " & _
        Err.Number & " - " & _
        Err.Description

End Sub
