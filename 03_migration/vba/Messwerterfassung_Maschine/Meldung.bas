' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : Meldung
' Zweck       : Allgemeiner Hinweisdialog.
' Ersetzt durch: 02_software/src/ramex/messwerterfassung.py: MessFehler (Meldung im Browser)
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
    Unload Me
End Sub


Private Sub CommandButton2_Click()

Dim Teilenummer As String
Dim Auftragsnummer As String
Dim Maschine As String

Teilenummer = Tabelle6.Cells(3, 2).Value
Auftragsnummer = Tabelle6.Cells(4, 2).Value
Maschine = Tabelle6.Cells(5, 2).Value

Call DB_Messwerte_Anzeigen(Auftragsnummer, Teilenummer, Maschine, Me.ComboBox1.text)
  
End Sub
