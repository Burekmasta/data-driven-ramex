' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : Zusatzinfo
' Zweck       : Dialog: welche Zusatzdaten geladen werden.
' Ersetzt durch: 02_software/src/ramex/transfer.py – automatisch
' Status      : anders gelöst
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
Unload Me
Call Tools.Daten_Laden(CheckBox1.Value, CheckBox2.Value, CheckBox3.Value)
End Sub
