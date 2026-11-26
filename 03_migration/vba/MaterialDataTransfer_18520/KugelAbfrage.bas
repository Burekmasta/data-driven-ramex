' ====================================================================================================
' Altsystem   : MaterialDataTransfer_18520.xlsm
' Modul       : KugelAbfrage
' Zweck       : Dialog: Kugeleindruckhärte fehlt – Kommentar setzen oder abbrechen.
' Ersetzt durch: 02_software/src/ramex/transfer.py + ramex.toml [transfer] kugel_fehlt / kugel_kundenforderung
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Private Sub CommandButton1_Click()
'Abbruch
KugelKommentar = False

Unload Me

End Sub

Private Sub CommandButton2_Click()

If Me.OptionButton1.Value = False Then
    MsgBox "Um die Übertragung fortzusetzen müssen Sie ein Kommentar auswählen.", vbInformation
    Exit Sub
End If

KugelKommentar = True

Unload Me

End Sub
