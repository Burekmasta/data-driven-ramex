' ====================================================================================================
' Altsystem   : <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)
' Modul       : CChar
' Zweck       : Klassenmodul Merkmal (Name, Werte, Zelle).
' Ersetzt durch: 02_software/src/ramex/messwerterfassung.py: Merkmal
' Status      : übernommen
' Übersicht   : 03_migration/README.md
' Hinweis     : Nur zur Dokumentation – exportiert aus der Excel-Datei, nicht zum Wiedereinspielen gedacht.
' ====================================================================================================

Option Explicit
Private m_keyword As String
Private m_Name As String
Private m_Values As New Collection
Private m_cell As String
Property Get Keyword() As String
    Keyword = m_keyword
End Property
Property Let Keyword(k As String)
    m_keyword = k
End Property
Property Get Name() As String
    Name = m_Name
End Property
Property Let Name(n As String)
    m_Name = n
End Property
Property Get values()
    Set values = m_Values
End Property
Property Set values(v As Collection)
    Set m_Values = v
End Property
Property Get Cell() As String
    Cell = m_cell
End Property
Property Let Cell(c As String)
    m_cell = c
End Property
