# Data-driven RAM-Extrusion (Masterarbeit)

Ziel: Messwerte aus Labor und Produktion eindeutig verknüpfen (Proben-ID), Prüfungen planen und verfolgen,
Werkzeuge (Rohrsätze) mit Standzeit führen – als ein System statt vieler Excel-/Access-Dateien.

## Ordner

| Ordner | Inhalt |
|---|---|
| `01_altsysteme/` | Die bisherigen Excel-/Access-Werkzeuge als Referenz (nicht mehr bearbeiten) |
| `01_altsysteme/01_materialdatentransfer/` | Laborübertragung Zwick → MSSQL (`MaterialDataTransfer_18520.xlsm`) + Anleitung/Ablaufdiagramm in `doku/` |
| `01_altsysteme/02_hallenplan_main_ram/` | Hallenplan Insel 4 RAM mit Messintervall-Status (`MAIN_RAM.xlsm`) |
| `01_altsysteme/03_messwerterfassung_maschinen/` | Messwerterfassung je Maschine – Dateiname = Maschinennummer (100660 = EX14, 17727 = EX10); **nicht umbenennen**, das VBA liest die Maschinennummer aus dem Dateinamen |
| `01_altsysteme/04_bestandsfuehrung_rohre/` | Bestandsführung der Rohrsätze (Access-Datenbank + Excel-Oberfläche) |
| `01_altsysteme/_archiv/` | Original-Downloads |
| `02_software/` | Das neue Python-System (Code, Tests, SQL-Skript, Beispielkonfiguration) – Details in `02_software/README.md` |
| `03_migration/` | Welche Excel-Datei / welches VBA-Modul durch welchen Python-Code ersetzt wird – Übersicht in [`03_migration/README.md`](03_migration/README.md), kommentierter und bereinigter VBA-Code in `03_migration/vba/` |

## Demo starten

Windows (nach `02_software\installieren.bat`): `demo-starten.bat` · macOS: `./demo-starten.sh`

Danach http://localhost:8765/halle öffnen. Stammdaten-Passwort in der Demo: `demo`.

## Auf den Firmen-PC und an die Firmendatenbank

Schritt für Schritt in [`02_software/INBETRIEBNAHME.md`](02_software/INBETRIEBNAHME.md): Python-Umgebung (pip),
ODBC-Treiber, `ramex db-check` (prüft die Datenbanken nur lesend), neue Tabellen anlegen, Access-Daten nach MSSQL
übernehmen, starten, GitHub.

**Frontend:** Weboberfläche im Browser (auch iPad). Python braucht nur der Rechner, auf dem RAMEX läuft.

## Altsystem → neues System

| Altsystem | Im neuen System |
|---|---|
| MaterialDataTransfer.xlsm | Ordnerüberwachung + Transfer (`ramex watch`), Proben-ID und Labels (`/anlage/…`) |
| MAIN_RAM.xlsm | Hallenplan `/halle` |
| 100660.xlsm, 17727.xlsm, … | Messwerterfassung `/messung/EX14` |
| Bestandsfuehrung_Rohre.xlsm/.accdb | Rohrsätze `/rohre` |
