# Migration Excel/VBA → Python

Welche Excel-Datei, welches VBA-Modul und welche Prozedur durch welchen Teil der Python-Software ersetzt wird.

* **Kommentierter VBA-Code:** [`vba/`](vba/) – je Modul eine `.bas`-Datei. Oben steht ein Kopfblock (Zweck, Ersatz, Status), vor jeder übernommenen Prozedur eine Zeile `' >>> Python: …`.
* **Python-Code:** [`02_software/src/ramex/`](../02_software/src/ramex/). Die Module nennen im Kopfkommentar, welche VBA-Teile sie ersetzen, und begründen bewusste Abweichungen.
* **Original-Dateien** (`.xlsm`, `.accdb`) liegen nur lokal in `01_altsysteme/` und werden nicht hochgeladen (Firmendaten, Zugangsdaten im Klartext).

Status: **übernommen** = gleiche Logik in Python · **teilweise** = Kernlogik übernommen, Teile entfallen · **anders gelöst** = gleiches Ziel, andere Umsetzung (z. B. Webseite statt Dialog) · **entfällt** = nicht übernommen, Begründung in der Tabelle.

## Überblick

| Altsystem | Ersetzt durch | Bedienung neu |
|---|---|---|
| MaterialDataTransfer_18520.xlsm | `transfer.py`, `watcher.py`, `auswertung.py`, `kennwerte.py`, `db.py`, `benachrichtigung.py` | läuft automatisch (`python -m ramex watch`), Proben/Labels im Browser |
| MAIN_RAM.xlsm | `hallenplan.py`, `web/halle.py` | Hallenmonitor `/halle`, Detail `/halle/<Bereich>?anlage=EX…` |
| `<MaschNr>.xlsm` (100660, 17727 …) | `messwerterfassung.py`, `messplatz.py`, `web/messung.py` | `/messung/<Anlage>` |
| Bestandsfuehrung_Rohre.xlsm + .accdb | `rohre.py`, `web/rohre.py` | `/rohre`, Import `python -m ramex rohre-import` |
| Blatt „Settings“, Anlagenliste, Drucker | `stammdaten.py`, `web/admin.py`, `stammdaten.toml` | `/stammdaten` |
| – (neu) | `proben.py`, `labels.py` | Proben-ID (PID) und Labeldruck je Extruder |
| – (neu) | `prozessdaten.py`, `kurven.py` | Druck-/Temperaturkurven (später PM Quality Live) |

Die Datenbanken bleiben dieselben (EKTB_Materialdatenbank, EKTB_Leistungskennwerte, EKTB_SPC_Teilenummer, EKTB_Messwerte). Neue Tabellen tragen das Präfix `RX_`; das SQL-Skript steht in `02_software/sql/`.

## MaterialDataTransfer_18520.xlsm

Überträgt Zwick/TestXpert-Exportdateien (Flachzug, Ringzug, Rückstellverhalten, Moldflon, Schlauchzug) in die Materialdatenbank, prüft gegen die Spezifikation, setzt Status/Nestsperre und verschickt i.O./n.i.O.-Mails. Bedienung über Menü und Dialoge.

**Ersetzt durch:** transfer.py (Ablauf), watcher.py (automatischer Start), auswertung.py + kennwerte.py (Spezifikationsprüfung), db.py (Datenbank), benachrichtigung.py (Mails), proben.py + labels.py (Proben-ID und Labels)

VBA-Code: [`vba/MaterialDataTransfer_18520/`](vba/MaterialDataTransfer_18520/)

| Modul | Zweck | Ersetzt durch | Status |
|---|---|---|---|
| [`Globals`](vba/MaterialDataTransfer_18520/Globals.bas) | Konstanten: Servername, Verbindungszeichenfolge, Kugel-Kommentar. | config.py (ramex.toml, Passwörter nur als Umgebungsvariable) | übernommen |
| [`DieseArbeitsmappe`](vba/MaterialDataTransfer_18520/DieseArbeitsmappe.bas) | Startet beim Öffnen der Arbeitsmappe das Hauptmenü. | cli.py (`python -m ramex watch` bzw. `web`) | anders gelöst |
| [`modStartup`](vba/MaterialDataTransfer_18520/modStartup.bas) | Prüft Eingangsordner und erlaubt nur eine Exportdatei im Ordner. | watcher.py – jede Datei wird einzeln verarbeitet, die Ein-Datei-Regel entfällt | anders gelöst |
| [`modLogger`](vba/MaterialDataTransfer_18520/modLogger.bas) | Schreibt eine Logdatei. | Python-logging (log/ramex.log) + db.py: Repository.transfer_log() | übernommen |
| [`Hauptmenu`](vba/MaterialDataTransfer_18520/Hauptmenu.bas) | Menü mit Knöpfen für Transfer, Vorschau, Proben-ID, DSC usw. (passwortgeschützt). | Weboberfläche web/ (Navigation) und Befehle in cli.py | anders gelöst |
| [`Info`](vba/MaterialDataTransfer_18520/Info.bas) | Infofenster mit Version. | entfällt | entfällt / nicht übernommen |
| [`Vorschau`](vba/MaterialDataTransfer_18520/Vorschau.bas) | Dialog: Auswahl der Prüfart (FL / FL RI / FL RI RÜ / Moldflon / Schlauch) vor dem Transfer. | pruefplan.py: bestimme_ablauf() – die Prüfart kommt aus Teilenummer/Prüfauftrag, kein Dialog | anders gelöst |
| [`Zusatzinfo`](vba/MaterialDataTransfer_18520/Zusatzinfo.bas) | Dialog: welche Zusatzdaten geladen werden. | transfer.py – automatisch | anders gelöst |
| [`KugelAbfrage`](vba/MaterialDataTransfer_18520/KugelAbfrage.bas) | Dialog: Kugeleindruckhärte fehlt – Kommentar setzen oder abbrechen. | transfer.py + ramex.toml [transfer] kugel_fehlt / kugel_kundenforderung | übernommen |
| [`ProbenId`](vba/MaterialDataTransfer_18520/ProbenId.bas) | Dialog: neue Proben-ID vergeben bzw. prüfen. | proben.py: probe_anlegen(), db.py: Repository.naechste_pid() (SQL-Sequenz statt letzte ID + 1); Weboberfläche /anlage/<Anlage> | übernommen |
| [`Kennwerte`](vba/MaterialDataTransfer_18520/Kennwerte.bas) | Klassenmodul/Konstanten der Kennwerte. | kennwerte.py | übernommen |
| [`Datenexport`](vba/MaterialDataTransfer_18520/Datenexport.bas) | Hauptablauf eines Transfers. | transfer.py: TransferService.verarbeite() | übernommen |
| [`Spezification`](vba/MaterialDataTransfer_18520/Spezification.bas) | Spezifikationsprüfung je Prüfmethode und Auswertemethode M1/MN2–MN6/M7. | auswertung.py, kennwerte.py, pruefplan.py | übernommen |
| [`Tools`](vba/MaterialDataTransfer_18520/Tools.bas) | Hilfsfunktionen: Export lesen, Spalten/Kennwerte finden, Mails, DSC-Import, Vorschau. | zwick.py, kennwerte.py, benachrichtigung.py, db.py | übernommen |
| [`Database_tools`](vba/MaterialDataTransfer_18520/Database_tools.bas) | Alle Datenbankzugriffe der Materialdatenbank. | db.py: Repository | übernommen |

<details><summary>Prozeduren im Einzelnen</summary>

| Modul | Prozedur | Python |
|---|---|---|
| modStartup | `ApplicationStart` | watcher.py: Watcher.laufen() |
| modStartup | `FolderExists` | watcher.py: Watcher (Ordner aus ramex.toml [transfer.eingang]) |
| modStartup | `GetExcelFileCount` | entfällt – mehrere Dateien gleichzeitig sind erlaubt |
| modLogger | `WriteLog` | db.py: Repository.transfer_log() und logging |
| Datenexport | `DB_Datenexport` | transfer.py: TransferService.verarbeite() |
| Spezification | `SpezifikationsCheck` | auswertung.py: werte_aus() + pruefplan.py |
| Spezification | `MethodenAuswahl` | auswertung.py: pruefe_merkmal() |
| Spezification | `myTest` | entfällt (Testroutine) |
| Spezification | `get_Mittelwert_Spalte` | auswertung.py: waehle_kennwert() (KOMBI-Spalte) |
| Spezification | `NIOString` | auswertung.py: Auswertung.nio_text() |
| Tools | `GetDataClosedWB` | zwick.py: lese_export() |
| Tools | `HoleDaten` | zwick.py: lese_export() |
| Tools | `Zusatzinformation` | transfer.py (Kopfdaten aus 'Parameter serie') |
| Tools | `email_Entwicklung` | benachrichtigung.py: mail_spec_fehlt() |
| Tools | `email_senden_NIO` | benachrichtigung.py: mail_nio() |
| Tools | `email_senden_IO` | benachrichtigung.py: mail_io() |
| Tools | `Daten_Laden` | zwick.py: lese_export() |
| Tools | `Vorschau_Starten` | pruefplan.py: bestimme_ablauf() |
| Tools | `DSC_Import` | db.py: Repository.dsc_ablegen(), Befehl `python -m ramex dsc` |
| Tools | `checkHeadline` | zwick.py: ZwickExport.spalten_index() |
| Tools | `getNestspalte` | zwick.py: ZwickExport.nester() |
| Tools | `getSpalte` | kennwerte.py: kennwert_fuer_ueberschrift() |
| Tools | `getKennwerte` | kennwerte.py |
| Tools | `MesswerteVorhanden` | auswertung.py: fehlende_messwerte() |
| Tools | `MesswerteVorhandenLoop` | auswertung.py: fehlende_messwerte() |
| Tools | `getTablenameParameter` | kennwerte.py (Tabellen je Prüfmethode) |
| Database_tools | `DB_add_DSC_File` | db.py: Repository.dsc_ablegen() |
| Database_tools | `ReadFile` | db.py: Repository.dsc_ablegen() |
| Database_tools | `CHECK_ProbenID` | db.py: Repository.probe_kopf() / probe_existiert() |
| Database_tools | `nextFreePID` | db.py: Repository.naechste_pid() (SQL-Sequenz) |
| Database_tools | `Material_vorhanden` | db.py: Repository.material_spec() |
| Database_tools | `getMaterialSpec` | db.py: Repository.material_spec() |
| Database_tools | `getTeilenummerSpec` | db.py: Repository.teil_stamm() |
| Database_tools | `Teilenummer_vorhanden` | db.py: Repository.teil_stamm() |
| Database_tools | `DB_KOMBI_FL_RI_RÜ` | db.py: Repository.teil_spec_log() (Upsert) |
| Database_tools | `transmission` | db.py: Repository.fuege_messungen_ein() in einer Transaktion |
| Database_tools | `DB_ToleranzLog` | db.py: Repository.material_spec_log() / teil_spec_log() |
| Database_tools | `conBool` | auswertung.py: ist_wahr() |
| Database_tools | `Ringzug_vorhanden` | db.py: Repository.hat_ringzug() |
| Database_tools | `Rueckstell_vorhanden` | db.py: Repository.hat_rueck() |
| Database_tools | `getNestStatus` | db.py: Repository.gesperrte_nester() |

</details>

## MAIN_RAM.xlsm

Hallenplan der Insel 4 RAM: Extruder als Formen, Farbe = Messintervall-Status aus EKTB_Leistungskennwerte, Timer bis zur nächsten Messung, Maschinenstillstand. Klick öffnet die Maschinen-Excel.

**Ersetzt durch:** hallenplan.py (Status-Logik), web/halle.py + templates/halle.html (Hallenmonitor), templates/extruder.html (Detailansicht), stammdaten.py (Positionen, Intervalle)

VBA-Code: [`vba/MAIN_RAM/`](vba/MAIN_RAM/)

| Modul | Zweck | Ersetzt durch | Status |
|---|---|---|---|
| [`DieseArbeitsmappe`](vba/MAIN_RAM/DieseArbeitsmappe.bas) | Startet beim Öffnen Ansicht und Timer. | Webseite /halle | anders gelöst |
| [`Tools`](vba/MAIN_RAM/Tools.bas) | (leer) | – | entfällt / nicht übernommen |
| [`RefreshTimer`](vba/MAIN_RAM/RefreshTimer.bas) | Aktualisiert die Ansicht zyklisch per Application.OnTime. | web/templates/halle.html – Aktualisierung ohne Neuladen (ramex.toml [hallenplan] aktualisierung_sekunden) | übernommen |
| [`Maschinen`](vba/MAIN_RAM/Maschinen.bas) | Klick auf eine Maschinenform, Tooltip, ESP-Wechsel. | web/halle.py: Detailansicht /halle/<Bereich>?anlage=<EX> | übernommen |
| [`Maschinenstillstand`](vba/MAIN_RAM/Maschinenstillstand.bas) | Dialog: Stillstand je Maschine an-/abhaken. | anders gelöst: Stillstand wird aus den Prozessdaten erkannt (betrieb.py), der Werker erfasst nur den Grund (POST /halle/<Bereich>/stillstand, RX_StillstandGrund) | anders gelöst |
| [`Database`](vba/MAIN_RAM/Database.bas) | Lesen von ZeitArchiv/Data/RAMEX, Intervall je Teilenummer, Farb- und Timerlogik. | hallenplan.py | übernommen |

<details><summary>Prozeduren im Einzelnen</summary>

| Modul | Prozedur | Python |
|---|---|---|
| RefreshTimer | `RefreshViewTimer` | halle.html: setInterval/fetch |
| RefreshTimer | `StopTimer` | entfällt |
| Maschinen | `All_in_one` | web/halle.py: halle() – öffnet die Detailansicht statt der Excel-Datei |
| Maschinen | `Wechsel_ESP` | web/templates/extruder.html: „Messung erfassen“ (Grund der ESP in der Messung) |
| Maschinen | `tooltip` | templates/halle.html: title-Attribut der Kachel |
| Database | `LoadPartTimeSettings` | stammdaten.py: StammdatenRepo.intervalle() (früher Blatt Settings) |
| Database | `NormalizePartNumber` | hallenplan.py: normalisiere_teilenummer() |
| Database | `GetHoursLimit` | hallenplan.py: berechne_status() |
| Database | `GetRemainingHours` | hallenplan.py: berechne_status(), stunden_grenzen() |
| Database | `Ansicht_aktualisieren` | hallenplan.py: hallenstatus() + web/halle.py |
| Database | `DB_RAM_Stillstand` | hallenplan.py: LeistungskennwerteRepo.stillstaende() |
| Database | `DB_RAM_Stillstand_Update` | hallenplan.py: LeistungskennwerteRepo.setze_stillstand() |

</details>

## <Maschinennummer>.xlsm (z. B. 100660.xlsm, 17727.xlsm – der VBA-Code ist in allen Dateien identisch)

Zwischenprüfung an der Maschine: Auftrag laden, Messwerte eingeben, Toleranz-/Logikprüfung, Prozesssperre bei n.i.O. mit Freigabe, Übertragung nach EKTB_Messwerte und Zeitstempel nach EKTB_Leistungskennwerte, CPK-Auswertung, Mails.

**Ersetzt durch:** messwerterfassung.py (Logik + Datenbanken), messplatz.py (Ablauf), web/messung.py + templates/messung*.html (Eingabe im Browser)

VBA-Code: [`vba/Messwerterfassung_Maschine/`](vba/Messwerterfassung_Maschine/)

| Modul | Zweck | Ersetzt durch | Status |
|---|---|---|---|
| [`DieseArbeitsmappe`](vba/Messwerterfassung_Maschine/DieseArbeitsmappe.bas) | Beim Öffnen: Ansicht für Bediener sperren, Startdialog. | Webseite /messung/<Anlage> | anders gelöst |
| [`Starter`](vba/Messwerterfassung_Maschine/Starter.bas) | Prüfung der Eingaben und Datentransfer. | messplatz.py: MessService.bewerten() / uebertragen() | übernommen |
| [`DB_Schnittstelle`](vba/Messwerterfassung_Maschine/DB_Schnittstelle.bas) | Alle Zugriffe auf EKTB_Messwerte, EKTB_Leistungskennwerte, EKTB_SPC_Teilenummer. | messwerterfassung.py: SpcRepo, MesswerteRepo, LkMessRepo | übernommen |
| [`Tools`](vba/Messwerterfassung_Maschine/Tools.bas) | Hilfsfunktionen: Toleranz-/Logikprüfung, Auftragsende, Geräteimporte, Raster. | messwerterfassung.py, messplatz.py | teilweise übernommen |
| [`CPK_Auswertung`](vba/Messwerterfassung_Maschine/CPK_Auswertung.bas) | CPK-Berechnung und Diagramm. | messwerterfassung.py: cpk_berechnen(), web/messung.py: cpk_svg() | übernommen |
| [`Auftrag`](vba/Messwerterfassung_Maschine/Auftrag.bas) | Dialog: neuen Fertigungsauftrag laden bzw. beenden. | messplatz.py: auftrag_starten() / auftrag_beenden(), Webseite /messung/<Anlage>/auftrag | übernommen |
| [`Chargenerfassung`](vba/Messwerterfassung_Maschine/Chargenerfassung.bas) | Dialog: Charge zum Auftrag erfassen. | messplatz.py: auftrag_starten(charge=…) | übernommen |
| [`Freigabe`](vba/Messwerterfassung_Maschine/Freigabe.bas) | Dialog: Freigabe nach n.i.O. mit Maßnahme. | messplatz.py: Entscheidung (Freigabe auf der Prüfseite) | übernommen |
| [`Fehlermeldung`](vba/Messwerterfassung_Maschine/Fehlermeldung.bas) | Dialog: Toleranzverletzung – Prozesssperre ja/nein. | messplatz.py: Entscheidung | übernommen |
| [`Auswahl_Bemerkung`](vba/Messwerterfassung_Maschine/Auswahl_Bemerkung.bas) | Dialog: Grund der Erststückprüfung (ESP). | messplatz.py: Entscheidung.esp_kommentar, messwerterfassung.py: SpcRepo.kommentare_esp() | übernommen |
| [`Meldung`](vba/Messwerterfassung_Maschine/Meldung.bas) | Allgemeiner Hinweisdialog. | messwerterfassung.py: MessFehler (Meldung im Browser) | anders gelöst |
| [`Login`](vba/Messwerterfassung_Maschine/Login.bas) | Passwortdialog für Einstellungen. | web/admin.py – Passwort als Umgebungsvariable RAMEX_ADMIN_PASSWORT | anders gelöst |
| [`Einstellungen`](vba/Messwerterfassung_Maschine/Einstellungen.bas) | Einstellungen je Maschine (Kommentar ESP, Zeitstempel, LK senden …). | stammdaten.py: AnlageInfo.mw_* (Stammdaten im Browser) | übernommen |
| [`Email`](vba/Messwerterfassung_Maschine/Email.bas) | Mailversand per CDO/SMTP (n.i.O., Freigabe, RAM-Stundenleistung). | benachrichtigung.py: Mailer, messplatz.py | übernommen |
| [`SAP_Schnitestelle`](vba/Messwerterfassung_Maschine/SAP_Schnitestelle.bas) | SAP-RFC-Anbindung (Messdaten nach SAP). | nicht übernommen – wird im VBA nirgends aufgerufen | entfällt / nicht übernommen |
| [`TextImport`](vba/Messwerterfassung_Maschine/TextImport.bas) | Import von Messgeräte-Textdateien mit einfacher Formelauswertung. | nicht übernommen (für RAM-Ex nicht aktiv) | entfällt / nicht übernommen |
| [`AMD_Filter`](vba/Messwerterfassung_Maschine/AMD_Filter.bas) | Filter für AMD-Merkmale. | nicht übernommen (nicht RAM-Ex) | entfällt / nicht übernommen |
| [`Auswahlbox`](vba/Messwerterfassung_Maschine/Auswahlbox.bas) | Auswahlliste (Teilenummer). | web/templates/messung_auftrag.html (Auswahlliste im Browser) | anders gelöst |
| [`Datei_Auswahl`](vba/Messwerterfassung_Maschine/Datei_Auswahl.bas) | Dateiauswahl für Geräteimporte. | nicht übernommen | entfällt / nicht übernommen |
| [`Raster`](vba/Messwerterfassung_Maschine/Raster.bas) | Raster-Anzeige der Messwerte. | nicht übernommen | entfällt / nicht übernommen |
| [`CChar`](vba/Messwerterfassung_Maschine/CChar.bas) | Klassenmodul Merkmal (Name, Werte, Zelle). | messwerterfassung.py: Merkmal | übernommen |
| [`Tabelle1`](vba/Messwerterfassung_Maschine/Tabelle1.bas) | Eingabeblatt: Prüfung bei Änderung einer Zelle. | web/templates/messung.html + messwerterfassung.py: logik_check() | übernommen |

<details><summary>Prozeduren im Einzelnen</summary>

| Modul | Prozedur | Python |
|---|---|---|
| Starter | `start` | messplatz.py: MessService.bewerten(), messwerterfassung.py: Vorpruefung.pruefe() |
| Starter | `Datentransfer` | messplatz.py: MessService.uebertragen() |
| DB_Schnittstelle | `Mess_Daten_SQL` | messwerterfassung.py: MesswerteRepo.speichern() |
| DB_Schnittstelle | `DB_GET_CPK_Value` | messwerterfassung.py: MesswerteRepo.cpk_werte() |
| DB_Schnittstelle | `SAPErrorLog` | entfällt (SAP-RFC wird nicht verwendet) |
| DB_Schnittstelle | `DB_Teilenummer_laden` | messwerterfassung.py: SpcRepo.teileliste() |
| DB_Schnittstelle | `DB_Prozessfreigabe_TimeESP` | messwerterfassung.py: LkMessRepo.prozessstatus() / letzte_zeit() |
| DB_Schnittstelle | `DbNewAuftrag` | messwerterfassung.py: LkMessRepo.neuer_auftrag() |
| DB_Schnittstelle | `DbEmail` | messwerterfassung.py: LkMessRepo.email_nio() |
| DB_Schnittstelle | `DbTableUpdate` | messwerterfassung.py: LkMessRepo.neuer_auftrag() |
| DB_Schnittstelle | `DB_NeuerAuftrag` | messwerterfassung.py: LkMessRepo.neuer_auftrag() |
| DB_Schnittstelle | `DB_timestamp` | messwerterfassung.py: LkMessRepo.zeitstempel() |
| DB_Schnittstelle | `DB_NIO_Gesperrt` | messwerterfassung.py: LkMessRepo.nio_sperren() |
| DB_Schnittstelle | `DB_Nio_Bemerkung_Update` | messwerterfassung.py: LkMessRepo.nio_freigeben() |
| DB_Schnittstelle | `DB_update_LK` | messwerterfassung.py: LkMessRepo.cpk_senden() |
| DB_Schnittstelle | `DkStabnummer` | entfällt (Stabnummer, nicht RAM-Ex) |
| DB_Schnittstelle | `DB_FarbCharge` | entfällt (Farbmarkierung, nicht RAM-Ex) |
| DB_Schnittstelle | `DbGetFarbCharge` | entfällt (Farbmarkierung, nicht RAM-Ex) |
| DB_Schnittstelle | `DbGetTeiledaten` | messwerterfassung.py: SpcRepo.teiledaten() |
| DB_Schnittstelle | `DbGetKommentare` | messwerterfassung.py: SpcRepo.kommentare_esp() |
| DB_Schnittstelle | `DB_Messwerte_Anzeigen` | messwerterfassung.py: MesswerteRepo.verlauf() |
| DB_Schnittstelle | `DbGetArbeitsgangRAM` | messwerterfassung.py: SpcRepo.insel() |
| DB_Schnittstelle | `DbGetNIO_EMAIL` | messwerterfassung.py: LkMessRepo.email_nio() |
| Tools | `getSystemTausender` | entfällt (Python rechnet unabhängig von Ländereinstellungen) |
| Tools | `getSystemDezimal` | entfällt (Python rechnet unabhängig von Ländereinstellungen) |
| Tools | `Auftrag_Beenden_Alle` | messplatz.py: MessService.auftrag_beenden() |
| Tools | `checkRegionsSettings` | entfällt |
| Tools | `Stabnummer_anzeigen` | entfällt (nicht RAM-Ex) |
| Tools | `quadra_start` | nicht übernommen (Quadra-Geräteimport, für RAM-Ex nicht aktiv) |
| Tools | `quadra_end` | nicht übernommen (Quadra-Geräteimport, für RAM-Ex nicht aktiv) |
| Tools | `auftrag_anzeige` | web/templates/messung.html (Kopfbereich) |
| Tools | `Berechnung` | messwerterfassung.py: Merkmal (Formelfelder werden erkannt und gemeldet) |
| Tools | `AMD_berechnung` | nicht übernommen (AMD, nicht RAM-Ex) |
| Tools | `RWDR_ImportNextFreeLine` | nicht übernommen (RWDR-Geräteimport) |
| Tools | `TI_Pfadauswahl` | nicht übernommen (Textimport) |
| Tools | `KeyenceImport` | nicht übernommen (Keyence-Geräteimport) |
| Tools | `EntferneLeerz` | hallenplan.py: normalisiere_teilenummer() |
| Tools | `loginanzeigen` | web/admin.py (Anmeldung für Stammdaten) |
| Tools | `werte_löschen` | web/templates/messung.html (Formular leeren) |
| Tools | `Messung_ende` | messplatz.py: MessService.auftrag_beenden() |
| Tools | `ToleranzCheck` | messwerterfassung.py: Vorpruefung.pruefe() |
| Tools | `LogikCheck` | messwerterfassung.py: logik_check() |
| Tools | `ToleranzCheckFormatierung` | web/templates/messung.html (rote Felder bei Toleranzverletzung) |
| Tools | `DelBedingteFormatierung` | entfällt |
| Tools | `CHRDateiEinlesen` | nicht übernommen (Geräteimport) |
| Tools | `FindMekmalIndex` | messwerterfassung.py: merkmal_aus_text() |
| Tools | `teeee` | entfällt (Testroutine) |
| Tools | `jsjjws` | entfällt (Testroutine) |
| Tools | `raster_laden` | nicht übernommen (Raster-Anzeige) |
| CPK_Auswertung | `CPK_Werte_Berechnen` | messwerterfassung.py: cpk_berechnen() |
| CPK_Auswertung | `GetValuesAndSequence` | messwerterfassung.py: MesswerteRepo.cpk_werte() |
| CPK_Auswertung | `SaveChartAsImage` | web/messung.py: cpk_svg() (SVG statt Bilddatei) |
| CPK_Auswertung | `LoadImageToUserForm` | web/messung.py: cpk_svg() |
| Auftrag | `Auftrag_laden` | messplatz.py: MessService.auftrag_starten() |
| Email | `SendEMail` | benachrichtigung.py: Mailer.sende() |
| Email | `sendmail_RAM` | messplatz.py (Mail an ramex.toml ram_eg_empfaenger bei Eingriffsgrenze) |
| Email | `sendmail_NIO` | messplatz.py + LkMessRepo.email_nio() |
| Email | `sendmail_IO` | messplatz.py + LkMessRepo.email_freigabe() |

</details>

## Bestandsfuehrung_Rohre.xlsm (Oberfläche) + Bestandsfuehrung_Rohre.accdb (Daten)

Bestand der RAM-Ex-Rohrsätze: anlegen, einbauen/ausbauen, sandstrahlen, entsorgen, Meter je Satz, Kardex-Lagerplatz, Sandbestand mit Nachbestellmail, Auswertungen/Diagramme, Verbesserungsvorschläge.

**Ersetzt durch:** rohre.py (Logik, Ereignis-Historie, Access-Import), web/rohre.py + templates/rohr*.html (Oberfläche), API POST /api/rohre/meter (später PM Quality Live)

VBA-Code: [`vba/Bestandsfuehrung_Rohre/`](vba/Bestandsfuehrung_Rohre/)

| Modul | Zweck | Ersetzt durch | Status |
|---|---|---|---|
| [`DieseArbeitsmappe`](vba/Bestandsfuehrung_Rohre/DieseArbeitsmappe.bas) | Startet die Startseite. | Webseite /rohre | anders gelöst |
| [`UserForm`](vba/Bestandsfuehrung_Rohre/UserForm.bas) | Öffnet die Startseite. | Webseite /rohre | anders gelöst |
| [`Startseite`](vba/Bestandsfuehrung_Rohre/Startseite.bas) | Liste aller Sätze mit Filter, Doppelklick zum Bearbeiten. | web/rohre.py: GET /rohre | übernommen |
| [`Initilize`](vba/Bestandsfuehrung_Rohre/Initilize.bas) | Aufbau der Listen und Formulare, Bildschirmgrößen. | web/templates/rohre*.html | anders gelöst |
| [`Database`](vba/Bestandsfuehrung_Rohre/Database.bas) | Liest die Access-Tabelle in die Liste. | rohre.py: RohrRepo.saetze() | übernommen |
| [`Doppelklick`](vba/Bestandsfuehrung_Rohre/Doppelklick.bas) | Öffnet den Bearbeiten-Dialog. | web/rohre.py: GET /rohre/<Satz> | anders gelöst |
| [`Filter`](vba/Bestandsfuehrung_Rohre/Filter.bas) | Filterdialog (aktiv, Kardex, verworfen, Maße). | web/rohre.py: GET /rohre?zustand=… | übernommen |
| [`anlegen`](vba/Bestandsfuehrung_Rohre/anlegen.bas) | Neue Sätze anlegen, nächste freie Nummer. | rohre.py: RohrRepo.anlegen() | übernommen |
| [`Neues_Werkzeug`](vba/Bestandsfuehrung_Rohre/Neues_Werkzeug.bas) | Dialog: neuen Satz/Rohrtyp anlegen. | web/rohre.py: GET/POST /rohre/neu | übernommen |
| [`Bearbeiten`](vba/Bestandsfuehrung_Rohre/Bearbeiten.bas) | Dialog: Aktion für einen Satz (einbauen, ausbauen, strahlen, entsorgen …). | rohre.py: RohrRepo.aktion(), web/rohre.py: POST /rohre/<Satz>/aktion | übernommen |
| [`Fertigungsauftrag`](vba/Bestandsfuehrung_Rohre/Fertigungsauftrag.bas) | Ausbau am Auftragsende, weiter verwenden. | rohre.py: RohrRepo.aktion('ausbauen' …) | übernommen |
| [`FAEnde`](vba/Bestandsfuehrung_Rohre/FAEnde.bas) | Dialog am Auftragsende. | rohre.py: RohrRepo.aktion() | übernommen |
| [`Laufzeit`](vba/Bestandsfuehrung_Rohre/Laufzeit.bas) | Ziffernblock: produzierte Meter eingeben. | rohre.py: RohrRepo.aktion('meter' …) / meter_fuer_anlage() | übernommen |
| [`produzierte_Meter`](vba/Bestandsfuehrung_Rohre/produzierte_Meter.bas) | Meter in Access schreiben. | rohre.py: RohrRepo.meter_fuer_anlage() – auch per API für PM Quality Live | übernommen |
| [`Sand`](vba/Bestandsfuehrung_Rohre/Sand.bas) | Dialog: Anzahl Sandsäcke ändern. | rohre.py: RohrRepo.artikel_buchen() | übernommen |
| [`Sandbearbeitung`](vba/Bestandsfuehrung_Rohre/Sandbearbeitung.bas) | Sandbestand buchen, Nachbestellmail unter Mindestbestand. | rohre.py: artikel_buchen(), web/rohre.py (Mail an ramex.toml [mail.empfaenger] nachbestellen) | übernommen |
| [`Passwort`](vba/Bestandsfuehrung_Rohre/Passwort.bas) | Passwortdialog für erweiterte Bearbeitung. | rohre.py: RohrRepo.korrektur() – protokolliert, Passwort nur als Umgebungsvariable | anders gelöst |
| [`Erweitert`](vba/Bestandsfuehrung_Rohre/Erweitert.bas) | Dialog: erweiterte Bearbeitung (Felder direkt ändern). | rohre.py: RohrRepo.korrektur() | übernommen |
| [`erweiterte_Bearbeitung`](vba/Bestandsfuehrung_Rohre/erweiterte_Bearbeitung.bas) | Schreibt die erweiterte Bearbeitung nach Access. | rohre.py: RohrRepo.korrektur() | übernommen |
| [`Update`](vba/Bestandsfuehrung_Rohre/Update.bas) | Schreibt Aktionen nach Access, feste Kardex-Fächer je Maß. | rohre.py: RohrRepo.aktion(), standard_tablar() | übernommen |
| [`Auswertung`](vba/Bestandsfuehrung_Rohre/Auswertung.bas) | Auswertungsdialog: Standzeiten je Material/Grund/Kavität. | rohre.py: RohrRepo.auswertung(), web/rohre.py: GET /rohre/auswertung | übernommen |
| [`AuswertungDetails`](vba/Bestandsfuehrung_Rohre/AuswertungDetails.bas) | Detailfenster der Auswertung. | web/rohre.py: GET /rohre/auswertung | anders gelöst |
| [`Chart`](vba/Bestandsfuehrung_Rohre/Chart.bas) | Diagramme der Auswertung. | web/templates/rohre_auswertung.html | teilweise übernommen |
| [`Hilfe`](vba/Bestandsfuehrung_Rohre/Hilfe.bas) | Hilfetext. | Hinweise direkt in der Weboberfläche | anders gelöst |
| [`StartVerbesserung`](vba/Bestandsfuehrung_Rohre/StartVerbesserung.bas) | Verbesserungsvorschläge: Liste/Einreichen. | nicht übernommen | entfällt / nicht übernommen |
| [`Verbesserungsvorschlag`](vba/Bestandsfuehrung_Rohre/Verbesserungsvorschlag.bas) | Verbesserungsvorschlag erfassen und mailen. | nicht übernommen | entfällt / nicht übernommen |
| [`Verbesserung_anlegen`](vba/Bestandsfuehrung_Rohre/Verbesserung_anlegen.bas) | Verbesserungsvorschlag speichern. | nicht übernommen | entfällt / nicht übernommen |
| [`Verbesserung_Bearbeitung`](vba/Bestandsfuehrung_Rohre/Verbesserung_Bearbeitung.bas) | Verbesserungsvorschläge bearbeiten. | nicht übernommen | entfällt / nicht übernommen |
| [`BearbeitungVerbesserung`](vba/Bestandsfuehrung_Rohre/BearbeitungVerbesserung.bas) | Dialog: Verbesserungsvorschlag bearbeiten. | nicht übernommen | entfällt / nicht übernommen |

<details><summary>Prozeduren im Einzelnen</summary>

| Modul | Prozedur | Python |
|---|---|---|
| Database | `load_list` | rohre.py: RohrRepo.saetze() |
| anlegen | `Database_write` | rohre.py: RohrRepo.anlegen() |
| anlegen | `IsInArray` | entfällt |
| produzierte_Meter | `produzierte_Meter` | rohre.py: RohrRepo.meter_fuer_anlage() |
| Sandbearbeitung | `Sandbearbeitung` | rohre.py: RohrRepo.artikel_buchen() |
| Sandbearbeitung | `SendEmailNotification` | web/rohre.py: Nachbestell-Mail |
| Sandbearbeitung | `Nachbestellen` | web/rohre.py: Nachbestell-Mail |
| Sandbearbeitung | `UpdateLabelValue` | Anzeige im Browser |
| erweiterte_Bearbeitung | `erweiterte_Bearbeitung` | rohre.py: RohrRepo.korrektur() |
| Update | `update_access` | rohre.py: RohrRepo.aktion() + standard_tablar() (Kardex-Fach jetzt Stammdatum) |
| Chart | `Chartanzeige` | web/templates/rohre_auswertung.html |
| Chart | `Datenimport` | rohre.py: RohrRepo.auswertung() |

</details>

## Bewusste Abweichungen vom VBA

Die fachliche Logik ist 1:1 übernommen (gleiche Tabellen, gleiche Auswertemethoden M1/MN2–MN6/M7, gleiche Statuswerte, gleiche Stundenzählung wie `DateDiff("h")`). Geändert wurde, wo das VBA fehlerhaft oder unsicher war – jeweils im Python-Code an der Stelle kommentiert:

* **SQL:** gebundene Parameter statt zusammengesetzter SQL-Strings; ein Transfer = eine Transaktion (`db.py`).
* **Proben-ID:** SQL-Sequenz statt „letzte ID + 1“ – keine Doppelvergabe bei parallelem Zugriff (`db.py`).
* **Exportordner:** jede Datei wird einzeln verarbeitet, die Regel „nur eine Datei im Ordner“ entfällt (`watcher.py`).
* **Keine Dialoge im Transfer:** Prüfart, Kugel-Kommentar usw. kommen aus Teilenummer, Prüfauftrag und `ramex.toml` (`transfer.py`).
* **Nestgröße:** aus der Datei ermittelt statt fest „3 Proben je Nest“ (`auswertung.py`).
* **M1/M7 im Nest-Modus:** sperren die Messreihe; im VBA blieb der Status fälschlich „Frei“ (`auswertung.py`).
* **n.i.O.-Text:** nennt nur die n.i.O.-Merkmale, nicht alle geprüften (`auswertung.py`).
* **KOMBI FL+RI ohne RÜ:** Spezifikations-Log wird angelegt; im VBA lief das UPDATE ins Leere (`db.py`).
* **Rohr-Historie:** jede Aktion als Ereignis; im VBA überschrieb „Ausbauen“ die Ausbau-Liste (`rohre.py`).
* **Mails:** SMTP statt Outlook-Automation – läuft ohne angemeldeten Benutzer (`benachrichtigung.py`).
* **Passwörter:** nie im Code, nur als Umgebungsvariable (`RAMEX_ADMIN_PASSWORT`, `RAMEX_SMTP_PASSWORT`, `RAMEX_API_KEY`).

## Nicht übernommen

* SAP-RFC-Schnittstelle der Maschinen-Excel – wird im VBA nirgends aufgerufen.
* Geräteimporte (Textimport, Keyence, Quadra, RWDR), AMD-Filter, Raster-Anzeige, Stabnummer/Farbmarkierung – für RAM-Ex nicht aktiv.
* Verbesserungsvorschläge in der Bestandsführung – bei Bedarf als eigene Funktion nachrüsten.

## Zum Code in `vba/`

* Exportiert mit `olevba` aus den Original-Dateien. Die Maschinen-Excel `100660.xlsm` und `17727.xlsm` enthalten identischen Code und stehen deshalb einmal unter `Messwerterfassung_Maschine/`.
* Zugangsdaten (Datenbank-, SMTP-, FTP-, SAP-Benutzer und Passwörter, Menüpasswörter), Servernamen, E-Mail-Adressen und Personennamen sind durch `<entfernt>`, `<E-Mail>` bzw. `<Name>` ersetzt.
* **Wichtig:** Diese Zugangsdaten standen jahrelang im Klartext in Dateien auf dem Netzlaufwerk. Sie sollten von der IT geändert werden, sobald die Altsysteme abgeschaltet sind.
* Dateien sind UTF-8 – zum Lesen gedacht, nicht zum Wiedereinspielen in Excel.
