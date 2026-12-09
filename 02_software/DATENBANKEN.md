# Datenbanken von RAMEX

Kurzfassung: **Es braucht keine neue Datenbank.** RAMEX arbeitet mit den vier Datenbanken weiter, die es heute
schon gibt. Neu sind nur **24 Tabellen, 1 Sequenz und 2 Sichten** (dazu 2 Archivtabellen aus `rohre-import`), alle mit dem Präfix `RX_` und alle in der
**Materialdatenbank** (zuerst in `EKTB_Materialdatenbank_TEST_MR`). An den bestehenden Tabellen ändert sich nichts:
keine neuen Spalten, keine gelöschten Spalten, gleiche Schreibweise der Werte wie im VBA. DataViewer, Excel-Reste
und Power BI laufen also unverändert weiter.

| Datenbank | Gibt es schon? | Was RAMEX dort macht | Rechte für das RAMEX-Konto |
|---|---|---|---|
| `EKTB_Materialdatenbank` (Test: `_TEST_MR`) | ja | liest Spezifikationen, schreibt Zwick-Messungen wie bisher; **neue RX_-Tabellen** | lesen, schreiben, einmalig Tabellen anlegen |
| `EKTB_Leistungskennwerte` | ja | Hallenplan liest Messintervalle; Messwerterfassung schreibt Auftrag, CPK, Zeitstempel, n.i.O. | lesen, schreiben |
| `EKTB_SPC_Teilenummer` | ja | Messwerterfassung liest Merkmale und Grenzen je Teilenummer | nur lesen |
| `EKTB_Messwerte` | ja | Messwerterfassung schreibt die Einzelmesswerte | lesen, schreiben |

Rechte als SQL für den DBA (Konto anpassen, **zuerst nur auf der Testdatenbank**):

```sql
USE EKTB_Materialdatenbank_TEST_MR;
ALTER ROLE db_datareader ADD MEMBER [DOMÄNE\konto];
ALTER ROLE db_datawriter ADD MEMBER [DOMÄNE\konto];
ALTER ROLE db_ddladmin  ADD MEMBER [DOMÄNE\konto];   -- nur für ramex db-init; danach wieder entziehen
-- EKTB_Leistungskennwerte, EKTB_Messwerte: db_datareader + db_datawriter
-- EKTB_SPC_Teilenummer: db_datareader
```

Statt `db_ddladmin` kann der DBA auch selbst `sql/001_rx_tabellen.sql` ausführen (gleicher Inhalt wie
`ramex db-init`).

> Achtung Testbetrieb: Für Leistungskennwerte, SPC und Messwerte gibt es (soweit bekannt) keine Testdatenbank.
> Die Messwerterfassung schreibt dort in die **echten** Tabellen, die auch die Excel-Messwerterfassung benutzt.
> Hallenplan und Proben/Labels/Zwick-Transfer betrifft das nicht.

---

## 1. Bestehende Tabellen (nichts anlegen, nur Rechte)

Die Spaltenlisten sind die, die der Code benutzt; `ramex.bat db-check` prüft genau diese.

### EKTB_Materialdatenbank

| Tabelle | RAMEX liest | RAMEX schreibt | Benutzte Spalten |
|---|---|---|---|
| `Messungen_Material` | Kopfdaten einer PID, höchste PID, gesperrte Nester | **INSERT** neue Flachzug-/Schlauchzug-Messungen, **UPDATE** `STATUS` (frei / gesperrt / n.i.O.) | Kopf* + `MATERIAL`, `VERFAHREN`, `STATUS`, `NEST`, `NESTLFDNR` + Kennwert-Spalten |
| `Messungen_Ring` | ob Ringzug vorhanden | **INSERT** Ringzug | Kopf* + `PRUEFMETHODE`, `NEST`, `NESTLFDNR` + Kennwerte |
| `Messungen_Rueck` | ob Rückstellung vorhanden | **INSERT** Rückstellverhalten | Kopf* + `PRUEFMETHODE` + Kennwerte |
| `Stamm_Material` | Grenzwerte je Material + Verfahren | – (Pflege weiter wie bisher) | `MATERIAL`, `PROCESS`, je Kennwert `X`, `XMIN`, `XMAX`, `XSINGLEMIN`, Kombi-Flags |
| `Stamm_Teilenummer` | Ring-/Rückstellgrenzen je Teil | – | `Teilenummer`, `KOMBI_FL_RI_RÜ`, Ring-/Rück-Grenzen |
| `MaterialSpecLog` | – | **INSERT** Grenzwerte zum Prüfzeitpunkt | `PROBEID`, `DATUM`, Material-Grenzen, Kombi-Flags |
| `TeilenummerSpecLog` | – | **INSERT/UPDATE** Grenzwerte Ring/Rück | `PROBEID`, `Datum_Ring`, `Datum_Rueck`, Ring-/Rück-Grenzen |
| `DSC` | – | **INSERT** DSC-Dateien | `PROBEID`, `fileName`, `DSCFile`, `Datum` |

\*Kopf = `ID, PROBEID, DATUM, TEILENUMMER, AUFTRAG, CHARGE, PRUFER, MASCHINE, PRUEFKOERPER, BEMERKUNG, PROBENANNAHME`

Kennwerte mit Grenzwerten: Material `DICHTE, ZUGFESTIGKEIT_QUER/_LAENGS, BRUCHDEHNUNG_QUER/_LAENGS, KUGELDRUCK, SHORE,
STRECKSPANNUNG, STRECKDEHNUNG, EMODUL, BRUCHSPANNUNG_MOLDFLON, BRUCHDEHNUNG_MOLDFLON`; Ring `ZUGFESTIGKEIT_RINGE,
BRUCHDEHNUNG_RINGE, BRUCHSPANNUNG_RINGE, DEHNUNG_BEI_ZUGFESTIGKEIT_RINGE, ZUGSPANNUNG_RINGE_50PROZENT`; Rückstellung
`FORCE4S`. Kombi-Flags: `KOMBI_SM_SB_QUER, KOMBI_EM_EB_QUER, KOMBI_SM_SB_LAENGS, KOMBI_EM_EB_LAENGS`.

### EKTB_Leistungskennwerte

| Tabelle | RAMEX liest | RAMEX schreibt | Benutzte Spalten |
|---|---|---|---|
| `ZeitArchiv` | letzte Messung je Maschine (Hallenplan, Messintervall) | **INSERT** Zeitstempel nach jeder Messung | `ID, Maschine, Auftrag, Teilenummer, NIO, PPlan, Datum` |
| `Data` | Abteilung je Auftrag (Hallenplan) | **UPDATE/INSERT** laufender Auftrag und CPK je Maschine | `Maschine, Auftrag, Teilenummer, Charge, Abteilung, UpdateTime, CPK_1 … CPK_30` |
| `NioArchiv` | Prozess gesperrt? | **INSERT** n.i.O.-Sperre, **UPDATE** Freigabe | `ID, Auftrag, Teilenummer, Maschine, Kommentar, Datum, Massnahme, Status, Datum_Massnahme` |
| `Settings` | Mail-Empfänger n.i.O. je Insel | – | `id, EMAIL_NIO_INSEL1 … 4` |
| `EmailTable` | Mail-Empfänger Freigabe | – | `ID, EmailTo` |
| `RAMEX` | Stillstand-Schalter je Maschine | **UPDATE** `Stillstand` (Schalter im Hallenplan) | `Maschine, Stillstand` |

### EKTB_SPC_Teilenummer (nur lesen)

| Tabelle | Wofür | Benutzte Spalten |
|---|---|---|
| `Data` | Merkmale, Grenzen, Intervalle je Teilenummer | `Teilenummer, Arbeitsgang, Prüfart, Insel` und weitere **über die Spaltenposition** wie im VBA (db-check zeigt die Reihenfolge) |
| `Kommentare` | Auswahlliste ESP-Grund | `KommentESP` |

### EKTB_Messwerte

| Tabelle | RAMEX liest | RAMEX schreibt | Benutzte Spalten |
|---|---|---|---|
| `Messwerte` | Verlauf, Werte für CPK | **INSERT** je Messwert eine Zeile | `ID, Auftrag, SAP_Merkmal, SAP_Vorgang, Datum, Teilenummer, Maschine, Charge, Messwert, KommentarESP, KommentarZeit, Messfolge, Messreihe` |

---

## 2. Neue Tabellen in der Materialdatenbank

Hier liegt alles, was im Altsystem in Excel-Blättern, in der Access-Datei oder fest im VBA stand.
Anlegen mit `ramex.bat db-init` oder `sql/001_rx_tabellen.sql` (dort mit allen Datentypen).

### Stammdaten (gepflegt im Browser unter „Stammdaten“, Erstbefüllung `stammdaten-import`)

| Tabelle | Ersetzt | Inhalt | Wichtige Spalten |
|---|---|---|---|
| `RX_Abteilung` | – | Abteilungen | `ID, NAME, AKTIV` |
| `RX_Bereich` | – | Bereiche/Inseln mit Labeldrucker und Abteilungsname in Leistungskennwerte | `ID, ABTEILUNG_ID, NAME, DRUCKER_ID, LK_ABTEILUNG, AKTIV` |
| `RX_Anlage` | MAIN_RAM Hallenplan, Excel `<MaschNr>.xlsm` | Maschinen: Kürzel, Name, Maschinen-/SAP-Nr., Position im Hallenplan, Ersatz-Prüfungen (nur falls das Material in `Stamm_Material` fehlt), Einstellungen der Messwerterfassung | `KEY, NAME, BEREICH_ID, MASCHINENNR, SAP_NR, BEMERKUNG, ARBEITSPLATZ, WERKZEUGE, PRUEFUNGEN, LABELS_PRO_PRUEFUNG, DRUCKER_ID, POS_X, POS_Y, MW_KOMMENTAR_ESP, MW_ZEITSTEMPEL, MW_GEMEINSAME_ZEIT, MW_LK_SENDEN, MW_INSEL, AKTIV` |
| `RX_Teil` | MAIN_RAM „Settings“ (Intervalle) | Teilenummern mit Material, Verfahren, Prüfintervall | `TEILENUMMER, BEZEICHNUNG, MATERIAL, VERFAHREN, BEREICH_ID, PRUEF_INTERVALL_H, KUNDE, EXTRUDER, WERKZEUG, ROHRE, STUNDENLEISTUNG, STANGENLAENGE_M, AKTIV` |
| `RX_Drucker` | VBA (fester Drucker) | Labeldrucker (Zebra im Netz oder Datei) | `ID, NAME, ART, HOST, PORT, ORDNER, BREITE_MM, HOEHE_MM, DPI, STANDORT, AKTIV` |

### Proben und Prüfungen (Labor)

| Tabelle | Ersetzt | Inhalt | Wichtige Spalten |
|---|---|---|---|
| `RX_ProbeID_Seq` (Sequenz) | „letzte PID + 1“ im Excel | vergibt Proben-IDs ohne Doppelvergabe. **Startwert über der höchsten vorhandenen PID** (zuletzt P1013028) | – |
| `RX_Probe` | MaterialDataTransfer | eine Zeile je Probe/PID mit Anlage, Teil, Charge, Status | `PROBEID, ERSTELLT_AM, ERSTELLT_VON, QUELLE, ANLAGE, TEILENUMMER, MATERIAL, VERFAHREN, CHARGE, AUFTRAG, STATUS` |
| `RX_Pruefauftrag` | – (neu) | welche Prüfungen je Probe offen/erledigt sind. Angelegt aus den Grenzwerten in `Stamm_Material` (je Prüfgerät: Flachzug, Dichte, Shore, Kugeldruck) plus Ring/Rück laut `Stamm_Teilenummer`; je Auftrag werden Labels gedruckt | `ID, PROBEID, PRUEFMETHODE, STATUS, ANGELEGT_AM, ERLEDIGT_AM, MASCHINE, MELDUNG` |
| `RX_Transfer` | – (neu) | Protokoll jeder Zwick-Datei, verhindert doppeltes Übertragen | `ID, ZEITPUNKT, DATEINAME, DATEI_HASH, PROBEID, PRUEFMETHODE, MASCHINE, ERGEBNIS, MELDUNG` |
| `RX_Labeldruck` | – (neu) | Protokoll jedes Labeldrucks | `ID, ZEITPUNKT, PROBEID, PRUEFMETHODE, ANZAHL, DRUCKER, BENUTZER` |

### Halle und Messwerterfassung

| Tabelle | Ersetzt | Inhalt | Wichtige Spalten |
|---|---|---|---|
| `RX_Messauftrag` | Zellen im Excel `<MaschNr>.xlsm` | laufender Auftrag je Maschine, Zähler, letzte CPK | `ANLAGE, AUFTRAG, TEILENUMMER, CHARGE, TEILEDATEN, UEBERTRAGUNGEN, CPK, GEAENDERT_AM` |
| `RX_StillstandGrund` | – (neu) | Stillstandsgründe mit Zeit und Bemerkung | `ID, ANLAGE, ZEIT, GRUND, BEMERKUNG, BENUTZER, ERFASST_AM` |

### Rohre und Kardex (ersetzt Bestandsführung.accdb)

| Tabelle | Inhalt | Wichtige Spalten |
|---|---|---|
| `RX_Rohrtyp` | Rohrmaße mit Standzeit und max. Sandstrahlungen | `ID, MASSE, GROESSE, WERKZEUGART, KARDEX_TABLAR, STANDZEIT_METER, MAX_STRAHLUNGEN, AKTIV` |
| `RX_Rohrsatz` | jeder Rohrsatz mit Zustand, Ort, Metern, Kardex-Fach | `ID, BEZEICHNUNG, TYP_ID, SATZ, EINGANG, ZUSTAND, ORT, ANLAGE, SANDSTRAHLUNGEN, METER_GESAMT, METER_ZYKLUS, AUFTRAG, MATERIAL, EINGEBAUT_AM, ENTSORGT_AM, ENTSORGUNGSGRUND, BEMERKUNG, ALT_ID, TABLAR_ID, FACH` |
| `RX_RohrEreignis` | Historie: Einbau, Ausbau, Strahlen, Entsorgen | `ID, SATZ_ID, ZEIT, ART, ANLAGE, AUFTRAG, MATERIAL, METER, ORT, GRUND, BEMERKUNG, BENUTZER, QUELLE` |
| `RX_KardexTablar` | Tablare im Kardex | `ID, NUMMER, GERAET, FAECHER, TYP_ID, BEMERKUNG` |
| `RX_Lagerartikel` | Verbrauchsmaterial mit Mindestbestand | `ID, NAME, BESTAND, MINDESTBESTAND, EINHEIT` |
| `RX_Alt_Tabelle1`, `RX_Alt_Protokoll` | 1:1-Archiv der Access-Tabellen (legt `rohre-import` an) | alle Spalten als Text |

### Extruderbelegung (ersetzt Blatt „Extruderbelegung“ in RAM Planung.xlsx)

| Tabelle | Inhalt | Wichtige Spalten |
|---|---|---|
| `RX_Belegung` | aktueller Stand je Extruder | `ANLAGE, STATUS, FA, TEILENUMMER, ROHSTOFF, ROHRE, WERKZEUGMASSE, ROHR_INFO, INFO, FOLGE_FA, FOLGE_FA_MANUELL, PRIO, STUNDENLEISTUNG, GEAENDERT_AM, GEAENDERT_VON` |
| `RX_BelegungVerlauf` | jeder gespeicherte Stand (wer, wann, Quelle manuell/import) – für spätere Auswertung von Werkzeugwechseln, Störungen | `ID, ANLAGE, ZEIT, …dieselben Felder…, BENUTZER, QUELLE` |

Übernahme aus der Excel: `ramex.bat belegung-import "…\RAM Planung.xlsx"` (Zuordnung über die Maschinennummer;
Arbeitsplatz und mögliche Werkzeuge gehen in `RX_Anlage`).
Teile aus dem Blatt „Extruderzuordnung“: `ramex.bat teile-import "…\RAM Planung.xlsx"` (Rohstoff → Material, mögliche
Extruder, Werkzeug, Rohre, Kunde/Gruppe → `RX_Teil`; ein schon eingetragenes Material wird nur mit
`--material-ueberschreiben` ersetzt).

### Auftragsplanung (ersetzt Blätter „Pipeline“ und „Prio-Liste“)

| Tabelle | Inhalt | Wichtige Spalten |
|---|---|---|
| `RX_Auftrag` | offene Fertigungsaufträge in Reihenfolge der Dispo | `FA, TEILENUMMER, ARBEITSPLATZ, ANLAGE, TERMIN, PRIO, MENGE, WERKZEUG, ZUSTAENDIG, ANMERKUNG, GERUESTET, DRUCK_OFFEN, AP_ANPASSEN, MANUELL, ERLEDIGT_AM, ANGELEGT_AM, GEAENDERT_AM, GEAENDERT_VON` |

Die Farben der Prio-Liste werden berechnet statt gespeichert: Termin überschritten / innerhalb einer Woche /
Puffer > 2 Wochen, mehrere Aufträge je Teil, läuft gerade (FA in der Belegung), als Folge eingeplant, Extruder
für das Teil nicht vorgesehen. Übernahme: `ramex.bat planung-import "…\RAM Planung.xlsx"`.

### Ablieferungen (ersetzt „Aufträge abgeliefert“ und „Gesamtergebnis der Aufträge“)

| Tabelle | Inhalt | Wichtige Spalten |
|---|---|---|
| `RX_Ablieferung` | jede (Teil-)Lieferung eines Auftrags | `ID, DATUM, NAME, TEILLIEFERUNG, TEILENUMMER, FA, MENGE, AUSSCHUSS, ANLAGE, ROHSTOFF, SOLL, ROHSTOFF_SOLL_KG, ROHSTOFF_IST_KG, GEWOGEN_KG, BEMERKUNG, QUELLE, ERFASST_AM, ERFASST_VON` |

Gesamtergebnis je Auftrag, Ausschussquote und Rohstoffabweichung (je Monat, Extruder, Teil) werden berechnet.
Übernahme: `ramex.bat ablieferung-import "…\RAM Planung.xlsx"` – ein erneuter Import ersetzt nur die aus der
Excel übernommenen Zeilen.

Terminprognose (wird nicht gespeichert): Leistung = Stundenleistung je Kavität × Kavitäten (Zahl vor „Fach“ in
Rohre). Stundenleistung aus der Messwerterfassung (Merkmal „Stundenleistung“), sonst `RX_Belegung.STUNDENLEISTUNG`,
sonst `RX_Teil.STUNDENLEISTUNG`. Arbeitszeit und Rüstzeit: `[planung]` in `ramex.toml`.

### Stangenlager (neu)

| Tabelle | Inhalt | Wichtige Spalten |
|---|---|---|
| `RX_Lager` | Regal: Name, Reihen, Fächer je Reihe, Wabe ja/nein, Stangenlänge | `ID, NAME, BEREICH_ID, REIHEN, FAECHER, VERSATZ, STANGENLAENGE_M, AKTIV` |
| `RX_LagerReihe` | welche Reihe zu welchem Extruder gehört (Schild links am Regal) | `LAGER_ID, REIHE, ANLAGE, BEZEICHNUNG` |
| `RX_LagerFach` | vorbereitet: LED-Adresse und Kamerabereich je Fach | `LAGER_ID, REIHE, SPALTE, LED_ADRESSE, KAMERA_BEREICH, GESPERRT` |
| `RX_LagerBuchung` | jede Einlagerung: Fach oder Wagen, Teil, Charge, Auftrag, Probe, Stück, Länge; Abgang mit Grund (Versand, Ausschuss …) | `ID, LAGER_ID, ORT, REIHE, SPALTE, ANLAGE, AUFTRAG, TEILENUMMER, CHARGE, PROBEID, STUECK, LAENGE_M, EINGELAGERT_AM, EINGELAGERT_VON, QUELLE, ABGANG_AM, ABGANG_VON, ABGANG_GRUND, BEMERKUNG` |

Der Prüfstatus eines Fachs wird nicht gespeichert, sondern aus `RX_Probe` / `RX_Pruefauftrag` der zugeordneten
Probe gelesen – ein Prüfergebnis färbt das Fach also sofort um.

### Sichten (für Power BI / Auswertungen)

* `RX_V_OffenePruefungen` – offene Prüfaufträge je Probe mit „offen seit Stunden“.
* `RX_V_RohreImEinsatz` – eingebaute Rohrsätze mit Standzeit in Prozent.

---

## 3. Reihenfolge

1. DBA gibt die Rechte aus der Tabelle oben (Testdatenbank).
2. `ramex.toml`: `lesemodus = false` (oder Zeile löschen), `[datenbank] url` auf `EKTB_Materialdatenbank_TEST_MR`.
3. `ramex.bat db-check` – alles `OK`.
4. `ramex.bat db-init` (bzw. DBA führt `sql/001_rx_tabellen.sql` aus) – Startwert der PID-Sequenz prüfen.
5. `ramex.bat stammdaten-import stammdaten.toml`, danach `ramex.bat rohre-import "…\Bestandsführung.accdb"`.
6. `web-starten.bat`.
7. Später für den Echtbetrieb dasselbe auf `EKTB_Materialdatenbank` (ohne `_TEST_MR`).
