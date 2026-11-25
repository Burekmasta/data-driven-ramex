# ramex – Materialdatenerfassung in Python

Nachfolger von `MaterialDataTransfer.xlsm`. Der MSSQL-Server und der DataViewer bleiben unverändert;
die Logik aus dem VBA ist übernommen, Bugs sind behoben (Liste unten), und es kommt die
**Probenregistrierung mit Labeldruck** dazu.

## Ablauf neu

```
Produktion                      Labor                               Datenbank (bestehend + RX_)
──────────                      ─────                               ──────────────────────────
ramex probe --anlage EX1 ...
  → PID aus SQL-Sequenz         
  → Prüfaufträge (FL/RI/RÜ)  ─────────────────────────────────────► RX_Probe, RX_Pruefauftrag
  → Labels (DataMatrix)
        │ Prüfkörper mit Label
        ▼
                                PID in TestXpert scannen
                                (Parameter "ProbenID")
                                Zwick-Export → Eingangsordner
                                        │
                                ramex watch (Dienst)
                                  lesen → Vollständigkeit →
                                  Spezifikationsprüfung →
                                  speichern (1 Transaktion) ──────► Messungen_*, *SpecLog, Status
                                  Mail IO/NIO                       RX_Pruefauftrag = io/nio
                                  Datei → archiv/fehler/wartet      RX_Transfer (Protokoll)

ramex offen / View RX_V_OffenePruefungen  →  "Charge C7: Ringzug fehlt noch"
```

## Module

| Datei | Inhalt | ersetzt im VBA |
|---|---|---|
| `kennwerte.py` | Spaltennamen ↔ DB-Felder, Prüfprogramme je Prüfkörper | `getKennwerte`, `getSpalte`, kopierte Blöcke |
| `zwick.py` | Exportdatei lesen (.xls/.xlsx) | `HoleDaten`, `ExecuteExcel4Macro`, `getTablenameParameter` |
| `auswertung.py` | Methoden M1, MN2–MN6, M7; Vollständigkeit; KOMBI-Spaltenwahl | `MethodenAuswahl`, `MesswerteVorhanden`, `get_Mittelwert_Spalte` |
| `pruefplan.py` | Ablauf FL / FL+RI / FL+RI+RÜ / Moldflon / Schlauch, Statusübergänge | `Vorschau.Caption`-Logik |
| `transfer.py` | Orchestrierung eines Exports | `DB_Datenexport`, `SpezifikationsCheck`, `transmission`, `DB_ToleranzLog` |
| `db.py` | SQL (parametrisiert, transaktional), neue RX_-Tabellen | `Database_tools` |
| `benachrichtigung.py` | Mails per SMTP | `email_senden_IO/NIO`, `email_Entwicklung` |
| `watcher.py` | Ordnerüberwachung als Dauerdienst | `modStartup` |
| `labels.py`, `proben.py` | PID-Vergabe, Prüfaufträge, ZPL-Labels | neu |
| `cli.py` | `ramex watch / transfer / probe / nachdruck / status / offen / dsc / db-init` | Hauptmenü, Formulare |

## Weboberfläche

```bash
ramex web                      # http://<server>:8080
python scripts/demo.py         # lokale Demo mit SQLite und Beispieldaten: http://localhost:8765
```

| Seite | Zweck |
|---|---|
| `/` | Anlage wählen (Kacheln mit Anzahl offener Prüfungen) |
| `/anlage/EX1` | Probe anlegen und Labels drucken. Als Lesezeichen am Terminal der Anlage ablegen. Vorbelegt mit Teil/Material/Verfahren der letzten Probe, Bediener wird per Cookie gemerkt. |
| `/probe/P…` | Status jeder Prüfung mit Befund, Druckhistorie, Nachdruck |
| `/offen` | Was fehlt noch je Charge (aktualisiert sich jede Minute, z. B. als Hallenmonitor) |
| `/proben?q=` | Suche nach PID, Charge, Teilenummer, Auftrag (Scanner-Eingabe einer PID springt direkt zur Probe) |
| `/api/docs` | JSON-API: `POST /api/proben` für automatische Auslösung (Header `X-API-Key`) |
| `/health` | Für die Überwachung durch die IT |

Stabilität: Doppelklick legt nie zwei Proben an (Formular-Token), Druckfehler verlieren keine Probe
(Probe wird angelegt, Seite meldet Druckfehler, Nachdruck per Knopf), Neuladen nach dem Absenden
sendet nichts erneut (Redirect nach POST).

## Hallenplan (Nachfolger von MAIN_RAM.xlsm)

`/halle` zeigt die Extruder an ihrer Position im Plan, Farbe und Timer wie im Excel:

| Farbe | Bedeutung (Logik 1:1 aus `Database.Ansicht_aktualisieren`) |
|---|---|
| blau | keine Messung zum aktuellen Fertigungsauftrag (`ZeitArchiv`) |
| grün | letzte Messung i.O. und Intervall noch nicht abgelaufen |
| rot | `NIO = "NIO"` oder Intervall abgelaufen (Excel-Legende sagt orange, der Code färbt rot) |
| grau | `RAMEX.Stillstand = 1` (überschreibt alles) |

* Timer: Intervall − `DateDiff("h")` – zählt wie VBA Stundengrenzen (7 h 59 min können „0 h“ zeigen).
* Intervall je Teilenummer: `RX_Teil.PRUEF_INTERVALL_H` (ehemals Blatt „Settings“), sonst 24 h.
* Quelle: `EKTB_Leistungskennwerte` (`[hallenplan] url`); ohne Verbindung zeigt der Plan nur Stammdaten und Laborprüfungen.
* Neu gegenüber Excel: Liste „Als Nächstes“ nach Dringlichkeit, offene Laborprüfungen je Maschine (blaue Zahl),
  Detailansicht mit Messverlauf, „Prüfung starten“ (Probe + Labels, aktuelle Teilenummer vorbelegt),
  Stillstand melden/aufheben (schreibt wie bisher `RAMEX.Stillstand`), Pfad zur Messwerterfassung.
* Nicht übernommen: Biege-/Sichtprüfungs-Timer (`_BSP`, im Excel immer ausgeblendet), Wechsel zu „Main_CNC - ESP“,
  Öffnen der Messwerterfassungs-Excel per Klick (Browser dürfen keine Dateien auf K:\ öffnen – der Pfad wird angezeigt).

## Messwerterfassung an der Maschine (Nachfolger von <MaschNr>.xlsm, V9.02)

Im Hallenplan Maschine anklicken → **Messung erfassen** (`/messung/EX14`). Ersetzt die 14 Maschinen-Exceldateien.

| Excel | Python |
|---|---|
| Blatt mit Merkmalen, Nennmaß, Toleranz, Zeilen 1..n | Eingabetabelle, Enter springt zum nächsten Teil, rote Werte außerhalb USG/OSG |
| Logikprüfung bei Eingabe (kein Zahlwert / > 0,7 außerhalb) | gleiche Rückfrage im Browser |
| „Datenübertragung starten“ + Dialoge Freigabe / Fehlermeldung / Bemerkung | eine Prüfseite mit allen nötigen Entscheidungen, Server prüft alles erneut |
| „Auftrag beenden“ (Auftrag, Teilenummer aus SPC-Liste, Charge, 7-Stellen-Prüfung) | `/messung/EX14/auftrag` |
| „Anzeige“ | `/messung/EX14/verlauf` mit Filter je Merkmal |
| CPK-Auswertung mit Regelkarte | SPC-Bereich unter der Eingabe |
| Menü (Passwort) → Einstellungen | Stammdaten → Anlage → Messwerterfassung |

Datenbanken und Tabellen wie bisher: `EKTB_SPC_Teilenummer.Data/Kommentare` (lesen), `EKTB_Messwerte.Messwerte`,
`EKTB_Leistungskennwerte.Data/ZeitArchiv/NioArchiv/Settings/EmailTable`. Ablauf 1:1: Toleranzprüfung → bei Sperre
Freigabe mit Maßnahme → n.i.O.: NioArchiv „Prozess gesperrt“ + Mail an Insel-Verteiler → Eingriffsgrenzen (RAM: Mail)
→ Grund der ESP → Zeitintervall → Messwerte (Messfolge = erste ID) → CPK → `Data.CPK_n` → Zeitstempel (Biegeprüfung-Regel).

Abweichungen (Fehler im VBA):
* „X“ bei Merkmalen mit Eingriffsgrenzen führte zum Abbruch (VBA prüft die nächste Zeile).
* Erste Zeile einer Übertragung wurde immer geschrieben, auch leer (Merkmal 1 ohne Wert) – jetzt erster vorhandener Wert.
* Schlug das Speichern der Messwerte fehl, wurden Leistungskennwerte und Zeitstempel trotzdem geschrieben – jetzt Abbruch.
* NioArchiv ohne ORDER BY gelesen – jetzt nach ID.
* Doppeltes Absenden / zwei Bediener gleichzeitig: wird erkannt (früher: Datei schreibgeschützt).

Bewusst 1:1 übernommen, aber fachlich prüfen:
* **Cp** wird mit fester Toleranz 0,2 gerechnet (`cp = 0.2 / (6σ)`), nicht mit OSG − USG.
* Bei Zeitstempel = ESP liest die Intervallprüfung nur `PPlan = 'ZP'` – die Zeitprüfung greift bei RAM daher nie.
* `ZeitArchiv.NIO` wird von der Messwerterfassung nicht gesetzt; der Hallenplan wird nach n.i.O. also nicht rot,
  sondern über `NioArchiv`/Mail eskaliert.

Nicht übernommen (bei RAM-Ex nicht aktiv): SAP-RFC (im Code nie aufgerufen), Geräteimporte (Zeiss/Mitutoyo/Keyence/
Quadra/RWDR), Raster, AMD-Filter, ESP-Synchronisierung AMD/CNC, Stabnummer/Farbmarkierung, Excel-Formelfelder (Hinweis).

**Sicherheit:** In den Maschinendateien stehen Passwörter im Klartext (SQL-Benutzer, SMTP-Konto, SAP-RFC-Benutzer,
FTP, Menüpasswort). Die Dateien liegen auf einem Netzlaufwerk – diese Zugänge sollten geändert werden. Im Python-System
stehen Zugangsdaten nur in Umgebungsvariablen.

## Bestandsführung Rohrsätze (Nachfolger von Bestandsfuehrung_Rohre.xlsm/.accdb)

`/rohre`: Bestand je Satz mit Zustand, Ort, Sandstrahlungen und **Standzeit** (Meter seit dem letzten Sandstrahlen gegen
den Grenzwert des Rohrtyps, sonst gegen den Erfahrungswert = Median der bisherigen Einsatzzyklen dieses Typs).
Aktionen wie im Excel: Einbauen, Sandstrahlen & Einbauen, Neuer Fertigungsauftrag, In anderen Extruder einbauen,
Ausbauen, Sandstrahlen & Einlagern, Einlagern, Entsorgen – plus „Meter melden“ zwischendurch.

| Excel/Access | Python |
|---|---|
| Eine Zeile je Satz, Historie als Text „27.02.2023 & 08.03.2023“ | Ereignistabelle `RX_RohrEreignis`, jede Aktion mit Zeit, Extruder, Auftrag, Material, Metern, Benutzer |
| Meter1–5 (je Strahlung, max. 5) | Meter je Ereignis, Summen `METER_ZYKLUS` und `METER_GESAMT`, beliebig viele Zyklen |
| Kardex-Fach fest im Code | Rohrtyp-Stammdaten (`/rohre/typen`): Tablar, Standzeit, max. Strahlungen |
| Passwort-Dialog „Erweitert“ | Korrektur mit Admin-Passwort, alter und neuer Wert werden protokolliert |
| Sand-Zähler + Mail < 5 | Verbrauchsmaterial mit Mindestbestand, Mail an `[mail.empfaenger] nachbestellen` |
| Auswertung (Diagramm je Maße) | `/rohre/auswertung`: Meter je Zyklus/Satz, Strahlungen bis Entsorgung, Gründe |

**PM Quality Live:** Heute meldet der Werker die Meter (bei Auftragswechsel, Ausbau, Entsorgen). Für die Automatik
gibt es `POST /api/rohre/meter {"anlage": "EX14", "meter": 250, "quelle": "pm_quality_live"}` – die Meter werden dem
in der Anlage eingebauten Satz gutgeschrieben. Dann muss nur noch ein kleiner Abruf PM Quality Live → API gebaut werden.

Übernahme: `ramex rohre-import ../01_altsysteme/04_bestandsfuehrung_rohre/Bestandsfuehrung_Rohre.accdb`
(benötigt `pip install access-parser`). Mehrfacher Import legt nichts doppelt an. Beschädigte Zeilen
(unlesbare Zeichen) werden gemeldet und übersprungen; die „Ausbau“-Liste wird nicht übernommen, weil das VBA sie beim
Ausbauen mit der Einbau-Liste überschrieben hat.

Fehler im Altsystem: Ausbau-Datum überschrieben (s. o.), mehr als 5 Sandstrahlungen → Meter-Feld fehlt,
Material/Auftrag als lose Textlisten ohne Zuordnung zu Einbauten, Passwort „Erweitert“ im Klartext im Code.

## Stammdaten: Abteilungen, Bereiche, Anlagen, Drucker, Teile

Liegen in der Datenbank (`RX_Abteilung`, `RX_Bereich`, `RX_Anlage`, `RX_Drucker`, `RX_Teil`), nicht in der
`ramex.toml` – damit sie ohne Neustart und ohne Serverzugriff gepflegt werden können.

* **Browser:** `/stammdaten` (Passwort `[web] admin_passwort` bzw. `RAMEX_ADMIN_PASSWORT`; leer = gesperrt).
  Anlegen, Bearbeiten, Deaktivieren, Testlabel je Drucker, Import einer Datei.
* **Datei:** `stammdaten.example.toml` kopieren, ausfüllen, `ramex stammdaten-import stammdaten.toml`.
  Abgleich über Name/Kürzel/Teilenummer, wiederholbar.
* **Drucker-Zuordnung:** Bereich hat einen Standarddrucker, eine Anlage kann einen eigenen haben.
  Deaktivierter oder fehlender Drucker → Probe wird trotzdem angelegt, die Seite meldet es.
* **Teilenummern** (`RX_Teil`) enthalten nur Produktionsdaten (Material/Verfahren zur Vorbelegung).
  Grenzwerte und Kombi-Prüfungen bleiben in `Stamm_Material`/`Stamm_Teilenummer` (DataViewer).
* Gelöscht wird nichts, nur deaktiviert – alte Proben behalten ihre Anlage.

## Gefundene Fehler im VBA (behoben, bitte fachlich bestätigen)

1. **Bruchdehnung längs/quer wird nie geprüft**, wenn die Spalte `eB`/`eBQ` heißt: gesucht wird `"eb"`/`"ebQ"`
   (Kleinbuchstabe, VBA vergleicht case-sensitiv). Nur `e-B` wird gefunden.
2. **Vollständigkeitsprüfung Bruchdehnung** prüft die Spalte `sM`/`sMQ` statt `eB`/`eBQ`.
3. **Zugfestigkeit quer wird nie gespeichert**: Zuordnung `sQ` statt `sMQ` (Doku Folie 7 sagt `sMQ`).
4. **Ring-Spezifikation nicht protokolliert** bei FL+RI-Teilen (ohne RÜ): `TeilenummerSpecLog`-Zeile wird
   nur bei FL+RI+RÜ angelegt, das spätere UPDATE läuft ins Leere.
5. **M1/M7 im Nest-Modus**: n.i.O. löst NIO-Mail aus, der Status in der DB bleibt aber „Frei“.
6. **Unbekannter Prüfkörper beim Flachzug** → keine einzige Prüfung, Probe wird freigegeben.
7. **„Nur Flachzug prüfen?“-Dialog** gibt Kombi-Teile ohne Ring/Rück frei. Neu: Prüfplan ist verbindlich,
   Ausnahmen nur als Sonderfreigabe im DataViewer.
8. Nester werden als „immer genau 3 Zeilen“ angenommen; bei 2 oder 4 Proben je Nest falsche Zuordnung.
9. NIO-Mail listet **alle** geprüften Merkmale, nicht nur die fehlerhaften.
10. SQL wird aus Strings gebaut (Apostroph in Bemerkung → Absturz; SQL-Injection), keine Transaktion
    (Abbruch mitten im Transfer → halbe Datensätze), PID = „letzte + 1“ (Doppelvergabe möglich).
11. `Datenexport.bas` nutzt die nie definierte Variable `StrPath` (kein `Option Explicit`);
    `Hauptmenu` ruft das auskommentierte `aktualisieren` auf – die vorliegende Datei ist mitten im Umbau.

## Bewusste Verhaltensänderungen

* Keine Dialoge. Kugeldruckhärte fehlt → `transfer.kugel_fehlt` (Standard: Kommentar wie bisher;
  bei Teilen mit Kundenforderung immer Abbruch).
* Ring/Rück brauchen die PID im Export (Parameter `ProbenID`) und werden gegen Teilenummer der Probe geprüft.
* Doppelte Übertragung derselben Datei (Hash) und doppelter Flachzug zu einer PID werden abgelehnt.
* Fehlende Grenze (Min oder Max leer) = keine Grenze (VBA: Laufzeitfehler).

## Einführung (Vorschlag)

1. **Testdatenbank**: `sql/001_rx_tabellen.sql` bzw. `ramex db-init` auf der Kopie ausführen.
2. **Golden-Master-Test**: 50–100 historische Exportdateien mit `ramex transfer --dry-run` gegen die
   Ergebnisse in der Produktiv-DB vergleichen. Jede Abweichung muss auf einen der Punkte oben zurückgehen.
3. **Parallelbetrieb** nur gegen die Testdatenbank (das VBA vergibt PIDs per „max + 1“ – zwei Systeme
   auf derselben DB können sich sonst in die Quere kommen).
4. **Umstellung**: VBA-Transfer abschalten, Sequenz-Startwert = höchste PID + Reserve, `ramex watch` als
   Windows-Dienst (z. B. NSSM) mit Dienstkonto starten. DataViewer läuft unverändert weiter.
5. Labels: TestXpert-Prüfvorschrift um Parameter „ProbenID“ ergänzen, Scanner an der Zwick.

## Vor dem Echtbetrieb klären

* Dezimaltrennzeichen der gespeicherten Werte (`SELECT TOP 20 ZUGFESTIGKEIT_LAENGS FROM Messungen_Material`).
* Exakte Spaltennamen in `Stamm_Material`/`Stamm_Teilenummer` (VBA liest per Index; Tippfehler-Varianten
  wie `BRUCHDEHNUNG_LAENGSSMIN` werden bereits abgefangen).
* Datentypen von `NEST`, `Status`, `DATUM` in `Messungen_*`.
* Labeldrucker (Modell, Etikettengröße, IP), SMTP-Relay, Dienstkonto mit DB-Rechten.

## Entwicklung

```bash
python -m venv .venv && .venv/bin/pip install -e ".[dev]"
.venv/bin/pytest
```
Die Tests laufen gegen SQLite mit nachgebauten Alt-Tabellen (`tests/conftest.py`).
