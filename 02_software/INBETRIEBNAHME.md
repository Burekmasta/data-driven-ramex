# Inbetriebnahme auf dem Firmen-PC (Windows + Anaconda + MSSQL)

## Wie das System aufgebaut ist

```
 Browser (PC, iPad, Hallenterminal)          ← braucht nur einen Browser, kein Python
        │  http://<server>:8080
 ┌──────▼──────────────────────────────┐
 │  RAMEX (Python, FastAPI)            │      ← läuft auf EINEM Rechner (erst Firmen-PC, später Server/VM)
 │  · Weboberfläche  (ramex web)       │
 │  · Ordnerüberwachung (ramex watch)  │
 └──────┬──────────────────────────────┘
        │  ODBC (Windows-Anmeldung)
 ┌──────▼──────────────────────────────┐
 │  MSSQL dbbieqs.ekgroup.org          │
 │  EKTB_Materialdatenbank  (+ RX_-Tabellen)
 │  EKTB_Leistungskennwerte · EKTB_SPC_Teilenummer · EKTB_Messwerte
 └─────────────────────────────────────┘
```

**Frontend:** serverseitig erzeugte HTML-Seiten (FastAPI + Jinja2) mit wenig JavaScript, kein App-Store, keine
Installation beim Anwender. Funktioniert in Edge, Chrome, Firefox und Safari auf dem iPad – vorausgesetzt das Gerät
ist im Firmennetz (WLAN/VPN) und erreicht den Rechner, auf dem RAMEX läuft.

**Python braucht nur der eine Rechner, auf dem RAMEX läuft.** Alle anderen öffnen nur die Adresse im Browser.

## 1. Voraussetzungen (einmalig)

| Was | Wie prüfen | Woher |
|---|---|---|
| Python ≥ 3.10 | `python --version` bzw. `py -3.12 --version` | Softwarecenter der Firma, sonst python.org-Installer „nur für mich“ (ohne „Install launcher for all users“ – dann ohne Admin-Rechte). `installieren.bat` findet das neueste Python ab 3.10 automatisch. |
| ODBC Driver 17 oder 18 for SQL Server | nach Schritt 2 zeigt `installieren.bat` die Treiber an | IT (Admin-Rechte nötig) |
| Lesezugriff auf die vier Datenbanken | `ramex db-check` (Schritt 4) | IT / DBA |
| Schreibrechte für die RX_-Tabellen (erst Testdatenbank!) | `ramex db-init` | DBA, alternativ `sql/001_rx_tabellen.sql` an den DBA geben |
| Ggf. Proxy für Python-Pakete | Fehler beim Installieren | `pip config set global.proxy http://proxy:port` |

## 2. Installieren

1. Projekt nach z. B. `C:\RAMEX` holen (`git clone` oder auf GitHub „Code → Download ZIP“).
2. **Anaconda Prompt** öffnen (oder jede Eingabeaufforderung, in der `python --version` mindestens 3.10 zeigt):
   ```
   cd C:\RAMEX\02_software
   installieren.bat
   ```
   Das legt im Ordner `02_software\.venv` eine eigene Python-Umgebung an und installiert nur die Bibliotheken aus
   `requirements.txt` per **pip** – kein conda, keine Build-Werkzeuge. Das Projekt selbst wird nicht installiert,
   die Start-Skripte finden den Code über `PYTHONPATH`. Am Ende werden die ODBC-Treiber angezeigt.
   Von Hand geht dasselbe so:
   ```
   python -m venv .venv
   .venv\Scripts\python -m pip install -r requirements.txt
   ```
3. Probelauf ohne Firmendatenbank: `C:\RAMEX\demo-starten.bat` → Browser öffnet http://localhost:8765/halle

Alle weiteren Befehle laufen über **`ramex.bat`** im Ordner `02_software` (liest automatisch `ramex.toml`),
z. B. `ramex.bat db-check`.

Typische Hürden: Proxy (`.venv\Scripts\python -m pip config set global.proxy http://proxy:port`, Adresse von der
IT) und eine zu alte Python-Version (`python --version` < 3.10 → neueres Anaconda oder Python von python.org).
Nach `git pull` mit neuen Bibliotheken einfach `installieren.bat` erneut ausführen.

## 3. Konfigurieren

`ramex.example.toml` nach `ramex.toml` kopieren und anpassen:

* **Zuerst die Testdatenbank** eintragen (`[datenbank] url = …EKTB_Materialdatenbank_TEST_MR…`).
* `[hallenplan] url`, `[messwerterfassung] messwerte_url` / `spc_url` → die bestehenden Datenbanken (lesen).
* `[prozessdaten] quelle`: leer = keine Druck-/Temperaturkurven, `"simulation"` = Vorschau mit erfundenen
  Kurven. PM Quality Live wird als eigene Quelle ergänzt (`src/ramex/prozessdaten.py`, Methode `verlauf()`),
  sobald Schnittstelle und Kanalnamen je Maschine feststehen.
* Treiber in der URL an Schritt 2 anpassen (`ODBC+Driver+17+for+SQL+Server` oder `…18…`).
* Passwörter **nie** in die Datei, sondern als Umgebungsvariable: `RAMEX_ADMIN_PASSWORT`, `RAMEX_SMTP_PASSWORT`,
  `RAMEX_API_KEY` (`setx RAMEX_ADMIN_PASSWORT "…"`, danach neues Fenster öffnen).

## 4. Datenbanken prüfen (nur lesend)

```
cd C:\RAMEX\02_software
ramex.bat db-check
```

Zeigt je Datenbank `OK` / `FEHLT` / `INFO` – fehlende Tabellen oder Spalten, das Dezimaltrennzeichen in
Messungen_Material und die Spaltenreihenfolge in `EKTB_SPC_Teilenummer.Data` (die liest der Code wie das VBA per
Position). Erst weitermachen, wenn keine `FEHLT`-Zeile mehr kommt.

## 4a. Lesemodus: echte Daten ansehen, ohne Schreibrechte

Solange das Windows-Konto nur lesen darf (Fehler 262 „CREATE TABLE permission denied“ bei `db-init`), in
`ramex.toml` einschalten:

```toml
[datenbank]
lesemodus = true
lokal_datei = "ramex_lokal.db"   # RAMEX-eigene Daten (RX_-Tabellen), liegt neben ramex.toml
```

Dann gilt:

* Alle vier Firmendatenbanken werden **nur gelesen**. RAMEX lässt zusätzlich zum Login nur `SELECT` durch – jede
  schreibende Anweisung bricht mit „Lesemodus: … gesperrt“ ab, bevor sie den Server erreicht.
* Die `RX_`-Tabellen (Maschinen, Hallenplan, Proben, Prüfaufträge, Stillstände, Rohre) liegen in der lokalen
  SQLite-Datei. `db-init`, `stammdaten-import` und `rohre-import` schreiben nur dorthin.
* Gesperrt: Übertragen von Zwick-Dateien (`transfer` nur mit `--dry-run`, `watch` gar nicht), Messwerte übertragen
  in der Messwerterfassung (Prüfen geht), DSC ablegen.
* Proben anlegen geht, die PIDs sind aber nur lokal vergeben. Labels gehen deshalb nie an den Drucker, sondern als
  `.zpl`-Datei in den Label-Ordner.
* In der Navigation steht „Lesemodus“.

```
ramex.bat db-init
ramex.bat stammdaten-import stammdaten.toml
web-starten.bat
```

Für den Echtbetrieb `lesemodus = false` setzen und Schritt 5 auf dem Server ausführen. Die lokale Datei wird dann
nicht mehr gebraucht (Maschinen und Hallenplan ggf. vorher erneut aus `stammdaten.toml` importieren).

## 5. Neue Tabellen anlegen und Altdaten übernehmen (Testdatenbank)

```
ramex.bat db-init
ramex.bat stammdaten-import stammdaten.toml
ramex.bat belegung-import "K:\...\RAM Planung.xlsx"
ramex.bat teile-import "K:\...\RAM Planung.xlsx"
ramex.bat planung-import "K:\...\RAM Planung.xlsx"
ramex.bat ablieferung-import "K:\...\RAM Planung.xlsx"
ramex.bat rohre-import "K:\Kf_Inseln\FI4\03 RAMEX\02 Projekte\2019\RAM-Extrusion\Übersicht Zustand WKZ\Bestandsführung\Bestandsführung.accdb"
```

* `db-init` legt alle `RX_`-Tabellen und die Proben-ID-Sequenz an; vorhandene Tabellen bleiben unverändert.
  Von Hand in SSMS: `sql/001_rx_tabellen.sql` öffnen, Datenbank wählen, F5. Darf mehrfach laufen.
* **Eigene RAMEX-Datenbank** (z. B. `EKTB_RAM`): Skript dort ausführen, im Abschnitt „Proben-ID-Sequenz“
  `@materialdatenbank` auf den Namen der Materialdatenbank setzen (damit die PIDs anschließen), und in
  `ramex.toml` unter `[datenbank]` zusätzlich `rx_url = "…/EKTB_RAM?…"` eintragen. Die Materialdatenbank
  bekommt dann keine neuen Tabellen; RAMEX schreibt dort nur Messwerte (`Messungen_*`, `*SpecLog`) wie das VBA.
* **Proben-Tabelle in der Materialdatenbank** (eine Zeile je PID, z. B. `EKTB_Materialdatenbank.dbo.ProbenID`):
  `sql/002_rx_probe_in_materialdatenbank.sql` in SSMS ausführen. Es ergänzt dort Primärschlüssel und Standardwert,
  löscht die leere `EKTB_RAM.dbo.RX_Probe` und legt stattdessen ein Synonym `RX_Probe` → `ProbenID` an.
  RAMEX schreibt dann direkt in `ProbenID`; an der `ramex.toml` ändert sich nichts.
* Für `rohre-import` muss die Access-Datei lesbar sein: entweder `.venv\Scripts\python -m pip install access-parser`
  (klappt nur bis Python 3.13) oder der **Microsoft-Access-ODBC-Treiber** (64-bit; bei Office meist vorhanden –
  prüfen: `installieren.bat` zeigt die ODBC-Treiber an, gesucht ist „Microsoft Access Driver (*.mdb, *.accdb)“).
  Fehlt beides: „Microsoft Access Database Engine 2016 Redistributable (x64)“ über die IT.
* `rohre-import` überträgt die **Access-Datenbank nach MSSQL**: bereinigt in `RX_Rohrsatz`/`RX_RohrEreignis` und
  zusätzlich 1:1 als Archiv in `RX_Alt_Tabelle1` / `RX_Alt_Protokoll`. Danach wird die .accdb nicht mehr gebraucht.
  Mehrfaches Ausführen ist unkritisch.

## 5a. Inbetriebnahme-Check

```
ramex.bat inbetriebnahme-check --pruefplan pruefplan.csv
```

Liest nur und listet, was vor dem Echtbetrieb fehlt: Teile ohne Spezifikation (Stamm_Material), ohne Eintrag in
SPC oder ohne Messintervall/Stundenleistung; Mail-Versand und Empfänger je Gruppe; Drucker ohne IP-Adresse;
Extruder ohne Maschinennummer/Position/Drucker; Stand der Proben-ID-Sequenz; Schlüssel und Passwörter.
`pruefplan.csv` zeigt je Extruder und Teil, welche Prüfungen und wie viele Labels gedruckt würden – zum Abhaken
durch das Labor. Dieselbe Übersicht im Browser: Stammdaten → Inbetriebnahme-Check.

## 6. Starten

* `web-starten.bat` → http://localhost:8080 (von anderen Geräten: http://<Rechnername>:8080 – die Windows-Firewall
  muss Port 8080 freigeben, sonst fragt Windows beim ersten Start).
* `watch-starten.bat` → überwacht die Zwick-Exportordner (erst einschalten, wenn der Parallelbetrieb geklärt ist).

## 5b. Label-Code im Labor (testXpert)

Der QR-Code auf dem Flachzug-Label füllt die Maske „Parameter fürs Protokoll“ mit einem Scan: Teilenummer,
Auftrags-Nr., Werkstoff, Charge, Probenherstellungsdatum. Die Auswahllisten (Prüfmethode, Prüfkörper,
Verfahren, Prüfer, Bemerkung) behält testXpert und werden übersprungen. Der Code enthält die Werte mit Tab dazwischen; der Scanner tippt sie wie eine
Tastatur. Reihenfolge und Felder je Prüfmethode: `[scan]` in der `ramex.toml`.

Einmal am Laborscanner prüfen – am einfachsten mit der Seite **/scanner-test** (Testcodes zum Scannen vom
Bildschirm, RAMEX nennt die Ursache, wenn Zeichen falsch ankommen):
1. Editor (Notepad) öffnen, Label scannen. Jeder Wert muss in einer eigenen Spalte landen (Tab), „Flachzug“
   muss mit z, nicht mit y erscheinen. Sonst im Handbuch des Scanners: Tastaturlayout **Deutsch** und
   **Steuerzeichen/Funktionstasten senden** (Tab) einschalten – meist per Einstellungs-Barcode.
2. In testXpert die Maske öffnen, in **Teilenummer** klicken, scannen.
3. Springt Tab auch auf die Häkchen vor den Feldern, `tabs = 2` setzen.

## 6a. Prozessdaten aus PM-QUALITY

RAMEX liest PM-QUALITY **nur** (REST-API, OAuth2 Client Credentials). Ein Sammler holt im Hintergrund von
`ramex web` alle 10 s die neuen Werte aller Extruder (mehrere Anfragen gleichzeitig, je Runde nur die letzten
Minuten) und legt sie in `prozessdaten.sqlite3` neben der `ramex.toml` ab. Älteres (erster Start, Neustart,
Ausfall) holt ein Nachlader getrennt im Hintergrund – die aktuelle Anzeige wartet nie darauf. Ist die Extruder-Ansicht offen, fragt RAMEX diesen einen Extruder zusätzlich jede Sekunde ab
(Live-Kurve der letzten 5 Minuten); schließt man die Seite, endet das nach 20 s. Welcher Extruder in PM-QUALITY
welcher ist und welche Charge gerade läuft, sucht RAMEX selbst (wie `scan_all_extruders.py`). Hallenplan und Extruder-Ansicht lesen nur diese Datei – schnell, und bei einem
Ausfall von PM-QUALITY bleibt der Verlauf sichtbar; die Lücke holt der Sammler danach nach (bis 6 h – PM-QUALITY
braucht etwa 60 ms je Wert, Sekundenwerte weiter zurück zu holen würde den Server stundenlang beschäftigen).

1. Zugangsdaten als Umgebungsvariablen setzen (nicht in die ramex.toml):
   `setx RAMEX_PM_CLIENT_ID "…"` und `setx RAMEX_PM_CLIENT_SECRET "…"`, danach neues Fenster öffnen.
2. In `ramex.toml` unter `[prozessdaten]`: `quelle = "pm_quality"` und `host`. In den Stammdaten braucht
   jeder Extruder seine Maschinennummer; das Kürzel (EX13) ordnet ihn der Einheit „13RAM…“ zu.
3. Testen: `ramex prozessdaten --zuordnung` (Extruder -> Einheit -> Charge),
   `ramex prozessdaten --messen` (Antwortzeiten, Abstand der Werte, Dauer einer Runde – wenn es langsam ist),
   `ramex prozessdaten --einmal` (ein Abruf, Ergebnis je Maschine), `ramex prozessdaten --stand`
   (letzter Wert und Fehler je Kanal), `ramex prozessdaten --datenpunkte <BATCH>` (alle Signale eines Batches).
4. `ramex web` neu starten. In der Extruder-Ansicht steht unter dem Diagramm „PM-QUALITY: letzter Wert …“.

## 7. Dauerbetrieb

Ein persönlicher PC ist für den Test gut, für den Betrieb nicht (Neustart, Urlaub, Anmeldung). Für den Echtbetrieb
mit der IT einen Server/VM klären und `ramex web` und `ramex watch` als Windows-Dienst einrichten (z. B. mit NSSM),
unter einem Dienstkonto mit den Datenbankrechten. Am Code ändert sich dafür nichts.

## 8. GitHub

* Nur ein **privates** Repository verwenden und vorher klären, ob Firmencode dort liegen darf
  (alternativ das Firmen-GitLab/Azure DevOps).
* `.gitignore` hält bewusst draußen: `01_altsysteme/` (Firmendaten, Klartext-Passwörter im VBA!), `ramex.toml`,
  Demo-Datenbanken, Labels, Mails, Logs.
* Erster Upload:
  ```
  git remote add origin https://github.com/<konto>/data-driven-ramex.git
  git push -u origin main
  ```
