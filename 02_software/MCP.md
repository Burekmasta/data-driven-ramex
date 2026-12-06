# RAMEX per Chat (MCP, z. B. LibreChat)

RAMEX stellt eine MCP-Schnittstelle bereit. Ein Chat-Programm wie LibreChat kann damit nachschauen, wie die
Extruder laufen, und – wenn freigegeben – Dinge eintragen. Die Schnittstelle läuft im selben Programm wie die
Weboberfläche und benutzt dieselben Funktionen, Prüfungen und Verläufe. Es gibt keinen freien Datenbankzugriff.

Adresse: `http://<RAMEX-Server>:8080/mcp/` (Streamable HTTP, mit Schrägstrich am Ende)

## Werkzeuge

**Nachschauen**

| Werkzeug | Beispielfrage |
|---|---|
| `hallenstatus` | „Welche Extruder stehen gerade und warum?“ |
| `extruder` | „Wie läuft EX4? Was ist als Nächstes geplant?“ |
| `jetzt_zu_tun` | „Was muss die Schicht jetzt erledigen?“ |
| `messplan` | „Wo stehen in den nächsten 4 Stunden Messungen an?“ |
| `planung` | „Welche Aufträge verfehlen ihren Termin?“ |
| `lager` | „Wie viel 70037852 ist freigegeben? Welche Fächer sind gesperrt?“ |
| `rohre` | „Welche Rohrsätze müssen zum Sandstrahlen?“ |
| `ablieferungen` | „Wie hoch war der Ausschuss auf EX3 in den letzten 90 Tagen?“ |
| `probe`, `teil` | „Wie ist der Stand von P1013029?“, „Welches Werkzeug braucht 70036068?“ |

**Ändern** (nur mit `[mcp] schreiben = true`, nie im Lesemodus)

| Werkzeug | Beispiel |
|---|---|
| `belegung_setzen` | „EX4 steht wegen Werkzeugwechsel.“ |
| `folge_fa_setzen` | „Plane 9014720 als Folgeauftrag auf EX2 ein.“ |
| `auftrag_planen`, `auftrag_verschieben`, `auftrag_erledigen` | „Nimm FA 9003860 mit 800 Stück, Termin 20.12., auf.“ |
| `rohrwechsel`, `rohrsatz_aktion` | „In EX3 Satz 10x28x1160R10xS1 nach 1850 m raus, Satz 12 gestrahlt rein.“ |
| `stillstandsgrund_setzen` | „Grund für den Stillstand an EX12: Materialmangel.“ |
| `einlagern` | „8 m 70037852 aus EX4 in Fach 2-5.“ |
| `ablieferung_erfassen` | „FA 8964366: 950 geliefert, 50 Ausschuss.“ |

Jede Änderung geht in zwei Schritten: Das Werkzeug liefert zuerst eine **Vorschau** und einen Code. Das Modell
zeigt die Vorschau und fragt nach. Erst nach dem Ja ruft es dasselbe Werkzeug mit dem Code auf. Ändern sich die
Werte dazwischen, ist der Code ungültig. Im Verlauf steht danach der Benutzer mit dem Zusatz „(Chat)“.

## Einrichten

1. `requirements.txt` neu installieren (bringt das Paket `mcp` mit): `installieren.bat`
2. In `ramex.toml`:
   ```toml
   [mcp]
   schreiben = true        # erst einschalten, wenn Lesen gut funktioniert
   ```
   Schlüssel als Umgebungsvariable setzen: `setx RAMEX_MCP_KEY "<langer zufälliger Wert>"`
   (ohne eigenen Schlüssel gilt `api_schluessel` aus `[web]`; ganz ohne Schlüssel nur im geschützten Werksnetz).
3. `web-starten.bat` – die Schnittstelle läuft dann mit.

## LibreChat

In `librechat.yaml`:

```yaml
mcpServers:
  ramex:
    type: streamable-http
    url: http://ramex-server:8080/mcp/
    headers:
      X-Api-Key: "${RAMEX_MCP_KEY}"
      X-Ramex-Benutzer: "{{LIBRECHAT_USER_EMAIL}}"   # wer ändert, steht im Verlauf
    timeout: 60000
    serverInstructions: true
```

`RAMEX_MCP_KEY` in der `.env` von LibreChat eintragen. Ob die Platzhalter für den Benutzer in eurer
LibreChat-Version so heißen, in deren Doku unter „MCP Servers / headers“ prüfen.

**Firmendaten:** Mit einem Cloud-Sprachmodell in LibreChat verlassen Teilenummern, Aufträge und Stände das Werk –
das muss die IT freigeben. Mit einem lokalen Modell (z. B. Ollama) bleibt alles im Werksnetz.

## Testen ohne LibreChat

- Demo starten (`demo-starten.command`), Schnittstelle: `http://localhost:8765/mcp/` (Demo: Ändern erlaubt)
- MCP Inspector: `npx @modelcontextprotocol/inspector` → Transport „Streamable HTTP“, URL wie oben
- Über stdio (z. B. Claude Desktop): `ramex.bat mcp`
