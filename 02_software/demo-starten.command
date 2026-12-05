#!/bin/bash
# RAMEX-Demo auf dem Mac starten: im Finder doppelklicken (oder im Terminal ./demo-starten.command).
# Beenden: dieses Fenster schließen oder ctrl+C.
#   ./demo-starten.command --ohne-prozessdaten   -> Hallenplan wie heute in der Firma (ohne PM Quality Live)
#
# Der Projektordner liegt in iCloud Drive. Python bleibt dort beim Lesen der Quelldateien und beim Schreiben der
# Demo-Datenbank gern hängen, deshalb läuft die Demo aus einer lokalen Kopie in ~/Library/Caches/ramex-demo.
# Die Kopie wird bei jedem Start aktualisiert; gearbeitet wird weiter im Projektordner.
cd "$(dirname "$0")" || exit 1
QUELLE="$(pwd)"
LOKAL="$HOME/Library/Caches/ramex-demo"
ZIEL="$LOKAL/02_software"
OEFFNEN=1
NUR_KOPIE=0
ARGS=()
for a in "$@"; do
  case "$a" in
    --kein-browser) OEFFNEN=0 ;;
    --nur-kopieren) NUR_KOPIE=1 ;;    # nur die lokale Kopie aktualisieren (für die Vorschau in Claude)
    *) ARGS+=("$a") ;;
  esac
done

mkdir -p "$ZIEL/tests"
rsync -a --delete --exclude '__pycache__' --exclude '*.pyc' "$QUELLE/src/" "$ZIEL/src/" || exit 1
rsync -a --delete --exclude '__pycache__' "$QUELLE/scripts/" "$ZIEL/scripts/" || exit 1
cp -f "$QUELLE/tests/conftest.py" "$ZIEL/tests/" && cp -f "$QUELLE/stammdaten.example.toml" "$ZIEL/" || exit 1
ACC="$QUELLE/../01_altsysteme/04_bestandsfuehrung_rohre/Bestandsfuehrung_Rohre.accdb"   # echter Rohrbestand, nur lokal
if [ -f "$ACC" ]; then
  mkdir -p "$LOKAL/01_altsysteme/04_bestandsfuehrung_rohre"
  cp -f "$ACC" "$LOKAL/01_altsysteme/04_bestandsfuehrung_rohre/"
fi

[ "$NUR_KOPIE" = 1 ] && { echo "Lokale Kopie aktualisiert: $ZIEL"; exit 0; }
export PYTHONDONTWRITEBYTECODE=1
PY="$HOME/.venvs/ramex/bin/python"
[ -x "$PY" ] || PY="$(command -v python3)"
IP="$(ipconfig getifaddr en0 2>/dev/null || ipconfig getifaddr en1 2>/dev/null)"
echo
echo "  RAMEX-Demo"
echo "  Mac:     http://localhost:8765"
[ -n "$IP" ] && echo "  iPhone:  http://$IP:8765   (gleiches WLAN, mit http:// eintippen)"
echo "  Stammdaten-Passwort: demo   ·   Beenden: Fenster schließen oder ctrl+C"
echo
[ "$OEFFNEN" = 1 ] && ( sleep 5; open "http://localhost:8765" ) &
cd "$ZIEL" || exit 1
exec "$PY" -B scripts/demo.py --netz "${ARGS[@]}"
