#!/bin/bash
# RAMEX-Demo auf dem Mac starten: im Finder doppelklicken (oder im Terminal ./demo-starten.command).
# Beenden: dieses Fenster schließen oder ctrl+C.
#   ./demo-starten.command --ohne-prozessdaten   -> Hallenplan wie heute in der Firma (ohne PM Quality Live)
cd "$(dirname "$0")" || exit 1
export PYTHONDONTWRITEBYTECODE=1           # iCloud-Ordner: keine .pyc-Dateien schreiben (sonst hängt der Start)
PY="$HOME/.venvs/ramex/bin/python"
[ -x "$PY" ] || PY="$(command -v python3)"
IP="$(ipconfig getifaddr en0 2>/dev/null || ipconfig getifaddr en1 2>/dev/null)"
echo
echo "  RAMEX-Demo"
echo "  Mac:     http://localhost:8765"
[ -n "$IP" ] && echo "  iPhone:  http://$IP:8765   (gleiches WLAN, mit http:// eintippen)"
echo "  Stammdaten-Passwort: demo   ·   Beenden: Fenster schließen oder ctrl+C"
echo
( sleep 4; open "http://localhost:8765" ) &
exec "$PY" -B scripts/demo.py --netz "$@"
