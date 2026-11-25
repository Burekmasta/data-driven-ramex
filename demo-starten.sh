#!/bin/sh
# Startet die RAMEX-Demo unter http://localhost:8765 (Beenden mit Ctrl+C)
cd "$(dirname "$0")/02_software" && exec ~/.venvs/ramex/bin/python scripts/demo.py
