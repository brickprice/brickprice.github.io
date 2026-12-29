#!/usr/bin/env bash
# Aggiorna l'Excel delle minifigure LEGO da BrickLink (macOS/Linux).
cd "$(dirname "$0")" || exit 1
python3 -c "import requests, requests_oauthlib, openpyxl, PIL" 2>/dev/null \
    || python3 -m pip install -r requirements.txt
python3 bricklink_minifigs.py "$@"
