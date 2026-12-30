#!/usr/bin/env bash
# Scarica i JSON gia' pubblicati sul sito in una cartella locale.
# Tutto o niente: se manca anche un solo file la cartella resta vuota
# (primo giro, oppure sito senza dati).
#   uso: restore-data.sh https://brickprice.github.io data/web
set -euo pipefail

site_url="$1"
dest="$2"
files=(metadata.json series.json minifigures.json)

rm -rf "$dest"
mkdir -p "$dest"
for f in "${files[@]}"; do
  if ! curl -fsSL --retry 3 --max-time 60 "$site_url/data/$f" -o "$dest/$f"; then
    echo "Nessun dataset pubblicato completo ($f mancante): parto da zero."
    rm -rf "$dest"
    mkdir -p "$dest"
    exit 0
  fi
done
echo "Ripresi dal sito: ${files[*]}"
