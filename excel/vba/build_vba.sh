#!/usr/bin/env bash
# Régénère excel/vba/vbaProject.bin à partir de FluxHebdo.bas (nécessite le SDK .NET 8 ; EPPlus 4.5.3.3, LGPL).
# N = nombre de feuilles du classeur (un module de document Feuil1…FeuilN par feuille).
set -euo pipefail
cd "$(dirname "$0")"
N=${1:-13}
TMP=$(mktemp -d)
dotnet run --project gen -- "$TMP/vba.xlsm" FluxHebdo.bas $(for i in $(seq 1 "$N"); do printf "Feuil%d " "$i"; done) >/dev/null
unzip -o -q -j "$TMP/vba.xlsm" xl/vbaProject.bin -d .
echo "$N" > vbaProject.sheets
rm -rf "$TMP"
echo "vbaProject.bin régénéré ($N feuilles)"
