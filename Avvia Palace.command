#!/bin/zsh
set -e

ROOT="$(cd "$(dirname "$0")" && pwd -P)"
cd "$ROOT"

clear 2>/dev/null || true
echo "======================================"
echo "        Palace Webapp locale"
echo "======================================"
echo ""
echo "Questo comando avvia:"
echo "- Backend API su http://127.0.0.1:8000"
echo "- Frontend grafico su http://127.0.0.1:5173"
echo ""
echo "Se per errore apri http://127.0.0.1:8000 vedrai l'API, non la grafica."
echo "La schermata gestionale è: http://127.0.0.1:5173"
echo ""
echo "Premi CTRL+C in questa finestra per fermare tutto."
echo ""

exec "$ROOT/scripts/dev.sh"
