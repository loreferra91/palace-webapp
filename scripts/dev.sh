#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
BACKEND_PORT="${BACKEND_PORT:-8000}"
FRONTEND_PORT="${FRONTEND_PORT:-5173}"
PYTHON_BIN="${PYTHON_BIN:-python3}"

cd "${ROOT}"

if [[ ! -f backend/palace.sqlite3 && -z "${PALACE_ADMIN_PASSWORD:-}" ]]; then
  read -r -s -p "Password iniziale amministratore: " PALACE_ADMIN_PASSWORD
  echo
  if [[ ${#PALACE_ADMIN_PASSWORD} -lt 8 ]]; then
    echo "La password iniziale deve contenere almeno 8 caratteri."
    exit 1
  fi
  export PALACE_ADMIN_PASSWORD
fi

echo "== Palace Webapp dev launcher =="
echo "Cartella: ${ROOT}"
echo "Backend API:  http://127.0.0.1:${BACKEND_PORT}"
echo "Frontend UI:  http://127.0.0.1:${FRONTEND_PORT}"
echo

if [[ ! -d .venv ]]; then
  echo "Creo ambiente Python .venv..."
  "${PYTHON_BIN}" -m venv .venv
fi

# shellcheck disable=SC1091
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

cleanup() {
  echo
  echo "Fermo Palace..."
  [[ -n "${BACKEND_PID:-}" ]] && kill "${BACKEND_PID}" 2>/dev/null || true
  [[ -n "${FRONTEND_PID:-}" ]] && kill "${FRONTEND_PID}" 2>/dev/null || true
}
trap cleanup INT TERM EXIT

echo "Avvio backend API..."
python -m uvicorn backend.main:app --host 127.0.0.1 --port "${BACKEND_PORT}" --reload &
BACKEND_PID=$!

echo "Avvio frontend statico..."
(
  cd frontend
  python3 -m http.server "${FRONTEND_PORT}" --bind 127.0.0.1
) &
FRONTEND_PID=$!

wait_for_url() {
  local label="$1"
  local url="$2"
  local pid="$3"
  local attempts=40
  while (( attempts > 0 )); do
    if ! kill -0 "${pid}" 2>/dev/null; then
      echo "Errore: ${label} si è arrestato durante l'avvio."
      return 1
    fi
    if curl --fail --silent --show-error --max-time 1 "${url}" >/dev/null 2>&1; then
      echo "${label} pronto: ${url}"
      return 0
    fi
    attempts=$((attempts - 1))
    sleep 0.25
  done
  echo "Errore: ${label} non risponde su ${url}."
  return 1
}

wait_for_url "Backend API" "http://127.0.0.1:${BACKEND_PORT}/docs" "${BACKEND_PID}"
wait_for_url "Frontend UI" "http://127.0.0.1:${FRONTEND_PORT}" "${FRONTEND_PID}"

if command -v open >/dev/null 2>&1; then
  open "http://127.0.0.1:${FRONTEND_PORT}"
fi

echo
echo "Webapp avviata."
echo "- Grafica:       http://127.0.0.1:${FRONTEND_PORT}"
echo "- Backend API:   http://127.0.0.1:${BACKEND_PORT}"
echo "- API docs:      http://127.0.0.1:${BACKEND_PORT}/docs"
echo
echo "Accedi con l'amministratore configurato per questa installazione."
echo "Premi CTRL+C per fermare backend e frontend."

wait
