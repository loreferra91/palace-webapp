#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
BACKEND_PORT="${BACKEND_PORT:-8000}"
FRONTEND_PORT="${FRONTEND_PORT:-5173}"
PYTHON_BIN="${PYTHON_BIN:-python3}"

cd "${ROOT}"

if command -v lsof >/dev/null 2>&1; then
  for port in "${BACKEND_PORT}" "${FRONTEND_PORT}"; do
    if lsof -nP -iTCP:"${port}" -sTCP:LISTEN >/dev/null 2>&1; then
      echo "La porta ${port} è già occupata. Chiudi la precedente istanza di Palace e riprova."
      exit 1
    fi
  done
fi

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

if [[ ! -x .venv/bin/python ]]; then
  echo "Creo ambiente Python .venv..."
  if ! command -v "${PYTHON_BIN}" >/dev/null 2>&1; then
    echo "Python 3 non trovato. Installa Python 3 e riprova."
    exit 1
  fi
  "${PYTHON_BIN}" -m venv .venv
fi

VENV_PYTHON="${ROOT}/.venv/bin/python"
REQ_STAMP="${ROOT}/.venv/.requirements.sha256"
REQ_HASH="$("${VENV_PYTHON}" -c 'import hashlib,sys; h=hashlib.sha256(); [h.update(open(path,"rb").read()) for path in sys.argv[1:]]; print(h.hexdigest())' requirements.txt constraints.txt)"
if [[ ! -f "${REQ_STAMP}" || "$(cat "${REQ_STAMP}")" != "${REQ_HASH}" ]] || ! "${VENV_PYTHON}" -m pip check >/dev/null 2>&1; then
  "${VENV_PYTHON}" -m pip install -r requirements.txt
  printf '%s\n' "${REQ_HASH}" > "${REQ_STAMP}"
fi

if ! command -v node >/dev/null 2>&1; then
  for candidate in /opt/homebrew/bin/node /usr/local/bin/node "${HOME}/.nvm"/versions/node/*/bin/node; do
    if [[ -x "${candidate}" ]]; then
      PATH="$(dirname "${candidate}"):${PATH}"
      export PATH
      break
    fi
  done
fi
if ! command -v node >/dev/null 2>&1; then
  echo "Node.js non trovato: serve per i nuovi moduli TB OPS. Installa Node.js e riprova."
  exit 1
fi

cleanup() {
  echo
  echo "Fermo Palace..."
  [[ -n "${BACKEND_PID:-}" ]] && kill "${BACKEND_PID}" 2>/dev/null || true
  [[ -n "${FRONTEND_PID:-}" ]] && kill "${FRONTEND_PID}" 2>/dev/null || true
  [[ -n "${BACKUP_PID:-}" ]] && kill "${BACKUP_PID}" 2>/dev/null || true
}
trap cleanup INT TERM EXIT

echo "Avvio backend API..."
"${VENV_PYTHON}" -m uvicorn backend.main:app --host 127.0.0.1 --port "${BACKEND_PORT}" --reload &
BACKEND_PID=$!

echo "Avvio frontend statico..."
(
  cd frontend
  "${VENV_PYTHON}" -m http.server "${FRONTEND_PORT}" --bind 127.0.0.1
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

"${VENV_PYTHON}" scripts/backup_sqlite.py --watch &
BACKUP_PID=$!

if [[ "${PALACE_OPEN_BROWSER:-1}" == "1" ]] && command -v open >/dev/null 2>&1; then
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
