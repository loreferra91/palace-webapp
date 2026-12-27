# Palace Backend

Local FastAPI backend for Palace, using SQLite by default.

## Run

```bash
cd /percorso/del/progetto/palace-webapp
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn backend.main:app --reload
```

The default database is `backend/palace.sqlite3`. Override it with `PALACE_DB_PATH`.

## Initial Administrator

On first startup, set both the administrator email and a private password:

```bash
export PALACE_ADMIN_EMAIL="admin@palace.local"
export PALACE_ADMIN_PASSWORD="choose-a-private-password"
```

The backend refuses to create the first administrator when `PALACE_ADMIN_PASSWORD` is missing. Existing installations are unaffected.

## Accounting source contract

The current cash dashboard reads automatic values from the local Novità/TBOPS modules with a cutoff at the selected operational day. Missing or incomplete sources keep reconciliation in `INCOMPLETE` state; they are not silently replaced by zero. A mutable FICHES balance updated after that day cannot be reconstructed historically and remains incomplete. Workbook literals `M19`, `P14:P18` and `M24:M26` require explicit persisted `cash.*` settings; the Admin screen manages them and every update is audited. `P13`, `P25` and `T16` were approved as irrelevant internal support cells and are excluded from formula version `conta-cassa-approved-2026-v2`.

Each new TBOPS write preserves old and new state in an immutable revision. Admin and Manager can inspect changed rows at `GET /tbops/revisions/{version}`. The legacy endpoints below remain for historical compatibility and do not feed the current cash dashboard.

The verified source registry is documented in `../docs/conta-cassa-source-map.md`.

## Excel history migration preview

`GET /admin/excel-import/preview` audits the configured `PALACE_EXCEL_SOURCE` workbook without writing to SQLite. It returns the source SHA-256, detected date coverage, activity-row counts and structural issues for the eight accounting sheets. The Admin UI exposes the same dry-run report. Database import remains disabled until row-level mappings reconcile with the workbook.

`GET /admin/excel-import/spese-fiches/preview` performs the row-level Spese/Fiches reconciliation. `POST /admin/excel-import/spese-fiches/apply` is Admin-only, requires the preview SHA-256 and writes the 26 verified records atomically. The import ledger prevents duplicates and rejects changed source values for an already imported Excel coordinate.

`GET /admin/cash-settings/preview` also reconciles the nine administrative Conta Cassa literals and the seven cached automatic source cells. `POST /admin/cash-sources/apply` is Admin-only, checksum-guarded and idempotent: it creates only missing settings and appends immutable Excel baselines. A trusted same-day module snapshot always overrides its baseline; all accepted imports are written to the audit log.

`GET /reports/excel/trends` exposes the monthly and weekly VLT and Sport/VR/Ippica trend blocks from `REPORT!G2:L25`. It reads only the latest immutable Excel archive, returns the original source coordinates/formulas and identifies literal versus cached-formula values; it does not merge the historical snapshot with live operational records.

## VLT calculation contract

`POST /vlt/preview` and `POST /vlt` calculate the VLT workbook columns with `Decimal` values on the server. The prior `AS` balance is loaded from the latest snapshot of the latest earlier operational day. Clients cannot submit computed fields or trusted `cash_cells`; a saved VLT snapshot publishes only server-generated `cash_cells.AJ12` and is immutable.

`POST /bar-pos/preview` and `POST /bar-pos` reproduce the BAR/POS/SIGARETTE and DISTRIBUTORE SIGA formulas. The server loads the previous operational day's `POS4 dopo 00:00`, derives the row-384 cumulatives from the latest immutable snapshot per day, publishes trusted `cash_cells.M14/M15`, and exposes the daily/cumulative POS values for Esattore. Client-submitted computed or trusted fields are rejected.

`POST /sport/preview` and `POST /sport` implement the approved `sport-vr-ippica-operational-2026-v2` flow. `F = D-E(previous day)+E` is the accounting daily value sent to Esattore; `I:W` and `AA = I+O+U-K-Q-W` remain informational. New entries are accepted only for today or yesterday, and a missing immediately previous `E` leaves the accounting result incomplete.

`POST /fastbet/preview` and `POST /fastbet` reproduce the daily and cumulative `FASTBET-TICKET STAMPATI` formulas. The backend derives `E=C-D`, `F384=-SUM(F6:F383)`, `H384=E384+F384` and publishes trusted `cash_cells.M16`. Printed VLT tickets remain a separate `J384` cumulative and do not alter the Fastbet drawer balance. Snapshots are immutable and retroactive rewrites are blocked after a later Fastbet day exists.

`POST /esattore/preview` and `POST /esattore` reproduce the ESATTORE period schedules with `Decimal`: VLT settles on Monday/Thursday, Sport on Tuesday, and negative carry follows the original `K/L` and `M/N` formulas. VLT, POS and Sport are server sources; calculated cells cannot be submitted by clients. Completed streams publish trusted `cash_cells.M13` and `cash_cells.M17`.

`POST /refill/preview` and canonical `POST /awp/refills` reproduce `REFILL!D/E/F` and annual row-384 totals with unlimited AWP operations. `ISSUED` feeds FATTI, `RECEIVED` feeds RICEVUTI, and `F384` publishes trusted `cash_cells.M23`. Machines must be active in `/awp/machines`; Refill snapshots are immutable and retroactive rewrites are blocked after a later Refill day exists. `GET /awp/reconciliation?from=...&to=...` reconciles the latest daily snapshots. If any historical Refill record is legacy or invalid, cumulative D384/E384/F384 and M23 fail closed instead of exposing a partial total.

`POST /api/v1/expenses/entries` and `POST /api/v1/chips/movements` register immutable Spese/Fiches movements. The server maps monetary outflows/inflows to Excel columns `C/D`, maps fiches balance/reimbursements to `B2/C2`, and `GET /api/v1/expenses/summary?from=...&to=...` derives `M21=B2-C2` and `M22=C384-D384`. Computed fields are server-managed; corrections use a compensating movement and every accepted or rejected write is audited.

`GET /admin/expenses/legacy-records` lists non-versioned Spese/Fiches records and their current inclusion status. Admin-only `POST /admin/expenses/legacy-records/{id}/disposition` accepts `QUARANTINE` or `RESTORE`, a mandatory reason, explicit confirmation and the expected current status. The original record remains immutable; an append-only disposition ledger determines whether it participates in summaries, ordinary UI lists and CSV exports. Restore also verifies the integrity hash captured at quarantine time.

## Tests

```bash
python3 -m pip install -r requirements-dev.txt
python3 scripts/verify.py
```

## Quick Smoke Test

```bash
TOKEN=$(curl -s http://127.0.0.1:8000/auth/login \
  -H 'content-type: application/json' \
  -d '{"email":"admin@palace.local","password":"<password-configured-at-first-start>"}' | python3 -c 'import json,sys; print(json.load(sys.stdin)["access_token"])')

curl -s http://127.0.0.1:8000/operational-days \
  -H "authorization: Bearer $TOKEN" \
  -H 'content-type: application/json' \
  -d '{"day":"2026-10-09","status":"open","notes":"local test"}'
```
