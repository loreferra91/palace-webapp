from __future__ import annotations

import csv
import hashlib
import hmac
import io
import json
import os
import secrets
import shutil
import sqlite3
import subprocess
from contextlib import asynccontextmanager, contextmanager
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Callable, Iterable, Literal

from fastapi import Depends, FastAPI, HTTPException, Query, Request, Response, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer
from pydantic import BaseModel, Field
from zoneinfo import ZoneInfo

try:
    from .daily_entry import SCHEMAS as DAILY_SCHEMAS, archive_inputs, archive_rows, flatten_payload, entry_payload
    from .bar_pos_engine import BAR_POS_FORMULA_VERSION, add_to_cumulative, calculate_bar_pos, empty_cumulative, manifest as bar_pos_manifest
    from .cash_engine import (
        AUTOMATIC_SOURCE_CONTRACT,
        FORMULA_VERSION,
        COMPATIBLE_CASH_SOURCE_VERSIONS,
        SETTING_SOURCE_CONTRACT,
        calculate_cash,
        manifest as cash_manifest,
    )
    from .esattore_engine import ESATTORE_FORMULA_VERSION, calculate_esattore, manifest as esattore_manifest, settlement_windows
    from .excel_history_import import IMPORT_VERSION as EXCEL_HISTORY_IMPORT_VERSION, preview_excel_history
    from .excel_import_audit import audit_excel_history, preview_cash_setting_literals
    from .excel_spese_import import IMPORT_VERSION as SPESE_IMPORT_VERSION, preview_spese_fiches_import
    from .expenses_engine import EXPENSES_FORMULA_VERSION, calculate_chips_movement, calculate_expense_entry, manifest as expenses_manifest, summarize_expenses
    from .fastbet_engine import FASTBET_FORMULA_VERSION, add_to_cumulative as add_fastbet_cumulative, calculate_fastbet, empty_cumulative as empty_fastbet_cumulative, manifest as fastbet_manifest
    from .refill_engine import REFILL_FORMULA_VERSION, add_to_cumulative as add_refill_cumulative, calculate_refill, empty_cumulative as empty_refill_cumulative, manifest as refill_manifest
    from .sport_engine import SPORT_FORMULA_VERSION, SPORT_REPORT_COMPATIBLE_VERSIONS, calculate_sport, manifest as sport_manifest
    from .vlt_engine import VLT_FORMULA_VERSION, calculate_vlt
except ImportError:  # Support direct execution from backend/ during local tests.
    from daily_entry import SCHEMAS as DAILY_SCHEMAS, archive_inputs, archive_rows, flatten_payload, entry_payload
    from bar_pos_engine import BAR_POS_FORMULA_VERSION, add_to_cumulative, calculate_bar_pos, empty_cumulative, manifest as bar_pos_manifest
    from cash_engine import (
        AUTOMATIC_SOURCE_CONTRACT,
        FORMULA_VERSION,
        COMPATIBLE_CASH_SOURCE_VERSIONS,
        SETTING_SOURCE_CONTRACT,
        calculate_cash,
        manifest as cash_manifest,
    )
    from esattore_engine import ESATTORE_FORMULA_VERSION, calculate_esattore, manifest as esattore_manifest, settlement_windows
    from excel_history_import import IMPORT_VERSION as EXCEL_HISTORY_IMPORT_VERSION, preview_excel_history
    from excel_import_audit import audit_excel_history, preview_cash_setting_literals
    from excel_spese_import import IMPORT_VERSION as SPESE_IMPORT_VERSION, preview_spese_fiches_import
    from expenses_engine import EXPENSES_FORMULA_VERSION, calculate_chips_movement, calculate_expense_entry, manifest as expenses_manifest, summarize_expenses
    from fastbet_engine import FASTBET_FORMULA_VERSION, add_to_cumulative as add_fastbet_cumulative, calculate_fastbet, empty_cumulative as empty_fastbet_cumulative, manifest as fastbet_manifest
    from refill_engine import REFILL_FORMULA_VERSION, add_to_cumulative as add_refill_cumulative, calculate_refill, empty_cumulative as empty_refill_cumulative, manifest as refill_manifest
    from sport_engine import SPORT_FORMULA_VERSION, SPORT_REPORT_COMPATIBLE_VERSIONS, calculate_sport, manifest as sport_manifest
    from vlt_engine import VLT_FORMULA_VERSION, calculate_vlt


BASE_DIR = Path(__file__).resolve().parent
DATABASE_PATH = Path(os.getenv("PALACE_DB_PATH", BASE_DIR / "palace.sqlite3"))
EXCEL_SOURCE_PATH = Path(os.getenv("PALACE_EXCEL_SOURCE", BASE_DIR.parent / "Contabilità Palace 2026.xlsx"))
SESSION_TTL_HOURS = int(os.getenv("PALACE_SESSION_TTL_HOURS", "12"))
LOGIN_FAILURE_LIMIT = 5
LOGIN_WINDOW = timedelta(minutes=5)
TBOPS_CALL_LIMIT = 120
TBOPS_CALL_WINDOW = timedelta(minutes=1)
TBOPS_ARGS_MAX_BYTES = 128 * 1024

DEFAULT_ADMIN_EMAIL = os.getenv("PALACE_ADMIN_EMAIL", "admin@palace.local")
DEFAULT_ADMIN_PASSWORD = os.getenv("PALACE_ADMIN_PASSWORD")

ROLE_ADMIN = "admin"
ROLE_MANAGER = "manager"
ROLE_OPERATOR = "operator"

MODULE_TABLES = {
    # Core sheets / tabs from Contabilità Palace 2026.xlsx.
    "cash": "cash_records",                         # CONTA CASSA
    "vlt": "vlt_records",                           # VLT
    "sport": "sport_records",                       # SPORT-VR-IPPICA
    "fastbet": "fastbet_records",                   # FASTBET-TICKET STAMPATI / PROFITTO FASTBET
    "bar-pos": "bar_pos_sigarette_records",         # BAR - POS - SIGARETTE, without stock/magazzino UI
    "bar-fastbet": "bar_fastbet_records",           # Legacy prototype endpoint kept for compatibility
    "esattore": "esattore_records",                 # ESATTORE
    "refill": "refill_records",                     # REFILL
    "spese-fiches": "expenses_records",             # SPESE $ FICHES
    "spese": "expenses_records",                    # Alias
    "expenses": "expenses_records",                 # Alias / previous API name
}

MODULE_LABELS = {
    "cash": "Conta Cassa",
    "vlt": "VLT",
    "sport": "Sport/VR/Ippica",
    "fastbet": "Fastbet",
    "bar-pos": "Bar/POS/Sigarette",
    "bar-fastbet": "Bar/Fastbet legacy",
    "esattore": "Esattore",
    "refill": "Refill",
    "spese-fiches": "Spese/Fiches",
    "spese": "Spese/Fiches",
    "expenses": "Spese/Fiches",
}

REPORT_KPI_VERSION = "palace-operational-report-v1"
EXCEL_REPORT_VLT_VERSION = "report-vlt-excel-2026-v1"
EXCEL_REPORT_SPORT_VERSION = "report-sport-excel-2026-v1"
EXCEL_REPORT_BAR_TABACCHI_VERSION = "report-bar-tabacchi-excel-2026-v1"
EXCEL_REPORT_TRENDS_VERSION = "report-trends-excel-archive-2026-v1"
REPORT_SNAPSHOT_MODULES = frozenset({"cash", "vlt", "sport", "fastbet", "bar-pos", "esattore", "refill"})
REPORT_MODULES = ("cash", "vlt", "sport", "fastbet", "bar-pos", "esattore", "refill", "spese-fiches")
TBOPS_SHEETS = {
    "VLT": ("vlt", "VLT"),
    "REFILL": ("refill", "Refill"),
    "REFILL_RICEVUTI": ("refill", "Refill ricevuti"),
    "ESATTORE": ("esattore", "Esattore"),
    "BAR_POS": ("bar", "Bar/POS/Sigarette"),
    "DISTRIBUTORE_SIGA": ("siga", "Distributore sigarette"),
    "SPORT_VR_IPPICA": ("sport", "Sport/VR/Ippica"),
    "FASTBET": ("fastbet", "Fastbet"),
    "GRATTA_VINCI": ("gv", "Gratta & Vinci"),
    "SPESE": ("spese", "Spese"),
    "FICHES": ("spese", "Fiches"),
    "CONTA_CASSA": ("cassa", "Conta Cassa modulo"),
}
TBOPS_SAVE_MODULES = {
    "salvaVlt": "vlt", "salvaRefill": "refill", "salvaEsattore": "esattore",
    "salvaBarPos": "bar", "salvaDistr": "siga", "salvaSportFase": "sport",
    "salvaFastbet": "fastbet", "salvaGv": "gv", "salvaSpese": "spese",
    "salvaCassa": "cassa",
}
VLT_REPORT_PRODUCTS = (
    ("novomatic", "NOVO", ("bill_in", "total_payout", "bet"), (("I384", "L384"), ("J384", "M384"), ("K384", "N384"))),
    ("spielo", "SPIELO", ("incasso_den", "paga", "bet"), (("P384", "S384"), ("Q384", "T384"), ("R384", "U384"))),
    ("inspired", "INSPIRED", ("banconote_in", "biglietti_riscossi", "bet"), (("W384", "Z384"), ("X384", "AA384"), ("Y384", "AB384"))),
    ("wmg", "WMG", ("note_in", "total_paid", "total_bet"), (("AD384", "AG384"), ("AE384", "AH384"), ("AF384", "AI384"))),
    ("ares", "ARES/NEXT", ("bill_in", "redeemed_tickets", "total_bet"), (("AK384", "AN384"), ("AL384", "AO384"), ("AM384", "AP384"))),
)
SPORT_REPORT_PRODUCTS = (
    ("sport", "SPORT", "I", "K", "C17", "D17"),
    ("ippica", "IPPICA", "U", "W", "C18", "D18"),
    ("virtual", "VIRTUAL", "O", "Q", "C19", "D19"),
)
REPORT_TREND_GROUPS = (
    {
        "key": "vlt_monthly",
        "title": "VLT mensile",
        "period_kind": "month",
        "period_column": "G",
        "primary_label": "Bill In",
        "primary_rows": (5, 6, 7),
        "secondary_label": "Netwin",
        "secondary_rows": (11, 12, 13),
        "value_column": "H",
        "source_range": "REPORT!G5:H13",
    },
    {
        "key": "vlt_weekly",
        "title": "VLT settimanale",
        "period_kind": "week",
        "period_column": "K",
        "primary_label": "Bill In",
        "primary_rows": (5, 6, 7),
        "secondary_label": "Netwin",
        "secondary_rows": (11, 12, 13),
        "value_column": "L",
        "source_range": "REPORT!J5:L13",
    },
    {
        "key": "sport_monthly",
        "title": "Sport/VR/Ippica mensile",
        "period_kind": "month",
        "period_column": "G",
        "primary_label": "Bet",
        "primary_rows": (17, 18, 19),
        "secondary_label": "Netwin",
        "secondary_rows": (23, 24, 25),
        "value_column": "H",
        "source_range": "REPORT!G17:H25",
    },
    {
        "key": "sport_weekly",
        "title": "Sport/VR/Ippica settimanale",
        "period_kind": "week",
        "period_column": "K",
        "primary_label": "Bet",
        "primary_rows": (17, 18, 19),
        "secondary_label": "Netwin",
        "secondary_rows": (23, 24, 25),
        "value_column": "L",
        "source_range": "REPORT!J17:L25",
    },
)

@asynccontextmanager
async def lifespan(_app: FastAPI):
    init_db()
    yield


app = FastAPI(title="Palace Backend", version="0.3.0", lifespan=lifespan)
app.add_middleware(
    CORSMiddleware,
    allow_origins=os.getenv("PALACE_CORS_ORIGINS", "http://127.0.0.1:5173,http://localhost:5173").split(","),
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

bearer_scheme = HTTPBearer(auto_error=False)


class LoginRequest(BaseModel):
    email: str = Field(min_length=3, pattern=r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
    password: str = Field(min_length=1)


class TokenResponse(BaseModel):
    access_token: str
    token_type: Literal["bearer"] = "bearer"
    expires_at: datetime
    user: dict[str, Any]


class UserCreate(BaseModel):
    name: str = Field(min_length=1)
    email: str = Field(min_length=3, pattern=r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
    password: str = Field(min_length=6)
    role: Literal["admin", "manager", "operator"] = ROLE_OPERATOR
    is_active: bool = True


class UserUpdate(BaseModel):
    name: str | None = None
    password: str | None = Field(default=None, min_length=6)
    role: Literal["admin", "manager", "operator"] | None = None
    is_active: bool | None = None


class OperationalDayCreate(BaseModel):
    day: date
    status: Literal["open", "closed"] = "open"
    notes: str | None = None


class OperationalDayUpdate(BaseModel):
    day: date | None = None
    status: Literal["open", "closed"] | None = None
    notes: str | None = None


class ModuleRecordCreate(BaseModel):
    operational_day_id: int
    amount: float | None = None
    payload: dict[str, Any] = Field(default_factory=dict)
    daily_version: int | None = Field(default=None, ge=1)
    daily_snapshot_id: int | None = None


class ModuleRecordUpdate(BaseModel):
    operational_day_id: int | None = None
    amount: float | None = None
    payload: dict[str, Any] | None = None


class SettingUpdate(BaseModel):
    value: Any


class CashSettingsBatchUpdate(BaseModel):
    values: dict[str, Any] = Field(min_length=1)
    confirm: Literal[True]
    source_sha256: str = Field(min_length=64, max_length=64, pattern=r"^[0-9a-f]{64}$")


class AuditEventCreate(BaseModel):
    action: str
    section: str
    field: str
    old_value: Any = None
    new_value: Any = None
    metadata: dict[str, Any] = Field(default_factory=dict)


class CashPreviewRequest(BaseModel):
    operational_day_id: int
    fields: dict[str, Any] = Field(default_factory=dict)


class VltPreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class BarPosPreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class EsattorePreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class SportPreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class FastbetPreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class RefillPreviewRequest(BaseModel):
    operational_day_id: int
    payload: dict[str, Any] = Field(default_factory=dict)


class ExpensesPreviewRequest(BaseModel):
    operational_day_id: int
    record_kind: Literal["EXPENSE_ENTRY", "CHIPS_MOVEMENT"]
    payload: dict[str, Any] = Field(default_factory=dict)


class ExcelImportApplyRequest(BaseModel):
    source_sha256: str = Field(min_length=64, max_length=64, pattern=r"^[0-9a-f]{64}$")
    confirm: Literal[True]


class ExpenseLegacyDispositionRequest(BaseModel):
    action: str
    expected_status: str
    reason: str = ""
    confirm: bool = False


class AwpMachineCreate(BaseModel):
    machine_code: str = Field(min_length=1, max_length=80)
    location: str = Field(default="", max_length=160)
    active: bool = True


class AwpMachineUpdate(BaseModel):
    location: str | None = Field(default=None, max_length=160)
    active: bool | None = None


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


def iso_now() -> str:
    return utcnow().isoformat()


@contextmanager
def db() -> Iterable[sqlite3.Connection]:
    DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def row_to_dict(row: sqlite3.Row | None) -> dict[str, Any] | None:
    if row is None:
        return None
    data = dict(row)
    for key in ("payload", "old_value", "new_value", "request_metadata", "value"):
        if key in data and isinstance(data[key], str):
            try:
                data[key] = json.loads(data[key])
            except json.JSONDecodeError:
                pass
    return data


def hash_password(password: str, salt: str | None = None) -> str:
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 210_000)
    return f"pbkdf2_sha256${salt}${digest.hex()}"


def verify_password(password: str, password_hash: str) -> bool:
    try:
        algorithm, salt, _expected = password_hash.split("$", 2)
    except ValueError:
        return False
    if algorithm != "pbkdf2_sha256":
        return False
    return hmac.compare_digest(hash_password(password, salt), password_hash)


def public_user(row: sqlite3.Row | dict[str, Any]) -> dict[str, Any]:
    data = dict(row)
    data.pop("password_hash", None)
    return data


def request_metadata(request: Request) -> dict[str, Any]:
    return {
        "method": request.method,
        "path": str(request.url.path),
        "client": request.client.host if request.client else None,
        "user_agent": request.headers.get("user-agent"),
    }


def write_audit(
    conn: sqlite3.Connection,
    *,
    user_id: int | None,
    action: str,
    entity_table: str,
    record_id: int | str | None,
    old_value: dict[str, Any] | None,
    new_value: dict[str, Any] | None,
    request: Request,
) -> None:
    conn.execute(
        """
        INSERT INTO audit_log (
            user_id, action, entity_table, record_id, old_value, new_value,
            request_metadata, created_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            user_id,
            action,
            entity_table,
            str(record_id) if record_id is not None else None,
            json.dumps(old_value, default=str) if old_value is not None else None,
            json.dumps(new_value, default=str) if new_value is not None else None,
            json.dumps(request_metadata(request), default=str),
            iso_now(),
        ),
    )


def write_validation_failure(
    conn: sqlite3.Connection,
    *,
    user_id: int,
    entity_table: str,
    record_id: int | str | None,
    details: dict[str, Any],
    request: Request,
) -> None:
    """Persist rejected input even when the surrounding request rolls back."""
    write_audit(
        conn,
        user_id=user_id,
        action="validation_failed",
        entity_table=entity_table,
        record_id=record_id,
        old_value=None,
        new_value=details,
        request=request,
    )
    conn.commit()


def init_db() -> None:
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK (role IN ('admin', 'manager', 'operator')),
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS sessions (
                token TEXT PRIMARY KEY,
                user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
                expires_at TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS login_attempts (
                attempt_key TEXT PRIMARY KEY,
                failures INTEGER NOT NULL,
                window_started_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tbops_call_windows (
                user_id INTEGER PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
                calls INTEGER NOT NULL,
                window_started_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS operational_days (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                day TEXT NOT NULL UNIQUE,
                status TEXT NOT NULL CHECK (status IN ('open', 'closed')),
                notes TEXT,
                created_by INTEGER REFERENCES users(id),
                updated_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL,
                updated_by INTEGER REFERENCES users(id),
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS cash_source_baselines (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                coordinate TEXT NOT NULL,
                module TEXT NOT NULL,
                value TEXT NOT NULL,
                source_sheet TEXT NOT NULL,
                source_cell TEXT NOT NULL,
                source_formula TEXT NOT NULL,
                source_sha256 TEXT NOT NULL,
                created_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL,
                UNIQUE(coordinate, source_sha256)
            );

            CREATE INDEX IF NOT EXISTS idx_cash_source_baselines_latest
                ON cash_source_baselines (coordinate, id DESC);

            CREATE TRIGGER IF NOT EXISTS cash_source_baselines_no_update
            BEFORE UPDATE ON cash_source_baselines
            BEGIN
                SELECT RAISE(ABORT, 'cash source baselines are immutable');
            END;

            CREATE TRIGGER IF NOT EXISTS cash_source_baselines_no_delete
            BEFORE DELETE ON cash_source_baselines
            BEGIN
                SELECT RAISE(ABORT, 'cash source baselines are immutable');
            END;

            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER REFERENCES users(id),
                action TEXT NOT NULL,
                entity_table TEXT NOT NULL,
                record_id TEXT,
                old_value TEXT,
                new_value TEXT,
                request_metadata TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TRIGGER IF NOT EXISTS audit_log_no_update
            BEFORE UPDATE ON audit_log
            BEGIN
                SELECT RAISE(ABORT, 'audit log is append-only');
            END;

            CREATE TRIGGER IF NOT EXISTS audit_log_no_delete
            BEFORE DELETE ON audit_log
            BEGIN
                SELECT RAISE(ABORT, 'audit log is append-only');
            END;

            CREATE TABLE IF NOT EXISTS excel_import_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                module TEXT NOT NULL,
                source_key TEXT NOT NULL,
                source_sha256 TEXT NOT NULL,
                record_hash TEXT NOT NULL,
                target_table TEXT NOT NULL,
                target_id INTEGER NOT NULL,
                created_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL,
                UNIQUE(module, source_key)
            );

            CREATE TABLE IF NOT EXISTS daily_entry_drafts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                module TEXT NOT NULL,
                day TEXT NOT NULL,
                version INTEGER NOT NULL,
                values_json TEXT NOT NULL,
                created_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL,
                UNIQUE(module, day, version)
            );
            CREATE TABLE IF NOT EXISTS excel_history_imports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_file TEXT NOT NULL,
                source_sha256 TEXT NOT NULL UNIQUE,
                import_version TEXT NOT NULL,
                sheet_count INTEGER NOT NULL,
                row_count INTEGER NOT NULL,
                cell_count INTEGER NOT NULL,
                excluded_sheets TEXT NOT NULL,
                created_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS excel_history_rows (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                import_id INTEGER NOT NULL REFERENCES excel_history_imports(id) ON DELETE RESTRICT,
                sheet_name TEXT NOT NULL,
                sheet_index INTEGER NOT NULL,
                sheet_state TEXT NOT NULL,
                row_number INTEGER NOT NULL,
                values_json TEXT NOT NULL,
                formulas_json TEXT NOT NULL,
                record_hash TEXT NOT NULL,
                UNIQUE(import_id, sheet_name, row_number)
            );

            CREATE INDEX IF NOT EXISTS idx_excel_history_rows_lookup
                ON excel_history_rows (import_id, sheet_index, row_number);

            CREATE TRIGGER IF NOT EXISTS excel_history_imports_no_update
            BEFORE UPDATE ON excel_history_imports
            BEGIN
                SELECT RAISE(ABORT, 'excel history imports are immutable');
            END;

            CREATE TRIGGER IF NOT EXISTS excel_history_imports_no_delete
            BEFORE DELETE ON excel_history_imports
            BEGIN
                SELECT RAISE(ABORT, 'excel history imports are immutable');
            END;

            CREATE TRIGGER IF NOT EXISTS excel_history_rows_no_update
            BEFORE UPDATE ON excel_history_rows
            BEGIN
                SELECT RAISE(ABORT, 'excel history rows are immutable');
            END;

            CREATE TRIGGER IF NOT EXISTS excel_history_rows_no_delete
            BEFORE DELETE ON excel_history_rows
            BEGIN
                SELECT RAISE(ABORT, 'excel history rows are immutable');
            END;

            CREATE TABLE IF NOT EXISTS expense_record_dispositions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                expense_record_id INTEGER NOT NULL REFERENCES expenses_records(id),
                action TEXT NOT NULL CHECK (action IN ('QUARANTINE', 'RESTORE')),
                reason TEXT NOT NULL CHECK (length(trim(reason)) BETWEEN 1 AND 500),
                record_hash TEXT NOT NULL CHECK (length(record_hash) = 64),
                created_by INTEGER NOT NULL REFERENCES users(id),
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_expense_record_dispositions_latest
                ON expense_record_dispositions (expense_record_id, id DESC);

            CREATE TRIGGER IF NOT EXISTS expense_record_dispositions_no_update
            BEFORE UPDATE ON expense_record_dispositions
            BEGIN
                SELECT RAISE(ABORT, 'expense dispositions are append-only');
            END;

            CREATE TRIGGER IF NOT EXISTS expense_record_dispositions_no_delete
            BEFORE DELETE ON expense_record_dispositions
            BEGIN
                SELECT RAISE(ABORT, 'expense dispositions are append-only');
            END;

            CREATE TABLE IF NOT EXISTS awp_machines (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                machine_code TEXT NOT NULL UNIQUE,
                location TEXT NOT NULL DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1,
                created_by INTEGER REFERENCES users(id),
                updated_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tbops_state (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                version INTEGER NOT NULL,
                sheets_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS tbops_revisions (
                version INTEGER PRIMARY KEY,
                action TEXT NOT NULL,
                old_state_json TEXT NOT NULL,
                new_state_json TEXT NOT NULL,
                old_sha256 TEXT NOT NULL,
                new_sha256 TEXT NOT NULL,
                created_by INTEGER REFERENCES users(id),
                created_at TEXT NOT NULL
            );

            CREATE TRIGGER IF NOT EXISTS tbops_revisions_no_update
            BEFORE UPDATE ON tbops_revisions
            BEGIN
                SELECT RAISE(ABORT, 'TBOPS revisions are immutable');
            END;

            CREATE TRIGGER IF NOT EXISTS tbops_revisions_no_delete
            BEFORE DELETE ON tbops_revisions
            BEGIN
                SELECT RAISE(ABORT, 'TBOPS revisions are immutable');
            END;
            """
        )
        for table in sorted(set(MODULE_TABLES.values())):
            conn.execute(
                f"""
                CREATE TABLE IF NOT EXISTS {table} (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    operational_day_id INTEGER NOT NULL REFERENCES operational_days(id),
                    amount REAL,
                    payload TEXT NOT NULL,
                    created_by INTEGER REFERENCES users(id),
                    updated_by INTEGER REFERENCES users(id),
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
        admin_exists = conn.execute("SELECT id FROM users WHERE email = ?", (DEFAULT_ADMIN_EMAIL,)).fetchone()
        if admin_exists is None:
            if not DEFAULT_ADMIN_PASSWORD:
                raise RuntimeError(
                    "PALACE_ADMIN_PASSWORD is required to create the first administrator. "
                    "Existing installations are not affected."
                )
            now = iso_now()
            conn.execute(
                """
                INSERT INTO users (name, email, password_hash, role, is_active, created_at, updated_at)
                VALUES (?, ?, ?, ?, 1, ?, ?)
                """,
                ("Local Admin", DEFAULT_ADMIN_EMAIL, hash_password(DEFAULT_ADMIN_PASSWORD), ROLE_ADMIN, now, now),
            )


def get_current_user(
    credentials: HTTPAuthorizationCredentials | None = Depends(bearer_scheme),
) -> dict[str, Any]:
    if credentials is None or credentials.scheme.lower() != "bearer":
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Missing bearer token",
            headers={"WWW-Authenticate": "Bearer"},
        )
    with db() as conn:
        row = conn.execute(
            """
            SELECT users.*
            FROM sessions
            JOIN users ON users.id = sessions.user_id
            WHERE sessions.token = ? AND sessions.expires_at > ?
            """,
            (credentials.credentials, iso_now()),
        ).fetchone()
    if row is None or not row["is_active"]:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Invalid or expired token",
            headers={"WWW-Authenticate": "Bearer"},
        )
    return public_user(row)


def require_roles(*roles: str) -> Callable[[dict[str, Any]], dict[str, Any]]:
    def dependency(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
        if user["role"] not in roles:
            raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail="Insufficient role")
        return user

    return dependency


def get_row_or_404(conn: sqlite3.Connection, table: str, record_id: int) -> dict[str, Any]:
    row = conn.execute(f"SELECT * FROM {table} WHERE id = ?", (record_id,)).fetchone()
    data = row_to_dict(row)
    if data is None:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Record not found")
    return data


def assert_operational_day_exists(conn: sqlite3.Connection, operational_day_id: int) -> None:
    if conn.execute("SELECT id FROM operational_days WHERE id = ?", (operational_day_id,)).fetchone() is None:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Unknown operational_day_id")


def assert_operational_day_open(conn: sqlite3.Connection, operational_day_id: int) -> dict[str, Any]:
    row = conn.execute("SELECT * FROM operational_days WHERE id = ?", (operational_day_id,)).fetchone()
    if row is None:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Unknown operational_day_id")
    day = row_to_dict(row) or {}
    if day.get("status") != "open":
        raise HTTPException(status_code=status.HTTP_409_CONFLICT, detail="Operational day is closed")
    return day


def latest_payload_for_day(conn: sqlite3.Connection, table: str, operational_day_id: int) -> dict[str, Any] | None:
    row = conn.execute(
        f"SELECT payload FROM {table} WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
        (operational_day_id,),
    ).fetchone()
    if row is None:
        return None
    try:
        return json.loads(row["payload"])
    except (json.JSONDecodeError, TypeError):
        return None


def previous_vlt_source(conn: sqlite3.Connection, operational_day_id: int) -> tuple[dict[str, Any] | None, str | None]:
    current = conn.execute("SELECT day FROM operational_days WHERE id = ?", (operational_day_id,)).fetchone()
    if current is None:
        return None, None
    row = conn.execute(
        """
        SELECT r.payload, d.day
        FROM vlt_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day < ?
        ORDER BY d.day DESC, r.id DESC
        LIMIT 1
        """,
        (current["day"],),
    ).fetchone()
    if row is None:
        previous_day = (date.fromisoformat(current["day"]) - timedelta(days=1)).isoformat()
        archived = archive_rows(conn, "VLT", on=previous_day)
        if len(archived) == 1:
            value = archived[0]["values"].get("AS")
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                return {"bill_ticket_after": value}, previous_day
        return None, None
    try:
        payload = json.loads(row["payload"])
    except (json.JSONDecodeError, TypeError):
        return None, row["day"]
    bill_ticket_after = nested_number(payload, ("computed", "bill_ticket_after"), ("excel_cells", "AS"))
    if bill_ticket_after is None:
        return None, row["day"]
    return {"bill_ticket_after": bill_ticket_after}, row["day"]


VLT_SERVER_MANAGED_KEYS = frozenset({
    "computed", "excel_cells", "previous_day_after", "status", "missing_sources",
    "cash_cells", "cash_cells_origin", "cash_formula_version", "vlt_formula_version",
    "esattore_cells", "esattore_cells_origin",
})

BAR_POS_SERVER_MANAGED_KEYS = frozenset({
    "raw_inputs", "computed", "excel_cells", "excel_totals", "cumulative",
    "previous_day_after", "status", "missing_sources", "cash_cells",
    "cash_cells_origin", "cash_formula_version", "esattore_cells",
    "esattore_cells_origin", "bar_pos_formula_version", "module", "module_label",
})

SPORT_SERVER_MANAGED_KEYS = frozenset({
    "raw_inputs", "computed", "excel_cells", "reconciliation", "status",
    "missing_sources", "esattore_cells", "esattore_cells_origin",
    "sport_formula_version", "module", "module_label",
    "previous_operator_current", "source_provenance",
})

FASTBET_SERVER_MANAGED_KEYS = frozenset({
    "raw_inputs", "computed", "excel_cells", "excel_totals", "cumulative",
    "status", "missing_sources", "cash_cells", "cash_cells_origin",
    "cash_formula_version", "fastbet_formula_version", "module", "module_label",
})

REFILL_SERVER_MANAGED_KEYS = frozenset({
    "raw_inputs", "raw_totals", "computed", "excel_cells", "excel_totals",
    "cumulative", "status", "missing_sources", "cash_cells",
    "cash_cells_origin", "cash_formula_version", "refill_formula_version",
    "module", "module_label", "source_provenance",
})

EXPENSES_SERVER_MANAGED_KEYS = frozenset({
    "expenses_formula_version", "record_kind", "raw_input", "computed",
    "excel_cells", "excel_totals", "cash_cells", "cash_cells_origin",
    "cash_formula_version", "status", "missing_sources", "module", "module_label",
})

ESATTORE_SERVER_MANAGED_KEYS = frozenset({
    "raw_inputs", "computed", "excel_cells", "excel_totals", "settlement_windows",
    "last_settlements", "stream_status", "status", "missing_sources", "cash_cells",
    "cash_cells_origin", "cash_formula_version", "source_provenance",
    "esattore_formula_version", "module", "module_label", "vlt", "pos", "g_vlt",
    "g_sport", "versa_vlt", "versa_sport", "carry_precedente",
})


def previous_sport_operator_current(
    conn: sqlite3.Connection,
    day: str,
) -> tuple[Any, str | None]:
    row = conn.execute(
        """
        SELECT r.payload, d.day
        FROM sport_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day = ?
        ORDER BY r.id DESC
        LIMIT 1
        """,
        ((date.fromisoformat(day) - timedelta(days=1)).isoformat(),),
    ).fetchone()
    if row is None:
        previous_day = (date.fromisoformat(day) - timedelta(days=1)).isoformat()
        values, _ = archive_inputs(conn, "sport", previous_day)
        value = values.get("operator_current")
        return value, previous_day if value is not None else None
    try:
        payload = json.loads(row["payload"])
    except (json.JSONDecodeError, TypeError):
        return None, row["day"]
    if payload.get("sport_formula_version") != SPORT_FORMULA_VERSION:
        return None, row["day"]
    raw = payload.get("raw_inputs") if isinstance(payload.get("raw_inputs"), dict) else {}
    return raw.get("operator_current"), row["day"]


def calculate_sport_for_day(
    conn: sqlite3.Connection,
    operational_day_id: int,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & SPORT_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi Sport/VR/Ippica gestiti dal server: {', '.join(forbidden)}")
    previous_current, previous_day = previous_sport_operator_current(conn, day)
    result = calculate_sport(raw_payload, previous_operator_current=previous_current)
    return {
        **result,
        "date": day,
        "gg": day,
        "reference": str(raw_payload.get("reference", "")),
        "notes": str(raw_payload.get("notes", "")),
        "previous_operator_day": previous_day,
        "source_provenance": {
            "F": "D corrente - E giornata precedente + E corrente",
            "AA": "informativo: sport/virtual/ippica netti meno pagati",
            "F.previous_E": previous_day or "nessuna giornata precedente convalidata",
        },
        "esattore_cells_origin": "server",
        "module": "sport",
        "module_label": MODULE_LABELS["sport"],
    }


def palace_business_today() -> date:
    configured = os.getenv("PALACE_BUSINESS_TODAY", "").strip()
    return date.fromisoformat(configured) if configured else datetime.now(ZoneInfo("Europe/Rome")).date()


def assert_sport_entry_day_allowed(day: str) -> None:
    selected = date.fromisoformat(day)
    today_value = palace_business_today()
    allowed = {today_value + timedelta(days=offset) for offset in (-1, 0, 1)}
    if selected not in allowed:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail={
                "message": "Sport/VR/Ippica consente inserimenti soltanto per ieri, oggi o domani",
                "allowed_days": sorted(item.isoformat() for item in allowed),
            },
        )


def fastbet_history(conn: sqlite3.Connection, day: str) -> tuple[dict[str, str], bool]:
    rows = conn.execute(
        """
        SELECT r.payload, d.day
        FROM fastbet_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day < ?
          AND r.id = (
              SELECT MAX(r2.id)
              FROM fastbet_records r2
              WHERE r2.operational_day_id = r.operational_day_id
          )
        ORDER BY d.day, r.id
        """,
        (day,),
    ).fetchall()
    cumulative = empty_fastbet_cumulative()
    trusted = True
    live_days = {row["day"] for row in rows}
    archived_rows = {"FASTBET-TICKET STAMPATI": archive_rows(conn, "FASTBET-TICKET STAMPATI", before=day)}
    archived_days = [row["day"] for row in archived_rows["FASTBET-TICKET STAMPATI"]]
    if len(archived_days) != len(set(archived_days)):
        trusted = False
    for archived_day in sorted(set(archived_days) - live_days):
        raw, _ = archive_inputs(conn, "fastbet", archived_day, archived_rows)
        cumulative = add_fastbet_cumulative(cumulative, raw)
    for row in rows:
        try:
            saved = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            trusted = False
            continue
        raw = saved.get("raw_inputs")
        if saved.get("fastbet_formula_version") != FASTBET_FORMULA_VERSION or not isinstance(raw, dict):
            trusted = False
            continue
        cumulative = add_fastbet_cumulative(cumulative, raw)
    return cumulative, trusted


def calculate_fastbet_for_day(
    conn: sqlite3.Connection,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & FASTBET_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi Fastbet gestiti dal server: {', '.join(forbidden)}")
    cumulative, trusted = fastbet_history(conn, day)
    result = calculate_fastbet(raw_payload, prior_cumulative=cumulative, cumulative_is_trusted=trusted)
    return {
        **result,
        "date": day,
        "gg": day,
        "reference": str(raw_payload.get("reference", "")),
        "notes": str(raw_payload.get("notes", "")),
        "cash_cells_origin": "server",
        "cash_formula_version": FORMULA_VERSION,
        "module": "fastbet",
        "module_label": MODULE_LABELS["fastbet"],
    }


def refill_history(conn: sqlite3.Connection, day: str) -> tuple[dict[str, str], bool]:
    accounting_year = day[:4]
    rows = conn.execute(
        """
        SELECT r.payload
        FROM refill_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day < ?
          AND substr(d.day, 1, 4) = ?
          AND r.id = (
              SELECT MAX(r2.id)
              FROM refill_records r2
              WHERE r2.operational_day_id = r.operational_day_id
          )
        ORDER BY d.day, r.id
        """,
        (day, accounting_year),
    ).fetchall()
    cumulative = empty_refill_cumulative()
    trusted = True
    for row in rows:
        try:
            saved = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            trusted = False
            continue
        raw_totals = saved.get("raw_totals")
        if saved.get("refill_formula_version") != REFILL_FORMULA_VERSION or not isinstance(raw_totals, dict):
            trusted = False
            continue
        cumulative = add_refill_cumulative(cumulative, raw_totals)
    return cumulative, trusted


def calculate_refill_for_day(
    conn: sqlite3.Connection,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & REFILL_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi Refill gestiti dal server: {', '.join(forbidden)}")
    operations = raw_payload.get("operations", [])
    if isinstance(operations, list):
        machine_codes = {
            str(item.get("machine_code", "")).strip()
            for item in operations
            if isinstance(item, dict) and str(item.get("machine_code", "")).strip()
        }
        if machine_codes:
            placeholders = ",".join("?" for _ in machine_codes)
            rows = conn.execute(
                f"SELECT machine_code FROM awp_machines WHERE active = 1 AND machine_code IN ({placeholders})",
                tuple(sorted(machine_codes)),
            ).fetchall()
            active_codes = {row["machine_code"] for row in rows}
            unknown = sorted(machine_codes - active_codes)
            if unknown:
                raise ValueError(f"Macchine AWP non attive o non registrate: {', '.join(unknown)}")
    cumulative, trusted = refill_history(conn, day)
    result = calculate_refill(raw_payload, prior_cumulative=cumulative, cumulative_is_trusted=trusted)
    return {
        **result,
        "date": day,
        "gg": day,
        "notes": str(raw_payload.get("notes", "")),
        "source_provenance": {
            "D": "refill.operations.ISSUED",
            "E": "refill.operations.RECEIVED",
            "F384": "somma degli ultimi snapshot REFILL convalidati per giornata",
        },
        "cash_cells_origin": "server",
        "cash_formula_version": FORMULA_VERSION,
        "module": "refill",
        "module_label": MODULE_LABELS["refill"],
    }


def calculate_vlt_for_day(
    conn: sqlite3.Connection,
    operational_day_id: int,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & VLT_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi VLT gestiti dal server: {', '.join(forbidden)}")
    previous_after, previous_day = previous_vlt_source(conn, operational_day_id)
    result = calculate_vlt(raw_payload, previous_after, operational_day=day)
    return {
        **result,
        "date": day,
        "gg": day,
        "notes": str(raw_payload.get("notes", "")),
        "provider": "multi-provider",
        "periodo": "prima/dopo cut-off",
        "bill_in": result["computed"]["total_inserted"],
        "total_payout": result["computed"]["total_paid"],
        "bet": result["computed"]["total_bet"],
        "incasso": result["computed"]["total_for_esattore"],
        "previous_day_after": {
            **result["previous_day_after"],
            "operational_day": previous_day,
        },
        "cash_cells": {"AJ12": result["computed"]["bill_ticket_after"]},
        "cash_cells_origin": "server",
        "cash_formula_version": FORMULA_VERSION,
        "esattore_cells": {"VLT": result["computed"]["total_for_esattore"]},
        "esattore_cells_origin": "server",
        "vlt_formula_version": VLT_FORMULA_VERSION,
        "module": "vlt",
        "module_label": MODULE_LABELS["vlt"],
    }


def bar_pos_history(
    conn: sqlite3.Connection,
    operational_day_id: int,
) -> tuple[dict[str, str], dict[str, Any] | None, str | None, bool]:
    current = conn.execute("SELECT day FROM operational_days WHERE id = ?", (operational_day_id,)).fetchone()
    if current is None:
        return empty_cumulative(), None, None, False
    previous_operational_day = conn.execute(
        "SELECT id, day FROM operational_days WHERE day < ? ORDER BY day DESC LIMIT 1",
        (current["day"],),
    ).fetchone()
    rows = conn.execute(
        """
        SELECT r.payload, d.day
        FROM bar_pos_sigarette_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day < ?
          AND r.id = (
              SELECT MAX(r2.id)
              FROM bar_pos_sigarette_records r2
              WHERE r2.operational_day_id = r.operational_day_id
          )
        ORDER BY d.day, r.id
        """,
        (current["day"],),
    ).fetchall()
    cumulative = empty_cumulative()
    previous_raw: dict[str, Any] | None = None
    previous_day: str | None = previous_operational_day["day"] if previous_operational_day is not None else None
    trusted = True
    live_days = {row["day"] for row in rows}
    archived_rows = {s: archive_rows(conn, s, before=current["day"]) for s in ("BAR - POS - SIGARETTE", "DISTRIBUTORE SIGA")}
    archived_days = [r["day"] for r in archived_rows["BAR - POS - SIGARETTE"]]
    if len(archived_days) != len(set(archived_days)):
        trusted = False
    for archived_day in sorted(set(archived_days) - live_days):
        raw, _ = archive_inputs(conn, "bar-pos", archived_day, archived_rows)
        cumulative = add_to_cumulative(cumulative, raw)
        source = next(r for r in archived_rows["BAR - POS - SIGARETTE"] if r["day"] == archived_day)
        for key, column in (("pos_total_per_shift", "M"), ("pos_total_for_esattore", "N")):
            value = source["values"].get(column)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cumulative[key] = str(Decimal(cumulative[key]) + Decimal(str(value)))
    for row in rows:
        try:
            saved = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            trusted = False
            continue
        raw = saved.get("raw_inputs")
        if saved.get("bar_pos_formula_version") != BAR_POS_FORMULA_VERSION or not isinstance(raw, dict):
            trusted = False
            continue
        cumulative = add_to_cumulative(cumulative, raw)
        computed = saved.get("computed") if isinstance(saved.get("computed"), dict) else {}
        try:
            cumulative["pos_total_per_shift"] = str(
                Decimal(cumulative["pos_total_per_shift"]) + Decimal(str(computed.get("total_per_shift") or "0"))
            )
            cumulative["pos_total_for_esattore"] = str(
                Decimal(cumulative["pos_total_for_esattore"]) + Decimal(str(computed.get("total_for_esattore") or "0"))
            )
        except InvalidOperation:
            trusted = False
    if previous_operational_day is not None:
        previous_row = conn.execute(
            "SELECT payload FROM bar_pos_sigarette_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
            (previous_operational_day["id"],),
        ).fetchone()
        if previous_row is not None:
            try:
                previous_saved = json.loads(previous_row["payload"])
            except (json.JSONDecodeError, TypeError):
                previous_saved = {}
            candidate = previous_saved.get("raw_inputs")
            if previous_saved.get("bar_pos_formula_version") == BAR_POS_FORMULA_VERSION and isinstance(candidate, dict):
                previous_raw = candidate
    if previous_raw is None:
        exact_previous = (date.fromisoformat(current["day"]) - timedelta(days=1)).isoformat()
        raw, _ = archive_inputs(conn, "bar-pos", exact_previous)
        # Do not replace a live but invalid snapshot with an Excel value.
        if exact_previous not in live_days and "pos4_dopo_00" in raw:
            previous_raw, previous_day = raw, exact_previous
    return cumulative, previous_raw, previous_day, trusted


def calculate_bar_pos_for_day(
    conn: sqlite3.Connection,
    operational_day_id: int,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & BAR_POS_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi Bar/POS gestiti dal server: {', '.join(forbidden)}")
    cumulative, previous_raw, previous_day, trusted = bar_pos_history(conn, operational_day_id)
    result = calculate_bar_pos(
        raw_payload,
        previous_pos4_after=None if previous_raw is None else previous_raw.get("pos4_dopo_00"),
        prior_cumulative=cumulative,
        cumulative_is_trusted=trusted,
    )
    return {
        **result,
        "date": day,
        "gg": day,
        "notes": str(raw_payload.get("notes", "")),
        "previous_day_after": {
            **result["previous_day_after"],
            "operational_day": previous_day,
        },
        "cash_cells_origin": "server",
        "cash_formula_version": FORMULA_VERSION,
        "esattore_cells_origin": "server",
        "module": "bar-pos",
        "module_label": MODULE_LABELS["bar-pos"],
    }


def _latest_payloads_between(
    conn: sqlite3.Connection,
    table: str,
    day_from: str,
    day_to: str,
) -> dict[str, dict[str, Any]]:
    rows = conn.execute(
        f"""
        SELECT r.payload, d.day
        FROM {table} r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day BETWEEN ? AND ?
          AND r.id = (
              SELECT MAX(r2.id)
              FROM {table} r2
              WHERE r2.operational_day_id = r.operational_day_id
          )
        ORDER BY d.day
        """,
        (day_from, day_to),
    ).fetchall()
    result: dict[str, dict[str, Any]] = {}
    for row in rows:
        try:
            parsed = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            continue
        if isinstance(parsed, dict):
            result[row["day"]] = parsed
    return result


def _trusted_esattore_source(payload: dict[str, Any] | None, *, module: str, coordinate: str) -> Any:
    if not payload or payload.get("esattore_cells_origin") != "server":
        return None
    expected_version = {
        "vlt": VLT_FORMULA_VERSION,
        "bar-pos": BAR_POS_FORMULA_VERSION,
        "sport": SPORT_FORMULA_VERSION,
    }.get(module)
    version_key = {
        "vlt": "vlt_formula_version",
        "bar-pos": "bar_pos_formula_version",
        "sport": "sport_formula_version",
    }.get(module)
    if expected_version is None or version_key is None or payload.get(version_key) != expected_version:
        return None
    return nested_number(payload, ("esattore_cells", coordinate))


def _trusted_esattore_snapshot(payload: dict[str, Any] | None) -> bool:
    return bool(payload and payload.get("esattore_formula_version") == ESATTORE_FORMULA_VERSION)


def _esattore_bonifico(payload: dict[str, Any] | None, stream: str) -> str:
    if not _trusted_esattore_snapshot(payload):
        return "0.00"
    raw = payload.get("raw_inputs") if isinstance(payload.get("raw_inputs"), dict) else {}
    first = Decimal(str(raw.get(f"bonifico_{stream}_1") or "0"))
    second = Decimal(str(raw.get(f"bonifico_{stream}_2") or "0"))
    return str(first + second)


def _esattore_prior_state(
    conn: sqlite3.Connection,
    day: str,
) -> tuple[dict[str, Any], dict[str, Any], dict[str, bool], str | None]:
    row = conn.execute(
        """
        SELECT r.payload, d.day
        FROM esattore_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day < ?
        ORDER BY d.day DESC, r.id DESC
        LIMIT 1
        """,
        (day,),
    ).fetchone()
    if row is not None:
        try:
            payload = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            payload = {}
        if _trusted_esattore_snapshot(payload):
            totals = payload.get("excel_totals") if isinstance(payload.get("excel_totals"), dict) else {}
            settlements = payload.get("last_settlements") if isinstance(payload.get("last_settlements"), dict) else {}
            statuses = payload.get("stream_status") if isinstance(payload.get("stream_status"), dict) else {}
            trust = {"vlt": statuses.get("vlt") == "COMPLETE", "sport": statuses.get("sport") == "COMPLETE"}
            return totals, settlements, trust, row["day"]
        return {}, {}, {"vlt": False, "sport": False}, row["day"]

    prior_activity = any(
        conn.execute(
            f"""
            SELECT 1
            FROM {table} r
            JOIN operational_days d ON d.id = r.operational_day_id
            WHERE d.day < ?
            LIMIT 1
            """,
            (day,),
        ).fetchone()
        is not None
        for table in ("vlt_records", "bar_pos_sigarette_records", "sport_records")
    )
    initial_trust = not prior_activity
    return {}, {}, {"vlt": initial_trust, "sport": initial_trust}, None


def _esattore_period_rows(
    conn: sqlite3.Connection,
    window: dict[str, Any] | None,
    *,
    stream: str,
) -> list[dict[str, Any]]:
    if window is None:
        return []
    day_from = window["from"].isoformat()
    day_to = window["to"].isoformat()
    esattore = _latest_payloads_between(conn, "esattore_records", day_from, day_to)
    rows: list[dict[str, Any]] = []
    current = window["from"]
    if stream == "vlt":
        vlt = _latest_payloads_between(conn, "vlt_records", day_from, day_to)
        bar = _latest_payloads_between(conn, "bar_pos_sigarette_records", day_from, day_to)
        while current <= window["to"]:
            key = current.isoformat()
            c_value = _trusted_esattore_source(vlt.get(key), module="vlt", coordinate="VLT")
            h_value = _trusted_esattore_source(bar.get(key), module="bar-pos", coordinate="POS")
            balance = None
            if c_value not in (None, "") and h_value not in (None, ""):
                try:
                    balance = str(Decimal(str(c_value)) - Decimal(str(h_value)))
                except InvalidOperation:
                    balance = None
            rows.append({"day": key, "balance": balance, "bonifico": _esattore_bonifico(esattore.get(key), "vlt")})
            current += timedelta(days=1)
        return rows

    sport = _latest_payloads_between(conn, "sport_records", day_from, day_to)
    while current <= window["to"]:
        key = current.isoformat()
        balance = _trusted_esattore_source(sport.get(key), module="sport", coordinate="SPORT")
        rows.append({"day": key, "balance": balance, "bonifico": _esattore_bonifico(esattore.get(key), "sport")})
        current += timedelta(days=1)
    return rows


def calculate_esattore_for_day(
    conn: sqlite3.Connection,
    operational_day_id: int,
    raw_payload: dict[str, Any],
    day: str,
) -> dict[str, Any]:
    forbidden = sorted(set(raw_payload) & ESATTORE_SERVER_MANAGED_KEYS)
    if forbidden:
        raise ValueError(f"Campi Esattore gestiti dal server: {', '.join(forbidden)}")
    vlt_payload = latest_payload_for_day(conn, "vlt_records", operational_day_id)
    bar_payload = latest_payload_for_day(conn, "bar_pos_sigarette_records", operational_day_id)
    sport_payload = latest_payload_for_day(conn, "sport_records", operational_day_id)
    current_sources = {
        "vlt": _trusted_esattore_source(vlt_payload, module="vlt", coordinate="VLT"),
        "pos": _trusted_esattore_source(bar_payload, module="bar-pos", coordinate="POS"),
        "sport": _trusted_esattore_source(sport_payload, module="sport", coordinate="SPORT"),
    }
    windows = settlement_windows(day)
    prior_totals, previous_settlements, prior_trust, prior_day = _esattore_prior_state(conn, day)
    result = calculate_esattore(
        raw_payload,
        operational_day=day,
        current_sources=current_sources,
        vlt_period_rows=_esattore_period_rows(conn, windows["vlt"], stream="vlt"),
        sport_period_rows=_esattore_period_rows(conn, windows["sport"], stream="sport"),
        prior_totals=prior_totals,
        previous_settlements=previous_settlements,
        prior_stream_trust=prior_trust,
    )
    provenance = {
        "C": "vlt.esattore_cells.VLT" if current_sources["vlt"] is not None else "missing",
        "H": "bar-pos.esattore_cells.POS" if current_sources["pos"] is not None else "missing",
        "J": "sport.esattore_cells.SPORT" if current_sources["sport"] is not None else "missing",
        "prior_totals": prior_day or "inizio libro applicativo",
    }
    return {
        **result,
        "date": day,
        "gg": day,
        "esattore": str(raw_payload.get("esattore", "")),
        "ora": str(raw_payload.get("ora", "")),
        "sigillo": str(raw_payload.get("sigillo", "")),
        "firma": str(raw_payload.get("firma", "richiesta")),
        "notes": str(raw_payload.get("notes", "")),
        "source_provenance": provenance,
        "cash_cells_origin": "server",
        "cash_formula_version": FORMULA_VERSION,
        "module": "esattore",
        "module_label": MODULE_LABELS["esattore"],
    }


def nested_number(payload: dict[str, Any] | None, *paths: tuple[str, ...]) -> Any:
    if not payload:
        return None
    for path in paths:
        current: Any = payload
        for key in path:
            if not isinstance(current, dict) or key not in current:
                current = None
                break
            current = current[key]
        if current not in (None, ""):
            return current
    return None


def trusted_cash_cell(payload: dict[str, Any] | None, coordinate: str) -> Any:
    if not payload:
        return None
    if payload.get("cash_cells_origin") != "server":
        return None
    if payload.get("cash_formula_version") not in COMPATIBLE_CASH_SOURCE_VERSIONS:
        return None
    return nested_number(payload, ("cash_cells", coordinate))


def expenses_rows_between(
    conn: sqlite3.Connection,
    day_from: str,
    day_to: str,
) -> list[dict[str, Any]]:
    rows = conn.execute(
        """
        SELECT r.payload, r.id, d.day
        FROM expenses_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day BETWEEN ? AND ?
          AND COALESCE((
              SELECT disposition.action
              FROM expense_record_dispositions disposition
              WHERE disposition.expense_record_id = r.id
              ORDER BY disposition.id DESC
              LIMIT 1
          ), 'RESTORE') != 'QUARANTINE'
        ORDER BY d.day, r.id
        """,
        (day_from, day_to),
    ).fetchall()
    result: list[dict[str, Any]] = []
    for row in rows:
        try:
            payload = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            payload = None
        result.append({"id": row["id"], "day": row["day"], "payload": payload})
    return result


def expense_disposition_summary(
    conn: sqlite3.Connection,
    day_from: str,
    day_to: str,
) -> dict[str, int]:
    rows = conn.execute(
        """
        SELECT r.payload,
               COALESCE((
                   SELECT disposition.action
                   FROM expense_record_dispositions disposition
                   WHERE disposition.expense_record_id = r.id
                   ORDER BY disposition.id DESC
                   LIMIT 1
               ), 'RESTORE') AS disposition_action
        FROM expenses_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        WHERE d.day BETWEEN ? AND ?
        """,
        (day_from, day_to),
    ).fetchall()
    active_legacy = 0
    quarantined_legacy = 0
    for row in rows:
        try:
            payload = json.loads(row["payload"])
        except (json.JSONDecodeError, TypeError):
            payload = None
        is_legacy = not isinstance(payload, dict) or not payload.get("expenses_formula_version")
        if not is_legacy:
            continue
        if row["disposition_action"] == "QUARANTINE":
            quarantined_legacy += 1
        else:
            active_legacy += 1
    return {
        "active_legacy_records": active_legacy,
        "quarantined_legacy_records": quarantined_legacy,
    }


def expenses_summary_for_day(conn: sqlite3.Connection, day: str) -> dict[str, Any]:
    current_day = date.fromisoformat(day)
    # Il libro 2026 dell'Excel parte il 23 dicembre 2025. La Conta Cassa deve
    # quindi includere il breve periodo iniziale del libro, senza alterare la
    # data originale delle registrazioni importate.
    book_start = date(current_day.year - 1, 12, 23) if current_day.year == 2026 else date(current_day.year, 1, 1)
    summary = summarize_expenses(expenses_rows_between(conn, book_start.isoformat(), day))
    summary["dispositions"] = expense_disposition_summary(conn, book_start.isoformat(), day)
    return summary


def derive_legacy_cash_system_cells(
    conn: sqlite3.Connection,
    operational_day_id: int,
) -> tuple[dict[str, Any], list[str], dict[str, str]]:
    payloads = {
        "vlt": latest_payload_for_day(conn, "vlt_records", operational_day_id),
        "sport": latest_payload_for_day(conn, "sport_records", operational_day_id),
        "fastbet": latest_payload_for_day(conn, "fastbet_records", operational_day_id),
        "bar-pos": latest_payload_for_day(conn, "bar_pos_sigarette_records", operational_day_id),
        "esattore": latest_payload_for_day(conn, "esattore_records", operational_day_id),
        "refill": latest_payload_for_day(conn, "refill_records", operational_day_id),
        "spese-fiches": latest_payload_for_day(conn, "expenses_records", operational_day_id),
    }
    system_cells: dict[str, Any] = {}
    provenance: dict[str, str] = {}
    missing: list[str] = []
    operational_day = conn.execute("SELECT day FROM operational_days WHERE id = ?", (operational_day_id,)).fetchone()
    expenses_summary = expenses_summary_for_day(conn, operational_day["day"]) if operational_day is not None else None

    setting_rows = conn.execute("SELECT key, value FROM settings").fetchall()
    configured_settings = {row["key"]: row["value"] for row in setting_rows}
    for coordinate, source in SETTING_SOURCE_CONTRACT.items():
        setting_key = source["setting"]
        stored = configured_settings.get(setting_key)
        if stored is None:
            missing.append(f"{coordinate}: impostazione {setting_key} non configurata")
            continue
        try:
            raw_value = json.loads(stored)
            if isinstance(raw_value, bool) or raw_value in (None, ""):
                raise ValueError
            number = Decimal(str(raw_value).strip().replace(",", "."))
            if not number.is_finite():
                raise ValueError
            system_cells[coordinate] = format(number.quantize(Decimal("0.01")), ".2f")
            provenance[coordinate] = f"settings.{setting_key}"
        except (InvalidOperation, TypeError, ValueError, json.JSONDecodeError):
            missing.append(f"{coordinate}: impostazione {setting_key} non valida")

    # Automatic cells are accepted only through the explicit cash_cells
    # contract.  Prototype aliases such as `saldo` or `netto` are not proven
    # equivalents of the Excel source cells and could create a false balance.
    for coordinate, source in AUTOMATIC_SOURCE_CONTRACT.items():
        module = source["module"]
        if module == "spese-fiches":
            result = (expenses_summary or {}).get("cash_cells", {}).get(coordinate)
        else:
            result = trusted_cash_cell(payloads[module], coordinate)
        if result is None:
            baseline = conn.execute(
                """
                SELECT * FROM cash_source_baselines
                WHERE coordinate = ?
                ORDER BY id DESC
                LIMIT 1
                """,
                (coordinate,),
            ).fetchone()
            if baseline is None:
                details = (expenses_summary or {}).get("missing_sources", []) if module == "spese-fiches" else []
                suffix = f"; {', '.join(details)}" if details else ""
                missing.append(f"{coordinate}: {module} ({source['status']}){suffix}")
            else:
                system_cells[coordinate] = baseline["value"]
                provenance[coordinate] = (
                    f"excel_baseline.{baseline['source_sheet']}!{baseline['source_cell']}"
                    f"@{baseline['source_sha256'][:12]}"
                )
        else:
            system_cells[coordinate] = result
            provenance[coordinate] = (
                f"{module}.annual_summary.{coordinate}"
                if module == "spese-fiches"
                else f"{module}.cash_cells.{coordinate}"
            )

    # U17 is visible but does not feed J19/M20/J22/J25.  It may be displayed
    # when a source module explicitly publishes it, without gating quadrature.
    for module, module_payload in payloads.items():
        result = trusted_cash_cell(module_payload, "U17")
        if result is not None:
            system_cells["U17"] = result
            provenance["U17"] = f"{module}.cash_cells.U17"
            break

    return system_cells, missing, provenance


def derive_cash_system_cells(
    conn: sqlite3.Connection,
    operational_day_id: int,
) -> tuple[dict[str, Any], list[str], dict[str, str]]:
    if os.getenv("PALACE_CASH_SOURCE_MODE") == "legacy":
        return derive_legacy_cash_system_cells(conn, operational_day_id)
    system_cells: dict[str, Any] = {}
    provenance: dict[str, str] = {}
    missing: list[str] = []
    day_row = conn.execute(
        "SELECT day FROM operational_days WHERE id = ?", (operational_day_id,)
    ).fetchone()
    if day_row is None:
        raise HTTPException(status_code=404, detail="Unknown operational_day_id")
    source_day = day_row["day"]
    tbops_row = conn.execute("SELECT sheets_json FROM tbops_state WHERE id = 1").fetchone()
    tbops_sources = run_tbops_runtime(
        action="cash_sources",
        user={"email": "conta-cassa@palace.local", "name": "Conta Cassa", "role": "admin"},
        state=json.loads(tbops_row["sheets_json"]) if tbops_row else {},
        day=source_day,
    )["result"]

    setting_rows = conn.execute("SELECT key, value FROM settings").fetchall()
    configured_settings = {row["key"]: row["value"] for row in setting_rows}
    for coordinate, source in SETTING_SOURCE_CONTRACT.items():
        setting_key = source["setting"]
        stored = configured_settings.get(setting_key)
        if stored is None:
            missing.append(f"{coordinate}: impostazione {setting_key} non configurata")
            continue
        try:
            raw_value = json.loads(stored)
            if isinstance(raw_value, bool) or raw_value in (None, ""):
                raise ValueError
            number = Decimal(str(raw_value).strip().replace(",", "."))
            if not number.is_finite():
                raise ValueError
            system_cells[coordinate] = format(number.quantize(Decimal("0.01")), ".2f")
            provenance[coordinate] = f"settings.{setting_key}"
        except (InvalidOperation, TypeError, ValueError, json.JSONDecodeError):
            missing.append(f"{coordinate}: impostazione {setting_key} non valida")

    # I valori automatici provengono esclusivamente dai moduli Novità locali.
    for coordinate, source in AUTOMATIC_SOURCE_CONTRACT.items():
        if tbops_sources["available"].get(coordinate):
            system_cells[coordinate] = str(tbops_sources["cells"][coordinate])
            provenance[coordinate] = f"tbops.{source['module']}.{coordinate}@{source_day}"
        else:
            reason = tbops_sources.get("missing_reasons", {}).get(coordinate)
            missing.append(f"{coordinate}: {reason or 'dati del modulo Novità non ancora presenti'}")

    return system_cells, missing, provenance


def module_or_404(module_name: str) -> str:
    table = MODULE_TABLES.get(module_name)
    if table is None:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Unknown module")
    return table


def serialize_module_record(row: sqlite3.Row | dict[str, Any], module_name: str) -> dict[str, Any]:
    data = row_to_dict(row) if isinstance(row, sqlite3.Row) else dict(row)
    data["module"] = module_name
    data["module_label"] = MODULE_LABELS.get(module_name, module_name)
    data.setdefault("amount", None)
    return data


def csv_response(filename: str, rows: Iterable[dict[str, Any]]) -> Response:
    fieldnames = [
        "module",
        "module_label",
        "id",
        "operational_day_id",
        "day",
        "amount",
        "payload",
        "created_by",
        "updated_by",
        "created_at",
        "updated_at",
    ]
    output = io.StringIO()
    writer = csv.DictWriter(output, fieldnames=fieldnames, extrasaction="ignore")
    writer.writeheader()
    for row in rows:
        clean = dict(row)
        if not isinstance(clean.get("payload"), str):
            clean["payload"] = json.dumps(clean.get("payload", {}), ensure_ascii=False, default=str)
        writer.writerow(clean)
    return Response(
        content=output.getvalue(),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/")
def root() -> dict[str, Any]:
    """Clear landing response for users opening http://localhost:8000 directly."""
    return {
        "name": "Palace Backend",
        "status": "ok",
        "message": "API gestionale Palace attiva. Apri /docs per la documentazione oppure usa il frontend su http://localhost:5173.",
        "docs": "/docs",
        "health": "/health",
        "modules": [
            {"slug": slug, "label": MODULE_LABELS.get(slug, slug), "endpoint": f"/{slug}"}
            for slug in MODULE_TABLES
        ],
        "reports": {
            "summary": "/reports/summary",
            "summary_csv": "/reports/summary/csv",
            "excel_vlt": "/reports/excel/vlt",
            "excel_sport": "/reports/excel/sport",
            "excel_bar_tabacchi": "/reports/excel/bar-tabacchi",
            "excel_trends": "/reports/excel/trends",
            "csv": "/reports/csv",
            "module_csv": "/reports/{module_name}/csv",
        },
    }


@app.get("/health")
def health() -> dict[str, Any]:
    return {"ok": True, "database": str(DATABASE_PATH)}


@app.post("/auth/login", response_model=TokenResponse)
def login(payload: LoginRequest, request: Request) -> dict[str, Any]:
    now = utcnow()
    attempt_key = hashlib.sha256(
        f"{payload.email.strip().lower()}|{request.client.host if request.client else 'unknown'}".encode()
    ).hexdigest()
    limited = False
    invalid = False
    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        attempt = conn.execute(
            "SELECT failures, window_started_at FROM login_attempts WHERE attempt_key = ?",
            (attempt_key,),
        ).fetchone()
        within_window = bool(
            attempt and now - datetime.fromisoformat(attempt["window_started_at"]) < LOGIN_WINDOW
        )
        if within_window and attempt["failures"] >= LOGIN_FAILURE_LIMIT:
            limited = True
        user = conn.execute("SELECT * FROM users WHERE email = ?", (payload.email,)).fetchone()
        if not limited and (user is None or not user["is_active"] or not verify_password(payload.password, user["password_hash"])):
            invalid = True
            failures = attempt["failures"] + 1 if within_window else 1
            conn.execute(
                "INSERT INTO login_attempts (attempt_key, failures, window_started_at) VALUES (?, ?, ?) "
                "ON CONFLICT(attempt_key) DO UPDATE SET failures=excluded.failures, "
                "window_started_at=excluded.window_started_at",
                (attempt_key, failures, attempt["window_started_at"] if within_window else now.isoformat()),
            )
            limited = failures >= LOGIN_FAILURE_LIMIT
        elif not limited:
            conn.execute("DELETE FROM login_attempts WHERE attempt_key = ?", (attempt_key,))
            token = secrets.token_urlsafe(32)
            expires_at = now + timedelta(hours=SESSION_TTL_HOURS)
            conn.execute(
                "INSERT INTO sessions (token, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)",
                (token, user["id"], expires_at.isoformat(), now.isoformat()),
            )
            write_audit(
                conn, user_id=user["id"], action="login", entity_table="sessions",
                record_id=token[:8], old_value=None,
                new_value={"expires_at": expires_at.isoformat()}, request=request,
            )
            return {
                "access_token": token, "token_type": "bearer",
                "expires_at": expires_at, "user": public_user(user),
            }
    if limited:
        raise HTTPException(status_code=429, detail="Too many login attempts", headers={"Retry-After": "300"})
    if invalid:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="Invalid email or password")
    raise HTTPException(status_code=500, detail="Login unavailable")


@app.post("/auth/logout")
def logout(
    request: Request,
    credentials: HTTPAuthorizationCredentials | None = Depends(bearer_scheme),
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, bool]:
    token = credentials.credentials if credentials else ""
    with db() as conn:
        old = row_to_dict(
            conn.execute("SELECT user_id, expires_at, created_at FROM sessions WHERE token = ?", (token,)).fetchone()
        )
        conn.execute("DELETE FROM sessions WHERE token = ?", (token,))
        write_audit(
            conn,
            user_id=user["id"],
            action="logout",
            entity_table="sessions",
            record_id=token[:8],
            old_value=old,
            new_value=None,
            request=request,
        )
    return {"ok": True}


@app.get("/users/me")
def me(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return user


@app.get("/users")
def list_users(user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER))) -> list[dict[str, Any]]:
    with db() as conn:
        rows = conn.execute("SELECT * FROM users ORDER BY id").fetchall()
    return [public_user(row) for row in rows]


@app.post("/users", status_code=status.HTTP_201_CREATED)
def create_user(
    payload: UserCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    now = iso_now()
    with db() as conn:
        try:
            cursor = conn.execute(
                """
                INSERT INTO users (name, email, password_hash, role, is_active, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (payload.name, payload.email, hash_password(payload.password), payload.role, int(payload.is_active), now, now),
            )
        except sqlite3.IntegrityError as exc:
            raise HTTPException(status_code=status.HTTP_409_CONFLICT, detail="Email already exists") from exc
        new = public_user(get_row_or_404(conn, "users", cursor.lastrowid))
        write_audit(conn, user_id=user["id"], action="create", entity_table="users", record_id=new["id"], old_value=None, new_value=new, request=request)
        return new


@app.patch("/users/{user_id}")
def update_user(
    user_id: int,
    payload: UserUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    changes = payload.model_dump(exclude_unset=True)
    if not changes:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="No changes supplied")
    with db() as conn:
        old = public_user(get_row_or_404(conn, "users", user_id))
        revoke_sessions = "password" in changes or changes.get("is_active") is False
        if "password" in changes:
            changes["password_hash"] = hash_password(changes.pop("password"))
        changes["updated_at"] = iso_now()
        assignments = ", ".join(f"{key} = ?" for key in changes)
        conn.execute(f"UPDATE users SET {assignments} WHERE id = ?", (*changes.values(), user_id))
        if revoke_sessions:
            revoked = conn.execute("DELETE FROM sessions WHERE user_id = ?", (user_id,)).rowcount
            write_audit(
                conn, user_id=user["id"], action="sessions_revoke", entity_table="sessions",
                record_id=user_id, old_value={"active_sessions": revoked},
                new_value={"active_sessions": 0, "reason": "credential_or_status_change"},
                request=request,
            )
        new = public_user(get_row_or_404(conn, "users", user_id))
        write_audit(conn, user_id=user["id"], action="update", entity_table="users", record_id=user_id, old_value=old, new_value=new, request=request)
        return new


@app.get("/operational-days")
def list_operational_days(user: dict[str, Any] = Depends(get_current_user)) -> list[dict[str, Any]]:
    with db() as conn:
        rows = conn.execute("SELECT * FROM operational_days ORDER BY day DESC").fetchall()
    return [row_to_dict(row) for row in rows]


@app.post("/operational-days", status_code=status.HTTP_201_CREATED)
def create_operational_day(
    payload: OperationalDayCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    if user["role"] == ROLE_OPERATOR and payload.status != "open":
        raise HTTPException(
            status_code=status.HTTP_403_FORBIDDEN,
            detail="Operators can only create open operational days",
        )
    now = iso_now()
    with db() as conn:
        try:
            cursor = conn.execute(
                """
                INSERT INTO operational_days (day, status, notes, created_by, updated_by, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (payload.day.isoformat(), payload.status, payload.notes, user["id"], user["id"], now, now),
            )
        except sqlite3.IntegrityError as exc:
            raise HTTPException(status_code=status.HTTP_409_CONFLICT, detail="Operational day already exists") from exc
        new = get_row_or_404(conn, "operational_days", cursor.lastrowid)
        write_audit(conn, user_id=user["id"], action="create", entity_table="operational_days", record_id=new["id"], old_value=None, new_value=new, request=request)
        return new


@app.patch("/operational-days/{day_id}")
def update_operational_day(
    day_id: int,
    payload: OperationalDayUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    changes = payload.model_dump(exclude_unset=True)
    if not changes:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="No changes supplied")
    if "day" in changes:
        changes["day"] = changes["day"].isoformat()
    changes.update({"updated_by": user["id"], "updated_at": iso_now()})
    with db() as conn:
        old = get_row_or_404(conn, "operational_days", day_id)
        assignments = ", ".join(f"{key} = ?" for key in changes)
        conn.execute(f"UPDATE operational_days SET {assignments} WHERE id = ?", (*changes.values(), day_id))
        new = get_row_or_404(conn, "operational_days", day_id)
        write_audit(conn, user_id=user["id"], action="update", entity_table="operational_days", record_id=day_id, old_value=old, new_value=new, request=request)
        return new


@app.delete("/operational-days/{day_id}")
def delete_operational_day(
    day_id: int,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, bool]:
    with db() as conn:
        old = get_row_or_404(conn, "operational_days", day_id)
        conn.execute("DELETE FROM operational_days WHERE id = ?", (day_id,))
        write_audit(conn, user_id=user["id"], action="delete", entity_table="operational_days", record_id=day_id, old_value=old, new_value=None, request=request)
    return {"ok": True}


@app.get("/settings/all")
def list_settings(user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER))) -> dict[str, Any]:
    with db() as conn:
        rows = conn.execute("SELECT * FROM settings ORDER BY key").fetchall()
    return {row["key"]: row_to_dict(row)["value"] for row in rows}


@app.get("/admin/excel-import/preview")
def preview_excel_import(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    try:
        return audit_excel_history(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=f"File Excel sorgente non trovato: {exc.args[0].name}",
        ) from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail=f"Valori Conta Cassa non leggibili: {exc}",
        ) from exc


def _excel_history_ledger(conn: sqlite3.Connection, source_sha256: str) -> dict[str, Any]:
    row = conn.execute(
        "SELECT * FROM excel_history_imports WHERE source_sha256 = ?",
        (source_sha256,),
    ).fetchone()
    return {
        "already_imported": row is not None,
        "import_id": row["id"] if row is not None else None,
        "imported_at": row["created_at"] if row is not None else None,
    }


@app.get("/admin/excel-import/full/preview")
def preview_full_excel_history(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    try:
        preview = preview_excel_history(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=f"File Excel sorgente non trovato: {exc.args[0].name}") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Storico Excel non leggibile: {exc}") from exc
    with db() as conn:
        preview["ledger"] = _excel_history_ledger(conn, preview["source"]["sha256"])
    preview["can_apply"] = not preview["ledger"]["already_imported"]
    return preview


@app.post("/admin/excel-import/full/apply")
def apply_full_excel_history(
    payload: ExcelImportApplyRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    try:
        preview = preview_excel_history(EXCEL_SOURCE_PATH, include_records=True)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=f"File Excel sorgente non trovato: {exc.args[0].name}") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Storico Excel non leggibile: {exc}") from exc
    if payload.source_sha256 != preview["source"]["sha256"]:
        raise HTTPException(status_code=409, detail="Il file Excel è cambiato dopo l'anteprima; rieseguire la verifica")

    now = iso_now()
    with db() as conn:
        ledger = _excel_history_ledger(conn, preview["source"]["sha256"])
        if ledger["already_imported"]:
            return {
                "ok": True,
                "already_imported": True,
                "import_id": ledger["import_id"],
                "source_sha256": preview["source"]["sha256"],
                "totals": preview["totals"],
            }
        cursor = conn.execute(
            """
            INSERT INTO excel_history_imports
                (source_file, source_sha256, import_version, sheet_count, row_count, cell_count,
                 excluded_sheets, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                preview["source"]["file_name"],
                preview["source"]["sha256"],
                EXCEL_HISTORY_IMPORT_VERSION,
                preview["totals"]["sheets"],
                preview["totals"]["rows"],
                preview["totals"]["cells"],
                json.dumps(preview["excluded_sheets"], ensure_ascii=False),
                user["id"],
                now,
            ),
        )
        import_id = cursor.lastrowid
        conn.executemany(
            """
            INSERT INTO excel_history_rows
                (import_id, sheet_name, sheet_index, sheet_state, row_number,
                 values_json, formulas_json, record_hash)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                (
                    import_id,
                    record["sheet_name"],
                    record["sheet_index"],
                    record["sheet_state"],
                    record["row_number"],
                    json.dumps(record["values"], ensure_ascii=False, separators=(",", ":")),
                    json.dumps(record["formulas"], ensure_ascii=False, separators=(",", ":")),
                    record["record_hash"],
                )
                for record in preview["records"]
            ),
        )
        write_audit(
            conn,
            user_id=user["id"],
            action="excel_history_import_apply",
            entity_table="excel_history_imports",
            record_id=import_id,
            old_value=None,
            new_value={
                "source_file": preview["source"]["file_name"],
                "source_sha256": preview["source"]["sha256"],
                "import_version": EXCEL_HISTORY_IMPORT_VERSION,
                "totals": preview["totals"],
                "excluded_sheets": preview["excluded_sheets"],
            },
            request=request,
        )

    return {
        "ok": True,
        "already_imported": False,
        "import_id": import_id,
        "source_sha256": preview["source"]["sha256"],
        "totals": preview["totals"],
        "excluded_sheets": preview["excluded_sheets"],
    }


def _latest_excel_history_import(conn: sqlite3.Connection) -> sqlite3.Row:
    row = conn.execute("SELECT * FROM excel_history_imports ORDER BY id DESC LIMIT 1").fetchone()
    if row is None:
        raise HTTPException(status_code=404, detail="Nessuno storico Excel importato")
    return row


@app.get("/admin/excel-history/sheets")
def list_excel_history_sheets(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    with db() as conn:
        imported = _latest_excel_history_import(conn)
        rows = conn.execute(
            """
            SELECT sheet_name, MIN(sheet_index) AS sheet_index, MIN(sheet_state) AS sheet_state,
                   COUNT(*) AS rows,
                   SUM((SELECT COUNT(*) FROM json_each(json_patch(values_json, formulas_json)))) AS cells
            FROM excel_history_rows
            WHERE import_id = ?
            GROUP BY sheet_name
            ORDER BY sheet_index
            """,
            (imported["id"],),
        ).fetchall()
    return {
        "import": {
            "id": imported["id"],
            "source_file": imported["source_file"],
            "source_sha256": imported["source_sha256"],
            "import_version": imported["import_version"],
            "sheet_count": imported["sheet_count"],
            "row_count": imported["row_count"],
            "cell_count": imported["cell_count"],
            "excluded_sheets": json.loads(imported["excluded_sheets"]),
            "created_at": imported["created_at"],
        },
        "sheets": [dict(row) for row in rows],
    }


@app.get("/admin/excel-history/rows")
def list_excel_history_rows(
    sheet: str = Query(min_length=1, max_length=128),
    offset: int = Query(default=0, ge=0),
    limit: int = Query(default=50, ge=1, le=200),
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    with db() as conn:
        imported = _latest_excel_history_import(conn)
        total = conn.execute(
            "SELECT COUNT(*) AS total FROM excel_history_rows WHERE import_id = ? AND sheet_name = ?",
            (imported["id"], sheet),
        ).fetchone()["total"]
        rows = conn.execute(
            """
            SELECT row_number, values_json, formulas_json, record_hash
            FROM excel_history_rows
            WHERE import_id = ? AND sheet_name = ?
            ORDER BY row_number
            LIMIT ? OFFSET ?
            """,
            (imported["id"], sheet, limit, offset),
        ).fetchall()
    if total == 0:
        raise HTTPException(status_code=404, detail="Foglio non presente nello storico importato")
    return {
        "import_id": imported["id"],
        "sheet": sheet,
        "offset": offset,
        "limit": limit,
        "total": total,
        "rows": [
            {
                "row_number": row["row_number"],
                "values": json.loads(row["values_json"]),
                "formulas": json.loads(row["formulas_json"]),
                "record_hash": row["record_hash"],
            }
            for row in rows
        ],
    }


def _excel_column_number(column: str) -> int:
    result = 0
    for character in column.upper():
        if not "A" <= character <= "Z":
            return 0
        result = result * 26 + ord(character) - 64
    return result


@app.get("/admin/excel-history/significant-cells")
def list_excel_history_significant_cells(
    sheet: str = Query(min_length=1, max_length=128),
    offset: int = Query(default=0, ge=0),
    limit: int = Query(default=100, ge=1, le=500),
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    """List non-zero values and formulas without a cached result.

    Text labels are retained so the numeric values remain understandable. Numeric
    zero is counted but hidden from this compact diagnostic view.
    """
    with db() as conn:
        imported = _latest_excel_history_import(conn)
        stored_rows = conn.execute(
            """
            SELECT row_number, values_json, formulas_json
            FROM excel_history_rows
            WHERE import_id = ? AND sheet_name = ?
            ORDER BY row_number
            """,
            (imported["id"], sheet),
        ).fetchall()
    if not stored_rows:
        raise HTTPException(status_code=404, detail="Foglio non presente nello storico importato")

    cells: list[dict[str, Any]] = []
    numeric_nonzero = 0
    numeric_zero = 0
    text_or_other = 0
    formula_without_cached_value = 0
    for stored_row in stored_rows:
        row_number = stored_row["row_number"]
        values = json.loads(stored_row["values_json"])
        formulas = json.loads(stored_row["formulas_json"])
        columns = sorted(set(values) | set(formulas), key=_excel_column_number)
        for column in columns:
            has_value = column in values
            value = values.get(column)
            formula = formulas.get(column)
            significant = False
            kind = ""
            if isinstance(value, bool):
                significant = True
                text_or_other += 1
                kind = "BOOLEAN"
            elif isinstance(value, (int, float)):
                if value == 0:
                    numeric_zero += 1
                else:
                    numeric_nonzero += 1
                    significant = True
                    kind = "NUMBER"
            elif has_value and value not in (None, ""):
                text_or_other += 1
                significant = True
                kind = "TEXT"
            elif formula is not None:
                formula_without_cached_value += 1
                significant = True
                kind = "FORMULA_WITHOUT_CACHED_VALUE"
            if significant:
                cells.append({
                    "coordinate": f"{column}{row_number}",
                    "row_number": row_number,
                    "column": column,
                    "value": value if has_value else None,
                    "formula": formula,
                    "kind": kind,
                })

    return {
        "import_id": imported["id"],
        "sheet": sheet,
        "offset": offset,
        "limit": limit,
        "total": len(cells),
        "counts": {
            "numeric_nonzero": numeric_nonzero,
            "numeric_zero_hidden": numeric_zero,
            "text_or_other": text_or_other,
            "formula_without_cached_value": formula_without_cached_value,
        },
        "cells": cells[offset:offset + limit],
    }


@app.get("/admin/cash-settings/preview")
def preview_cash_settings(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    try:
        return preview_cash_setting_literals(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail=f"File Excel sorgente non trovato: {exc.args[0].name}",
        ) from exc


@app.post("/admin/cash-sources/apply")
def apply_cash_sources_from_excel(
    payload: ExcelImportApplyRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    """Initialize missing cash settings and immutable automatic baselines from Excel."""
    try:
        preview = preview_cash_setting_literals(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="File Excel sorgente non trovato") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail=f"Sorgenti Conta Cassa non leggibili: {exc}") from exc
    if preview["source"]["sha256"] != payload.source_sha256:
        raise HTTPException(
            status_code=status.HTTP_409_CONFLICT,
            detail="Il file Excel è cambiato dopo l'anteprima. Rileggi i valori prima di importarli.",
        )
    if not preview.get("ready_to_apply"):
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail="Il file Excel contiene sorgenti Conta Cassa mancanti o non numeriche.",
        )

    now = iso_now()
    settings_created = 0
    baselines_created = 0
    with db() as conn:
        for entry in preview["entries"]:
            key = entry["key"]
            if conn.execute("SELECT 1 FROM settings WHERE key = ?", (key,)).fetchone() is not None:
                continue
            value = normalize_cash_setting(entry["suggested_value"])
            conn.execute(
                "INSERT INTO settings (key, value, updated_by, updated_at) VALUES (?, ?, ?, ?)",
                (key, json.dumps(value), user["id"], now),
            )
            new = row_to_dict(conn.execute("SELECT * FROM settings WHERE key = ?", (key,)).fetchone())
            write_audit(
                conn,
                user_id=user["id"],
                action="cash_excel_setting_import",
                entity_table="settings",
                record_id=key,
                old_value=None,
                new_value={**(new or {}), "source_coordinate": entry["coordinate"], "source_state": entry["state"]},
                request=request,
            )
            settings_created += 1

        for entry in preview["automatic_entries"]:
            existing = conn.execute(
                "SELECT id FROM cash_source_baselines WHERE coordinate = ? AND source_sha256 = ?",
                (entry["coordinate"], payload.source_sha256),
            ).fetchone()
            if existing is not None:
                continue
            cursor = conn.execute(
                """
                INSERT INTO cash_source_baselines
                    (coordinate, module, value, source_sheet, source_cell, source_formula,
                     source_sha256, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    entry["coordinate"], entry["module"], entry["value"], entry["source_sheet"],
                    entry["source_cell"], entry["source_formula"], payload.source_sha256, user["id"], now,
                ),
            )
            new = row_to_dict(conn.execute("SELECT * FROM cash_source_baselines WHERE id = ?", (cursor.lastrowid,)).fetchone())
            write_audit(
                conn,
                user_id=user["id"],
                action="cash_excel_baseline_import",
                entity_table="cash_source_baselines",
                record_id=cursor.lastrowid,
                old_value=None,
                new_value=new,
                request=request,
            )
            baselines_created += 1

        configured_settings = conn.execute(
            "SELECT COUNT(*) AS count FROM settings WHERE key LIKE 'cash.%'"
        ).fetchone()["count"]
        active_baselines = conn.execute(
            "SELECT COUNT(DISTINCT coordinate) AS count FROM cash_source_baselines"
        ).fetchone()["count"]

    return {
        "source_sha256": payload.source_sha256,
        "settings_created": settings_created,
        "baselines_created": baselines_created,
        "configured_settings": configured_settings,
        "active_baselines": active_baselines,
        "idempotent": settings_created == 0 and baselines_created == 0,
        "policy": "only_missing_settings_module_snapshot_precedence",
    }


def normalize_cash_setting(value: Any) -> str:
    if isinstance(value, bool) or value in (None, ""):
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail="Numeric cash setting required")
    try:
        number = Decimal(str(value).strip().replace(",", "."))
    except (InvalidOperation, AttributeError) as exc:
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail="Invalid numeric cash setting") from exc
    if not number.is_finite():
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail="Finite cash setting required")
    return format(number.quantize(Decimal("0.01")), ".2f")


@app.put("/admin/cash-settings")
def upsert_cash_settings_batch(
    payload: CashSettingsBatchUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    allowed_keys = {source["setting"] for source in SETTING_SOURCE_CONTRACT.values()}
    unknown_keys = sorted(set(payload.values) - allowed_keys)
    if unknown_keys:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_CONTENT,
            detail={"message": "Unknown cash settings", "keys": unknown_keys},
        )

    # Validate the full request before opening the write transaction: one bad
    # value must leave every setting unchanged.
    normalized = {key: normalize_cash_setting(value) for key, value in payload.values.items()}

    try:
        current_preview = preview_cash_setting_literals(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="File Excel sorgente non trovato") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_CONTENT, detail=f"Valori Conta Cassa non leggibili: {exc}") from exc
    if current_preview["source"]["sha256"] != payload.source_sha256:
        raise HTTPException(
            status_code=status.HTTP_409_CONFLICT,
            detail="Il file Excel è cambiato dopo l'anteprima. Rileggi i valori prima di salvare.",
        )

    now = iso_now()
    with db() as conn:
        for key, value in normalized.items():
            old = row_to_dict(conn.execute("SELECT * FROM settings WHERE key = ?", (key,)).fetchone())
            conn.execute(
                """
                INSERT INTO settings (key, value, updated_by, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    value = excluded.value,
                    updated_by = excluded.updated_by,
                    updated_at = excluded.updated_at
                """,
                (key, json.dumps(value), user["id"], now),
            )
            new = row_to_dict(conn.execute("SELECT * FROM settings WHERE key = ?", (key,)).fetchone())
            write_audit(
                conn,
                user_id=user["id"],
                action="settings_change",
                entity_table="settings",
                record_id=key,
                old_value=old,
                new_value=new,
                request=request,
            )

        configured_keys = {
            row["key"]
            for row in conn.execute(
                f"SELECT key FROM settings WHERE key IN ({','.join('?' for _ in allowed_keys)})",
                tuple(sorted(allowed_keys)),
            ).fetchall()
        }

    return {
        "updated": len(normalized),
        "configured_keys": sorted(configured_keys),
        "missing_keys": sorted(allowed_keys - configured_keys),
        "atomic": True,
    }


def _spese_import_ledger_status(conn: sqlite3.Connection, preview: dict[str, Any]) -> dict[str, int]:
    existing = {
        row["source_key"]: row
        for row in conn.execute(
            "SELECT source_key, source_sha256, record_hash FROM excel_import_records WHERE module = ?",
            ("spese-fiches",),
        ).fetchall()
    }
    new_records = 0
    already_imported = 0
    conflicts = 0
    for record in preview["records"]:
        stored = existing.get(record["source_key"])
        if stored is None:
            new_records += 1
        elif stored["record_hash"] == record["record_hash"]:
            already_imported += 1
        else:
            conflicts += 1
    return {"new_records": new_records, "already_imported": already_imported, "conflicts": conflicts}


@app.get("/admin/excel-import/spese-fiches/preview")
def preview_spese_fiches_history(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    try:
        preview = preview_spese_fiches_import(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=f"File Excel sorgente non trovato: {exc.args[0].name}") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Storico Spese/Fiches non leggibile: {exc}") from exc
    with db() as conn:
        ledger = _spese_import_ledger_status(conn, preview)
    preview["ledger"] = ledger
    preview["can_apply"] = bool(preview["can_apply"] and ledger["conflicts"] == 0)
    if ledger["conflicts"]:
        preview["status"] = "BLOCKED"
        preview["issues"].append("Il file contiene celle già importate con valori differenti")
    return preview


@app.post("/admin/excel-import/spese-fiches/apply")
def apply_spese_fiches_history(
    payload: ExcelImportApplyRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    try:
        preview = preview_spese_fiches_import(EXCEL_SOURCE_PATH)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=f"File Excel sorgente non trovato: {exc.args[0].name}") from exc
    except (OSError, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Storico Spese/Fiches non leggibile: {exc}") from exc
    if payload.source_sha256 != preview["source"]["sha256"]:
        raise HTTPException(status_code=409, detail="Il file Excel è cambiato dopo l'anteprima; rieseguire la verifica")
    if not preview["can_apply"]:
        raise HTTPException(status_code=409, detail={"message": "Riconciliazione non valida", "issues": preview["issues"]})

    now = iso_now()
    imported = 0
    skipped = 0
    with db() as conn:
        ledger = _spese_import_ledger_status(conn, preview)
        if ledger["conflicts"]:
            raise HTTPException(status_code=409, detail="Conflitto con una precedente importazione Spese/Fiches")
        for record in preview["records"]:
            stored = conn.execute(
                "SELECT record_hash FROM excel_import_records WHERE module = ? AND source_key = ?",
                ("spese-fiches", record["source_key"]),
            ).fetchone()
            if stored is not None:
                skipped += 1
                continue
            day_row = conn.execute("SELECT id FROM operational_days WHERE day = ?", (record["day"],)).fetchone()
            if day_row is None:
                day_cursor = conn.execute(
                    """
                    INSERT INTO operational_days (day, status, notes, created_by, updated_by, created_at, updated_at)
                    VALUES (?, 'closed', ?, ?, ?, ?, ?)
                    """,
                    (record["day"], "Importazione storica Excel – Spese/Fiches", user["id"], user["id"], now, now),
                )
                operational_day_id = day_cursor.lastrowid
            else:
                operational_day_id = day_row["id"]

            canonical = {
                **record["payload"],
                "date": record["day"],
                "gg": record["day"],
                "module": "spese-fiches",
                "module_label": MODULE_LABELS["spese-fiches"],
                "import_provenance": {
                    "origin": "excel",
                    "import_version": SPESE_IMPORT_VERSION,
                    "source_file": preview["source"]["file_name"],
                    "source_sha256": preview["source"]["sha256"],
                    "source_key": record["source_key"],
                    "source_cells": record["source_cells"],
                    "record_hash": record["record_hash"],
                },
            }
            if record["record_kind"] == "EXPENSE_ENTRY":
                amount = float(canonical["computed"]["signed_amount"])
            else:
                amount = float(canonical["raw_input"]["amount"])
            cursor = conn.execute(
                """
                INSERT INTO expenses_records (operational_day_id, amount, payload, created_by, updated_by, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (operational_day_id, amount, json.dumps(canonical, ensure_ascii=False), user["id"], user["id"], now, now),
            )
            conn.execute(
                """
                INSERT INTO excel_import_records
                    (module, source_key, source_sha256, record_hash, target_table, target_id, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    "spese-fiches", record["source_key"], preview["source"]["sha256"], record["record_hash"],
                    "expenses_records", cursor.lastrowid, user["id"], now,
                ),
            )
            write_audit(
                conn,
                user_id=user["id"],
                action="excel_import_record_create",
                entity_table="expenses_records",
                record_id=cursor.lastrowid,
                old_value=None,
                new_value={
                    "module": "spese-fiches",
                    "source_key": record["source_key"],
                    "record_hash": record["record_hash"],
                    "day": record["day"],
                },
                request=request,
            )
            imported += 1
        write_audit(
            conn,
            user_id=user["id"],
            action="excel_import_batch_apply",
            entity_table="excel_import_records",
            record_id=preview["source"]["sha256"],
            old_value=None,
            new_value={"module": "spese-fiches", "imported": imported, "skipped": skipped, "version": SPESE_IMPORT_VERSION},
            request=request,
        )
    return {
        "ok": True,
        "module": "spese-fiches",
        "source_sha256": preview["source"]["sha256"],
        "import_version": SPESE_IMPORT_VERSION,
        "imported": imported,
        "skipped": skipped,
        "conflicts": 0,
        "reconciliation": preview["reconciliation"],
    }


def _expense_record_integrity_hash(row: sqlite3.Row | dict[str, Any]) -> str:
    data = dict(row)
    protected = {
        "id": data.get("id"),
        "operational_day_id": data.get("operational_day_id"),
        "amount": data.get("amount"),
        "payload": data.get("payload"),
        "created_by": data.get("created_by"),
        "created_at": data.get("created_at"),
    }
    encoded = json.dumps(protected, sort_keys=True, separators=(",", ":"), default=str).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _legacy_expense_payload(row: sqlite3.Row | dict[str, Any]) -> dict[str, Any] | None:
    raw = dict(row).get("payload")
    if isinstance(raw, dict):
        return raw
    try:
        parsed = json.loads(raw)
    except (json.JSONDecodeError, TypeError):
        return None
    return parsed if isinstance(parsed, dict) else None


def _legacy_expense_status(conn: sqlite3.Connection, record_id: int) -> sqlite3.Row | None:
    return conn.execute(
        """
        SELECT r.*, d.day,
               disposition.id AS disposition_id,
               disposition.action AS disposition_action,
               disposition.reason AS disposition_reason,
               disposition.record_hash AS disposition_record_hash,
               disposition.created_at AS disposition_created_at,
               users.name AS disposition_user_name
        FROM expenses_records r
        JOIN operational_days d ON d.id = r.operational_day_id
        LEFT JOIN expense_record_dispositions disposition ON disposition.id = (
            SELECT latest.id
            FROM expense_record_dispositions latest
            WHERE latest.expense_record_id = r.id
            ORDER BY latest.id DESC
            LIMIT 1
        )
        LEFT JOIN users ON users.id = disposition.created_by
        WHERE r.id = ?
        """,
        (record_id,),
    ).fetchone()


def _serialize_legacy_expense(row: sqlite3.Row) -> dict[str, Any]:
    payload = _legacy_expense_payload(row)
    current_status = "QUARANTINED" if row["disposition_action"] == "QUARANTINE" else "ACTIVE"
    return {
        "id": row["id"],
        "day": row["day"],
        "amount": row["amount"],
        "payload": payload,
        "current_status": current_status,
        "excluded_from_summary": current_status == "QUARANTINED",
        "integrity_hash": _expense_record_integrity_hash(row),
        "latest_disposition": {
            "id": row["disposition_id"],
            "action": row["disposition_action"],
            "reason": row["disposition_reason"],
            "created_at": row["disposition_created_at"],
            "user_name": row["disposition_user_name"],
        } if row["disposition_id"] is not None else None,
    }


@app.get("/admin/expenses/legacy-records")
def list_legacy_expense_records(
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    with db() as conn:
        ids = conn.execute("SELECT id FROM expenses_records ORDER BY id").fetchall()
        records: list[dict[str, Any]] = []
        for item in ids:
            row = _legacy_expense_status(conn, item["id"])
            payload = _legacy_expense_payload(row) if row is not None else None
            if row is None or (isinstance(payload, dict) and payload.get("expenses_formula_version")):
                continue
            records.append(_serialize_legacy_expense(row))
    return {
        "records": records,
        "active": sum(record["current_status"] == "ACTIVE" for record in records),
        "quarantined": sum(record["current_status"] == "QUARANTINED" for record in records),
    }


@app.post("/admin/expenses/legacy-records/{record_id}/disposition")
def set_legacy_expense_disposition(
    record_id: int,
    payload: ExpenseLegacyDispositionRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    action = payload.action.strip().upper()
    expected_status = payload.expected_status.strip().upper()
    reason = " ".join(payload.reason.split())
    validation_error: str | None = None
    if action not in {"QUARANTINE", "RESTORE"}:
        validation_error = "action: usare QUARANTINE o RESTORE"
    elif expected_status not in {"ACTIVE", "QUARANTINED"}:
        validation_error = "expected_status: usare ACTIVE o QUARANTINED"
    elif not payload.confirm:
        validation_error = "Conferma esplicita obbligatoria"
    elif not reason:
        validation_error = "Motivazione obbligatoria"
    elif len(reason) > 500:
        validation_error = "Motivazione troppo lunga (massimo 500 caratteri)"

    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        if validation_error:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={"error": validation_error, "action": action, "expected_status": expected_status},
                request=request,
            )
            raise HTTPException(status_code=422, detail=validation_error)

        row = _legacy_expense_status(conn, record_id)
        if row is None:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={"error": "Record Spese/Fiches non trovato", "action": action},
                request=request,
            )
            raise HTTPException(status_code=404, detail="Record Spese/Fiches non trovato")

        record_payload = _legacy_expense_payload(row)
        if isinstance(record_payload, dict) and record_payload.get("expenses_formula_version"):
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={"error": "Solo i record legacy possono essere messi in quarantena", "action": action},
                request=request,
            )
            raise HTTPException(status_code=409, detail="Il record è canonico e non è eleggibile per il flusso legacy")

        current_status = "QUARANTINED" if row["disposition_action"] == "QUARANTINE" else "ACTIVE"
        if current_status != expected_status:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={
                    "error": "Stato modificato da un'altra operazione",
                    "expected_status": expected_status,
                    "current_status": current_status,
                    "action": action,
                },
                request=request,
            )
            raise HTTPException(
                status_code=409,
                detail={"message": "Stato legacy non più aggiornato", "current_status": current_status},
            )

        expected_action = "QUARANTINE" if current_status == "ACTIVE" else "RESTORE"
        if action != expected_action:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={
                    "error": f"Da {current_status} è consentita soltanto l'azione {expected_action}",
                    "action": action,
                },
                request=request,
            )
            raise HTTPException(status_code=409, detail=f"Da {current_status} è consentita soltanto l'azione {expected_action}")

        integrity_hash = _expense_record_integrity_hash(row)
        if action == "RESTORE" and row["disposition_record_hash"] != integrity_hash:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expense_record_dispositions",
                record_id=record_id,
                details={"error": "Integrità del record cambiata dopo la quarantena", "action": action},
                request=request,
            )
            raise HTTPException(status_code=409, detail="Il record è cambiato dopo la quarantena e non può essere ripristinato")

        cursor = conn.execute(
            """
            INSERT INTO expense_record_dispositions
                (expense_record_id, action, reason, record_hash, created_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (record_id, action, reason, integrity_hash, user["id"], iso_now()),
        )
        new_status = "QUARANTINED" if action == "QUARANTINE" else "ACTIVE"
        write_audit(
            conn,
            user_id=user["id"],
            action="legacy_expense_quarantine" if action == "QUARANTINE" else "legacy_expense_restore",
            entity_table="expense_record_dispositions",
            record_id=cursor.lastrowid,
            old_value={"expense_record_id": record_id, "status": current_status},
            new_value={
                "expense_record_id": record_id,
                "status": new_status,
                "reason": reason,
                "record_hash": integrity_hash,
            },
            request=request,
        )
        updated = _legacy_expense_status(conn, record_id)
        return _serialize_legacy_expense(updated)


@app.put("/settings/{key}")
def upsert_setting(
    key: str,
    payload: SettingUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN)),
) -> dict[str, Any]:
    value = payload.value
    cash_setting_keys = {source["setting"] for source in SETTING_SOURCE_CONTRACT.values()}
    if key in cash_setting_keys:
        raise HTTPException(
            status_code=status.HTTP_409_CONFLICT,
            detail="I parametri Conta Cassa possono essere salvati soltanto insieme tramite /admin/cash-settings.",
        )
    now = iso_now()
    with db() as conn:
        old = row_to_dict(conn.execute("SELECT * FROM settings WHERE key = ?", (key,)).fetchone())
        conn.execute(
            """
            INSERT INTO settings (key, value, updated_by, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(key) DO UPDATE SET
                value = excluded.value,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
            """,
            (key, json.dumps(value, default=str), user["id"], now),
        )
        new = row_to_dict(conn.execute("SELECT * FROM settings WHERE key = ?", (key,)).fetchone())
        write_audit(conn, user_id=user["id"], action="settings_change", entity_table="settings", record_id=key, old_value=old, new_value=new, request=request)
        return new


@app.get("/audit-log")
def list_audit_log(user: dict[str, Any] = Depends(get_current_user)) -> list[dict[str, Any]]:
    with db() as conn:
        own_events_only = user["role"] == ROLE_OPERATOR
        rows = conn.execute(
            f"""
            SELECT audit_log.*, users.name AS user_name, users.email AS user_email
            FROM audit_log
            LEFT JOIN users ON users.id = audit_log.user_id
            {"WHERE audit_log.user_id = ?" if own_events_only else ""}
            ORDER BY audit_log.id DESC
            LIMIT 500
            """,
            (user["id"],) if own_events_only else (),
        ).fetchall()
    result = []
    legacy_tables = {table: module for module, table in MODULE_TABLES.items() if module in REPORT_MODULES}
    for row in rows:
        item = row_to_dict(row)
        action = item["action"]
        values = item.get("new_value") or {}
        args = values.get("args") if isinstance(values, dict) else None
        method = action.removeprefix("tbops_") if action.startswith("tbops_") else ""
        legacy_module = legacy_tables.get(item["entity_table"])
        item["module"] = TBOPS_SAVE_MODULES.get(method) or {
            "bar-pos": "bar", "spese-fiches": "spese"
        }.get(legacy_module, legacy_module)
        item["operation_day"] = (
            args[0] if isinstance(args, list) and args and isinstance(args[0], str)
            and len(args[0]) == 10 and args[0][4] == "-" and args[0][7] == "-" else None
        )
        result.append(item)
    return result


@app.post("/audit-events", status_code=status.HTTP_201_CREATED)
def create_audit_event(
    payload: AuditEventCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    """Append a field-level UI interaction to the immutable application audit trail."""
    allowed_actions = {"cell_click", "cell_change", "section_click"}
    if payload.action not in allowed_actions:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Unsupported audit action")
    record_id = f"{payload.section}.{payload.field}"
    old_value = {"value": payload.old_value, "metadata": payload.metadata}
    new_value = {"value": payload.new_value, "metadata": payload.metadata}
    with db() as conn:
        write_audit(
            conn,
            user_id=user["id"],
            action=payload.action,
            entity_table=payload.section,
            record_id=record_id,
            old_value=old_value,
            new_value=new_value,
            request=request,
        )
        row = conn.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT 1").fetchone()
    return row_to_dict(row) or {"ok": True}


@app.get("/cash/manifest")
def get_cash_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return cash_manifest()


@app.post("/cash/preview")
def preview_cash(
    payload: CashPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        assert_operational_day_open(conn, payload.operational_day_id)
        system_cells, missing, provenance = derive_cash_system_cells(conn, payload.operational_day_id)
        try:
            result = calculate_cash(payload.fields, system_cells, missing_sources=missing)
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="cash_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc), "submitted_coordinates": sorted(payload.fields)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc
    result["source_provenance"] = provenance
    return result


@app.post("/vlt/preview")
def preview_vlt(
    payload: VltPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        try:
            return calculate_vlt_for_day(conn, payload.operational_day_id, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="vlt_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.get("/bar-pos/manifest")
def get_bar_pos_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return bar_pos_manifest()


@app.post("/bar-pos/preview")
def preview_bar_pos(
    payload: BarPosPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        try:
            return calculate_bar_pos_for_day(conn, payload.operational_day_id, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="bar_pos_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.get("/esattore/manifest")
def get_esattore_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return esattore_manifest()


@app.get("/fastbet/manifest")
def get_fastbet_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return fastbet_manifest()


@app.get("/refill/manifest")
def get_refill_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return refill_manifest()


@app.get("/expenses/manifest")
def get_expenses_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return expenses_manifest()


@app.post("/expenses/preview")
def preview_expenses(
    payload: ExpensesPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        assert_operational_day_open(conn, payload.operational_day_id)
        try:
            if payload.record_kind == "EXPENSE_ENTRY":
                return calculate_expense_entry(payload.payload)
            return calculate_chips_movement(payload.payload)
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="expenses_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc), "record_kind": payload.record_kind},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/fastbet/preview")
def preview_fastbet(
    payload: FastbetPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        try:
            return calculate_fastbet_for_day(conn, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="fastbet_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/refill/preview")
def preview_refill(
    payload: RefillPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        try:
            return calculate_refill_for_day(conn, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="refill_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.get("/sport/manifest")
def get_sport_manifest(user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    return sport_manifest()


@app.post("/sport/preview")
def preview_sport(
    payload: SportPreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        assert_sport_entry_day_allowed(day["day"])
        try:
            return calculate_sport_for_day(conn, payload.operational_day_id, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="sport_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/esattore/preview")
def preview_esattore(
    payload: EsattorePreviewRequest,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    with db() as conn:
        day = assert_operational_day_open(conn, payload.operational_day_id)
        try:
            return calculate_esattore_for_day(conn, payload.operational_day_id, payload.payload, day["day"])
        except ValueError as exc:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table="esattore_preview",
                record_id=str(payload.operational_day_id),
                details={"error": str(exc)},
                request=request,
            )
            raise HTTPException(status_code=422, detail=str(exc)) from exc


def fetch_module_rows(
    conn: sqlite3.Connection,
    table: str,
    module_name: str,
    *,
    operational_day_id: int | None = None,
    day_from: date | None = None,
    day_to: date | None = None,
) -> list[dict[str, Any]]:
    where: list[str] = []
    params: list[Any] = []
    if operational_day_id is not None:
        where.append("r.operational_day_id = ?")
        params.append(operational_day_id)
    if day_from is not None:
        where.append("d.day >= ?")
        params.append(day_from.isoformat())
    if day_to is not None:
        where.append("d.day <= ?")
        params.append(day_to.isoformat())
    if table == "expenses_records":
        where.append(
            """COALESCE((
                SELECT disposition.action
                FROM expense_record_dispositions disposition
                WHERE disposition.expense_record_id = r.id
                ORDER BY disposition.id DESC
                LIMIT 1
            ), 'RESTORE') != 'QUARANTINE'"""
        )
    where_sql = f"WHERE {' AND '.join(where)}" if where else ""
    rows = conn.execute(
        f"""
        SELECT r.*, d.day
        FROM {table} r
        LEFT JOIN operational_days d ON d.id = r.operational_day_id
        {where_sql}
        ORDER BY COALESCE(d.day, ''), r.id
        """,
        tuple(params),
    ).fetchall()
    return [serialize_module_record(row, module_name) for row in rows]


def report_decimal(value: Any) -> Decimal | None:
    """Parse a report value without passing through binary floating point."""
    if value is None or value == "" or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).replace(",", "."))
    except (InvalidOperation, ValueError):
        return None
    return number if number.is_finite() else None


def report_money(value: Decimal | None) -> str | None:
    if value is None:
        return None
    try:
        return format(value.quantize(Decimal("0.01")), "f")
    except InvalidOperation:
        return None


def report_first_value(*values: Any) -> Any:
    return next((value for value in values if value is not None and value != ""), None)


def report_metric(record: dict[str, Any]) -> dict[str, Any]:
    payload = record.get("payload") if isinstance(record.get("payload"), dict) else {}
    computed = payload.get("computed") if isinstance(payload.get("computed"), dict) else {}
    raw_input = payload.get("raw_input") if isinstance(payload.get("raw_input"), dict) else {}
    reconciliation = payload.get("reconciliation") if isinstance(payload.get("reconciliation"), dict) else {}
    module_name = record.get("module")

    label = "Indicatore non definito"
    raw_value: Any = None
    scope = "nessuna formula contabile convalidata"
    if module_name == "cash":
        label, raw_value, scope = "Quadratura J25", report_first_value(computed.get("difference"), payload.get("differenza")), "J19 − J22 · ultimo snapshot giornaliero"
    elif module_name == "vlt":
        label, raw_value, scope = "Netwin VLT", report_first_value(computed.get("netwin"), payload.get("incasso")), "incassi − pagati · ultimo snapshot giornaliero"
    elif module_name == "sport":
        label, raw_value, scope = "Delta riconciliazione", report_first_value(computed.get("delta"), reconciliation.get("delta")), "saldo dichiarato − calcolato · ultimo snapshot giornaliero"
    elif module_name == "fastbet":
        label, raw_value, scope = "Saldo giornaliero", report_first_value(computed.get("daily_balance"), payload.get("saldo")), "ricariche − prelievi − versamenti · ultimo snapshot giornaliero"
    elif module_name == "bar-pos":
        label, raw_value, scope = "Versamenti giornata", computed.get("total_versamenti"), "bar + sigarette · ultimo snapshot giornaliero"
    elif module_name == "esattore":
        label, raw_value, scope = "Differenza prelevato", computed.get("differenza_prelevato"), "prelevato − riconciliato · ultimo snapshot giornaliero"
    elif module_name == "refill":
        label, raw_value, scope = "Saldo refill", report_first_value(computed.get("daily_balance"), payload.get("differenza")), "emesso − ricevuto · ultimo snapshot giornaliero"
    elif module_name == "spese-fiches":
        if payload.get("record_kind") == "CHIPS_MOVEMENT":
            label = "Movimento fiches"
            raw_value = computed.get("reimbursement") if raw_input.get("movement_type") == "REIMBURSEMENT" else computed.get("balance_observation")
            scope = "osservazione o rimborso · singolo movimento"
        else:
            label, raw_value, scope = "Movimento spese", computed.get("signed_amount"), "entrata − uscita · singolo movimento"

    return {
        "indicator": label,
        "value": report_money(report_decimal(raw_value)),
        "scope": scope,
        "status": payload.get("status"),
    }


def canonical_report_records(records: Iterable[dict[str, Any]]) -> tuple[list[dict[str, Any]], dict[str, int]]:
    latest: dict[tuple[str, str], dict[str, Any]] = {}
    movements: list[dict[str, Any]] = []
    undated = 0
    superseded = 0
    for record in records:
        day = record.get("day")
        module_name = record.get("module")
        if not day:
            undated += 1
            continue
        if module_name not in REPORT_MODULES:
            continue
        if module_name not in REPORT_SNAPSHOT_MODULES:
            movements.append(record)
            continue
        key = (str(module_name), str(day))
        stored = latest.get(key)
        if stored is None or int(record.get("id") or 0) > int(stored.get("id") or 0):
            if stored is not None:
                superseded += 1
            latest[key] = record
        else:
            superseded += 1
    canonical = [*latest.values(), *movements]
    order = {name: index for index, name in enumerate(REPORT_MODULES)}
    canonical.sort(key=lambda row: (str(row.get("day") or ""), order.get(str(row.get("module")), 999), int(row.get("id") or 0)))
    return canonical, {"undated": undated, "superseded_snapshots": superseded}


def build_report_summary(
    records: Iterable[dict[str, Any]],
    day_from: date,
    day_to: date,
    module_name: str | None = None,
) -> dict[str, Any]:
    canonical, excluded = canonical_report_records(records)
    details: list[dict[str, Any]] = []
    by_module: dict[str, list[dict[str, Any]]] = {name: [] for name in REPORT_MODULES}
    for record in canonical:
        metric = report_metric(record)
        detail = {
            "module": record["module"],
            "module_label": MODULE_LABELS.get(record["module"], record["module"]),
            "day": record["day"],
            "record_id": record.get("id"),
            **metric,
        }
        details.append(detail)
        by_module[record["module"]].append(detail)

    def module_total(name: str) -> tuple[str | None, int]:
        values = [report_decimal(item["value"]) for item in by_module[name]]
        present = [value for value in values if value is not None]
        return (report_money(sum(present, Decimal("0"))) if present else None, len(present))

    vlt_total, vlt_valued = module_total("vlt")
    esattore_total, esattore_valued = module_total("esattore")
    cash_rows = by_module["cash"]
    coverage = [
        {"module": name, "module_label": MODULE_LABELS[name], "records": len(by_module[name])}
        for name in REPORT_MODULES
    ]
    return {
        "formula_version": REPORT_KPI_VERSION,
        "report_kind": "operational_web_summary",
        "from": day_from.isoformat(),
        "to": day_to.isoformat(),
        "module": module_name,
        "metrics": {
            "vlt_netwin": {"value": vlt_total, "snapshot_count": len(by_module["vlt"]), "valued_snapshot_count": vlt_valued},
            "cash_balanced": {"count": sum(item.get("status") == "BALANCED" for item in cash_rows), "snapshot_count": len(cash_rows)},
            "esattore_difference": {"value": esattore_total, "snapshot_count": len(by_module["esattore"]), "valued_snapshot_count": esattore_valued},
            "expense_movements": {"count": len(by_module["spese-fiches"])},
            "covered_modules": {"count": sum(item["records"] > 0 for item in coverage), "available": len(REPORT_MODULES)},
        },
        "coverage": coverage,
        "records": details,
        "excluded": excluded,
    }


def fetch_report_summary(
    conn: sqlite3.Connection,
    day_from: date,
    day_to: date,
    module_name: str | None = None,
) -> dict[str, Any]:
    if day_from > day_to:
        raise HTTPException(status_code=422, detail="day_from deve precedere o coincidere con day_to")
    if module_name is not None and module_name not in REPORT_MODULES:
        raise HTTPException(status_code=404, detail="Modulo report non trovato")
    names = (module_name,) if module_name else REPORT_MODULES
    records: list[dict[str, Any]] = []
    for name in names:
        records.extend(fetch_module_rows(conn, MODULE_TABLES[name], name, day_from=day_from, day_to=day_to))
    return build_report_summary(records, day_from, day_to, module_name)


def build_excel_vlt_report(payload: dict[str, Any] | None, report_day: date) -> dict[str, Any]:
    source = payload if isinstance(payload, dict) else {}
    providers = source.get("providers") if isinstance(source.get("providers"), dict) else {}
    trusted = source.get("vlt_formula_version") == VLT_FORMULA_VERSION
    missing_sources: list[str] = []
    products: list[dict[str, Any]] = []

    for provider, label, fields, appoggio_cells in VLT_REPORT_PRODUCTS:
        periods = providers.get(provider) if isinstance(providers.get(provider), dict) else {}
        values: list[str | None] = []
        formulas: list[str] = []
        for field, cells in zip(fields, appoggio_cells):
            before = periods.get("before") if isinstance(periods.get("before"), dict) else {}
            after = periods.get("after") if isinstance(periods.get("after"), dict) else {}
            before_value = report_decimal(before.get(field))
            after_value = report_decimal(after.get(field))
            if not trusted or before_value is None or after_value is None:
                values.append(None)
                missing_sources.append(f"VLT.providers.{provider}.before/after.{field}")
            else:
                values.append(report_money(before_value + after_value))
            formulas.append(f"APPOGGIO!{cells[0]}+APPOGGIO!{cells[1]}")
        products.append(
            {
                "provider": provider,
                "product": label,
                "bill_in": values[0],
                "ticket": values[1],
                "bet": values[2],
                "source_formulas": {"bill_in": formulas[0], "ticket": formulas[1], "bet": formulas[2]},
            }
        )

    complete = trusted and not missing_sources

    def total(field: str) -> str | None:
        if not complete:
            return None
        return report_money(sum((report_decimal(row[field]) or Decimal("0") for row in products), Decimal("0")))

    bill_in = total("bill_in")
    ticket = total("ticket")
    bet = total("bet")
    net = None
    if bill_in is not None and ticket is not None:
        net = report_money((report_decimal(bill_in) or Decimal("0")) - (report_decimal(ticket) or Decimal("0")))
    return {
        "formula_version": EXCEL_REPORT_VLT_VERSION,
        "report_kind": "excel_report_vlt_daily",
        "day": report_day.isoformat(),
        "status": "COMPLETE" if complete else "INCOMPLETE",
        "source_contract": {
            "report_range": "REPORT!B6:E13",
            "selector": "APPOGGIO!B2 = giorno selezionato",
            "source": "ultimo snapshot VLT della giornata",
        },
        "products": products,
        "totals": {"bill_in": bill_in, "ticket": ticket, "bet": bet, "net": net},
        "missing_sources": sorted(set(missing_sources)),
    }


def build_excel_sport_report(payload: dict[str, Any] | None, report_day: date) -> dict[str, Any]:
    source = payload if isinstance(payload, dict) else {}
    cells = source.get("excel_cells") if isinstance(source.get("excel_cells"), dict) else {}
    trusted = source.get("sport_formula_version") in SPORT_REPORT_COMPATIBLE_VERSIONS
    missing_sources: list[str] = []
    products: list[dict[str, Any]] = []

    for product, label, played_cell, paid_cell, report_played_cell, report_paid_cell in SPORT_REPORT_PRODUCTS:
        played_value = report_decimal(cells.get(played_cell))
        paid_value = report_decimal(cells.get(paid_cell))
        if not trusted or played_value is None:
            played = None
            missing_sources.append(f"SPORT-VR-IPPICA.{played_cell}")
        else:
            played = report_money(played_value)
        if not trusted or paid_value is None:
            paid = None
            missing_sources.append(f"SPORT-VR-IPPICA.{paid_cell}")
        else:
            paid = report_money(paid_value)
        net = None
        if played is not None and paid is not None:
            net = report_money((report_decimal(played) or Decimal("0")) - (report_decimal(paid) or Decimal("0")))
        products.append(
            {
                "product_key": product,
                "product": label,
                "played": played,
                "paid": paid,
                "net": net,
                "source_cells": {"played": f"SPORT-VR-IPPICA!{played_cell}", "paid": f"SPORT-VR-IPPICA!{paid_cell}"},
                "report_cells": {"played": f"REPORT!{report_played_cell}", "paid": f"REPORT!{report_paid_cell}"},
            }
        )

    complete = trusted and not missing_sources

    def total(field: str) -> str | None:
        if not complete:
            return None
        return report_money(sum((report_decimal(row[field]) or Decimal("0") for row in products), Decimal("0")))

    return {
        "formula_version": EXCEL_REPORT_SPORT_VERSION,
        "report_kind": "excel_report_sport_daily",
        "day": report_day.isoformat(),
        "status": "COMPLETE" if complete else "INCOMPLETE",
        "source_contract": {
            "report_range": "REPORT!B16:E20",
            "selector": "giorno selezionato nella webapp",
            "source": "ultimo snapshot Sport/VR/Ippica versionato della giornata",
            "formula": "netto per prodotto = giocato - pagato; TOT = somma dei prodotti",
            "voided": "J/P/V restano tracciati ma non partecipano ai totali, come nel foglio originale",
        },
        "source_anomalies": [
            {
                "cell": "REPORT!AH291",
                "error": "#REF!",
                "impact": "REPORT!C19/E19 e i totali memorizzati nel workbook risultano corrotti",
                "resolution": "la webapp usa la sorgente verificata SPORT-VR-IPPICA!O/Q della giornata selezionata, senza fallback a zero",
            }
        ],
        "products": products,
        "totals": {"played": total("played"), "paid": total("paid"), "net": total("net")},
        "missing_sources": sorted(set(missing_sources)),
    }


def build_excel_bar_tabacchi_report(payload: dict[str, Any] | None, report_day: date) -> dict[str, Any]:
    source = payload if isinstance(payload, dict) else {}
    cells = source.get("excel_cells") if isinstance(source.get("excel_cells"), dict) else {}
    trusted = source.get("bar_pos_formula_version") == BAR_POS_FORMULA_VERSION
    mapping = (
        ("risto_bar", "RISTO-BAR", "C", "C24"),
        ("tabacchi", "TABACCHI", "Q", "C25"),
    )
    missing_sources: list[str] = []
    products: list[dict[str, Any]] = []

    for product_key, label, source_cell, report_cell in mapping:
        value = report_decimal(cells.get(source_cell))
        sold = report_money(value) if trusted and value is not None else None
        if sold is None:
            missing_sources.append(f"BAR - POS - SIGARETTE.{source_cell}")
        products.append(
            {
                "product_key": product_key,
                "product": label,
                "sold": sold,
                "source_cell": f"BAR - POS - SIGARETTE!{source_cell}",
                "report_cell": f"REPORT!{report_cell}",
            }
        )

    complete = trusted and not missing_sources
    total = None
    if complete:
        total = report_money(sum((report_decimal(row["sold"]) or Decimal("0") for row in products), Decimal("0")))

    return {
        "formula_version": EXCEL_REPORT_BAR_TABACCHI_VERSION,
        "report_kind": "excel_report_bar_tabacchi_daily",
        "day": report_day.isoformat(),
        "status": "COMPLETE" if complete else "INCOMPLETE",
        "source_contract": {
            "report_range": "REPORT!B23:D25",
            "selector": "giorno selezionato nella webapp",
            "source": "ultimo snapshot Bar/POS/Sigarette versionato della giornata",
            "formula": "REPORT!D24 = REPORT!C24 + REPORT!C25",
        },
        "products": products,
        "totals": {"sold": total},
        "missing_sources": sorted(set(missing_sources)),
    }


def build_excel_trends_report(
    imported: dict[str, Any] | sqlite3.Row | None,
    stored_rows: Iterable[dict[str, Any] | sqlite3.Row],
) -> dict[str, Any]:
    """Expose the cached REPORT trend blocks from the immutable Excel archive."""
    values_by_row: dict[int, dict[str, Any]] = {}
    formulas_by_row: dict[int, dict[str, Any]] = {}
    for stored in stored_rows:
        row = dict(stored)
        row_number = int(row["row_number"])
        raw_values = row.get("values_json", row.get("values", {}))
        raw_formulas = row.get("formulas_json", row.get("formulas", {}))
        values_by_row[row_number] = json.loads(raw_values) if isinstance(raw_values, str) else dict(raw_values or {})
        formulas_by_row[row_number] = json.loads(raw_formulas) if isinstance(raw_formulas, str) else dict(raw_formulas or {})

    missing_sources: list[str] = []
    groups: list[dict[str, Any]] = []
    for spec in REPORT_TREND_GROUPS:
        points: list[dict[str, Any]] = []
        for primary_row, secondary_row in zip(spec["primary_rows"], spec["secondary_rows"]):
            period_raw = values_by_row.get(primary_row, {}).get(spec["period_column"])
            primary_raw = values_by_row.get(primary_row, {}).get(spec["value_column"])
            secondary_raw = values_by_row.get(secondary_row, {}).get(spec["value_column"])
            primary = report_decimal(primary_raw)
            secondary = report_decimal(secondary_raw)
            period_coordinate = f"{spec['period_column']}{primary_row}"
            primary_coordinate = f"{spec['value_column']}{primary_row}"
            secondary_coordinate = f"{spec['value_column']}{secondary_row}"
            if period_raw in (None, ""):
                missing_sources.append(f"REPORT!{period_coordinate}")
            if primary is None:
                missing_sources.append(f"REPORT!{primary_coordinate}")
            if secondary is None:
                missing_sources.append(f"REPORT!{secondary_coordinate}")
            if spec["period_kind"] == "week" and period_raw not in (None, ""):
                label = f"WK {period_raw}"
            else:
                label = str(period_raw or "n.d.")
            points.append(
                {
                    "period": period_raw,
                    "label": label,
                    "primary": report_money(primary) if primary is not None else None,
                    "secondary": report_money(secondary) if secondary is not None else None,
                    "source_cells": {
                        "period": f"REPORT!{period_coordinate}",
                        "primary": f"REPORT!{primary_coordinate}",
                        "secondary": f"REPORT!{secondary_coordinate}",
                    },
                    "source_formulas": {
                        "primary": formulas_by_row.get(primary_row, {}).get(spec["value_column"]),
                        "secondary": formulas_by_row.get(secondary_row, {}).get(spec["value_column"]),
                    },
                    "value_origin": {
                        "primary": "cached_formula" if spec["value_column"] in formulas_by_row.get(primary_row, {}) else "literal",
                        "secondary": "cached_formula" if spec["value_column"] in formulas_by_row.get(secondary_row, {}) else "literal",
                    },
                }
            )
        groups.append(
            {
                "key": spec["key"],
                "title": spec["title"],
                "period_kind": spec["period_kind"],
                "primary_label": spec["primary_label"],
                "secondary_label": spec["secondary_label"],
                "source_range": spec["source_range"],
                "points": points,
            }
        )

    source = dict(imported) if imported is not None else {}
    as_of = values_by_row.get(2, {}).get("B")
    complete = bool(source) and not missing_sources
    return {
        "formula_version": EXCEL_REPORT_TRENDS_VERSION,
        "report_kind": "excel_report_archived_trends",
        "status": "COMPLETE" if complete else "INCOMPLETE",
        "as_of": as_of,
        "source_contract": {
            "report_range": "REPORT!G2:L25",
            "source": "ultimo archivio Excel immutabile importato",
            "mode": "cached_values_with_original_formulas",
            "live_operational_data": False,
        },
        "source_import": {
            "id": source.get("id"),
            "file": source.get("source_file"),
            "sha256": source.get("source_sha256"),
            "import_version": source.get("import_version"),
            "created_at": source.get("created_at"),
        },
        "groups": groups,
        "missing_sources": sorted(set(missing_sources)),
    }


@app.get("/reports/excel/vlt")
def get_excel_vlt_report(
    day: date,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    with db() as conn:
        row = conn.execute(
            """
            SELECT r.*, d.day
            FROM vlt_records r
            JOIN operational_days d ON d.id = r.operational_day_id
            WHERE d.day = ?
            ORDER BY r.id DESC
            LIMIT 1
            """,
            (day.isoformat(),),
        ).fetchone()
    payload = serialize_module_record(row, "vlt").get("payload") if row is not None else None
    return build_excel_vlt_report(payload if isinstance(payload, dict) else None, day)


@app.get("/reports/excel/sport")
def get_excel_sport_report(
    day: date,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    with db() as conn:
        row = conn.execute(
            """
            SELECT r.*, d.day
            FROM sport_records r
            JOIN operational_days d ON d.id = r.operational_day_id
            WHERE d.day = ?
            ORDER BY r.id DESC
            LIMIT 1
            """,
            (day.isoformat(),),
        ).fetchone()
    payload = serialize_module_record(row, "sport").get("payload") if row is not None else None
    return build_excel_sport_report(payload if isinstance(payload, dict) else None, day)


@app.get("/reports/excel/bar-tabacchi")
def get_excel_bar_tabacchi_report(
    day: date,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    with db() as conn:
        row = conn.execute(
            """
            SELECT r.*, d.day
            FROM bar_pos_sigarette_records r
            JOIN operational_days d ON d.id = r.operational_day_id
            WHERE d.day = ?
            ORDER BY r.id DESC
            LIMIT 1
            """,
            (day.isoformat(),),
        ).fetchone()
    payload = serialize_module_record(row, "bar-pos").get("payload") if row is not None else None
    return build_excel_bar_tabacchi_report(payload if isinstance(payload, dict) else None, day)


@app.get("/reports/excel/trends")
def get_excel_trends_report(
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    with db() as conn:
        imported = conn.execute("SELECT * FROM excel_history_imports ORDER BY id DESC LIMIT 1").fetchone()
        if imported is None:
            return build_excel_trends_report(None, [])
        rows = conn.execute(
            """
            SELECT row_number, values_json, formulas_json
            FROM excel_history_rows
            WHERE import_id = ? AND sheet_name = 'REPORT' AND row_number BETWEEN 2 AND 25
            ORDER BY row_number
            """,
            (imported["id"],),
        ).fetchall()
    return build_excel_trends_report(imported, rows)


@app.get("/reports/summary")
def get_report_summary(
    day_from: date,
    day_to: date,
    module_name: str | None = None,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    """Canonical operational KPIs; this is distinct from the workbook REPORT/APPOGGIO replica."""
    with db() as conn:
        return fetch_report_summary(conn, day_from, day_to, module_name)


@app.get("/reports/summary/csv")
def export_report_summary_csv(
    day_from: date,
    day_to: date,
    module_name: str | None = None,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> Response:
    with db() as conn:
        summary = fetch_report_summary(conn, day_from, day_to, module_name)
    output = io.StringIO()
    fieldnames = ["formula_version", "module", "module_label", "day", "record_id", "indicator", "value", "scope", "status"]
    writer = csv.DictWriter(output, fieldnames=fieldnames)
    writer.writeheader()
    for record in summary["records"]:
        writer.writerow({"formula_version": summary["formula_version"], **record})
    return Response(
        content=output.getvalue(),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="palace-operational-report.csv"'},
    )


@app.get("/reports/csv")
def export_all_modules_csv(
    operational_day_id: int | None = None,
    day_from: date | None = None,
    day_to: date | None = None,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> Response:
    """Export a CSV report across all Palace operating compartments."""
    rows: list[dict[str, Any]] = []
    seen_tables: set[tuple[str, str]] = set()
    with db() as conn:
        for module_name, table in MODULE_TABLES.items():
            # Keep canonical rows only once when aliases point to the same table.
            key = (table, MODULE_LABELS.get(module_name, module_name))
            if table == "expenses_records" and module_name not in {"spese-fiches"}:
                continue
            if table == "bar_fastbet_records" and module_name != "bar-fastbet":
                continue
            if key in seen_tables:
                continue
            seen_tables.add(key)
            rows.extend(
                fetch_module_rows(
                    conn,
                    table,
                    module_name,
                    operational_day_id=operational_day_id,
                    day_from=day_from,
                    day_to=day_to,
                )
            )
    suffix = operational_day_id or "all"
    return csv_response(f"palace-report-{suffix}.csv", rows)


@app.get("/reports/{module_name}/csv")
def export_module_csv(
    module_name: str,
    operational_day_id: int | None = None,
    day_from: date | None = None,
    day_to: date | None = None,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> Response:
    """Export a CSV report for one compartment (sport, fastbet, bar-pos, esattore, refill, spese-fiches, etc.)."""
    table = module_or_404(module_name)
    with db() as conn:
        rows = fetch_module_rows(
            conn,
            table,
            module_name,
            operational_day_id=operational_day_id,
            day_from=day_from,
            day_to=day_to,
        )
    return csv_response(f"palace-{module_name}-report.csv", rows)


@app.get("/awp/machines")
def list_awp_machines(
    include_inactive: bool = False,
    user: dict[str, Any] = Depends(get_current_user),
) -> list[dict[str, Any]]:
    where = "" if include_inactive else "WHERE active = 1"
    with db() as conn:
        rows = conn.execute(
            f"SELECT * FROM awp_machines {where} ORDER BY machine_code COLLATE NOCASE"
        ).fetchall()
    return [row_to_dict(row) or {} for row in rows]


@app.post("/awp/machines", status_code=status.HTTP_201_CREATED)
def create_awp_machine(
    payload: AwpMachineCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    machine_code = payload.machine_code.strip()
    location = payload.location.strip()
    if not machine_code:
        raise HTTPException(status_code=422, detail="Codice macchina AWP obbligatorio")
    now = iso_now()
    with db() as conn:
        try:
            cursor = conn.execute(
                """
                INSERT INTO awp_machines
                    (machine_code, location, active, created_by, updated_by, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (machine_code, location, int(payload.active), user["id"], user["id"], now, now),
            )
        except sqlite3.IntegrityError as exc:
            raise HTTPException(status_code=409, detail="Codice macchina AWP già registrato") from exc
        new = row_to_dict(conn.execute("SELECT * FROM awp_machines WHERE id = ?", (cursor.lastrowid,)).fetchone()) or {}
        write_audit(
            conn,
            user_id=user["id"],
            action="awp_machine_create",
            entity_table="awp_machines",
            record_id=new.get("id"),
            old_value=None,
            new_value=new,
            request=request,
        )
    return new


@app.patch("/awp/machines/{machine_id}")
def update_awp_machine(
    machine_id: int,
    payload: AwpMachineUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    changes = payload.model_dump(exclude_unset=True)
    if not changes:
        raise HTTPException(status_code=400, detail="No changes supplied")
    if "location" in changes and changes["location"] is not None:
        changes["location"] = changes["location"].strip()
    if "active" in changes:
        changes["active"] = int(bool(changes["active"]))
    changes.update({"updated_by": user["id"], "updated_at": iso_now()})
    with db() as conn:
        old_row = conn.execute("SELECT * FROM awp_machines WHERE id = ?", (machine_id,)).fetchone()
        if old_row is None:
            raise HTTPException(status_code=404, detail="Macchina AWP non trovata")
        old = row_to_dict(old_row) or {}
        assignments = ", ".join(f"{key} = ?" for key in changes)
        conn.execute(f"UPDATE awp_machines SET {assignments} WHERE id = ?", (*changes.values(), machine_id))
        new = row_to_dict(conn.execute("SELECT * FROM awp_machines WHERE id = ?", (machine_id,)).fetchone()) or {}
        write_audit(
            conn,
            user_id=user["id"],
            action="awp_machine_update",
            entity_table="awp_machines",
            record_id=machine_id,
            old_value=old,
            new_value=new,
            request=request,
        )
    return new


@app.get("/awp/refills")
def list_awp_refills(
    day_from: date | None = None,
    day_to: date | None = None,
    user: dict[str, Any] = Depends(get_current_user),
) -> list[dict[str, Any]]:
    with db() as conn:
        return fetch_module_rows(conn, "refill_records", "refill", day_from=day_from, day_to=day_to)


@app.post("/awp/refills", status_code=status.HTTP_201_CREATED)
def create_awp_refill(
    payload: ModuleRecordCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    return create_module_record("refill", payload, request, user)


@app.get("/awp/reconciliation")
def reconcile_awp_refills(
    from_date: date = Query(alias="from"),
    to_date: date = Query(alias="to"),
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    if from_date > to_date:
        raise HTTPException(status_code=422, detail="from deve precedere o coincidere con to")
    if from_date.year != to_date.year:
        raise HTTPException(status_code=422, detail="La riconciliazione Refill non può attraversare due libri annuali")
    with db() as conn:
        rows = conn.execute(
            """
            SELECT r.payload, d.day
            FROM refill_records r
            JOIN operational_days d ON d.id = r.operational_day_id
            WHERE d.day BETWEEN ? AND ?
              AND r.id = (
                  SELECT MAX(r2.id)
                  FROM refill_records r2
                  WHERE r2.operational_day_id = r.operational_day_id
              )
            ORDER BY d.day
            """,
            (from_date.isoformat(), to_date.isoformat()),
        ).fetchall()
    cumulative = empty_refill_cumulative()
    missing: list[str] = []
    for row in rows:
        try:
            saved = json.loads(row["payload"])
            raw_totals = saved.get("raw_totals")
            if saved.get("refill_formula_version") != REFILL_FORMULA_VERSION or not isinstance(raw_totals, dict):
                raise ValueError
            cumulative = add_refill_cumulative(cumulative, raw_totals)
        except (InvalidOperation, TypeError, ValueError, json.JSONDecodeError):
            missing.append(f"{row['day']}: snapshot Refill non convalidato")
    is_complete = not missing
    issued = Decimal(cumulative["issued"])
    received = Decimal(cumulative["received"])
    return {
        "from": from_date.isoformat(),
        "to": to_date.isoformat(),
        "days": len(rows),
        "issued": format(issued.quantize(Decimal("0.01")), ".2f") if is_complete else None,
        "received": format(received.quantize(Decimal("0.01")), ".2f") if is_complete else None,
        "balance": format((issued - received).quantize(Decimal("0.01")), ".2f") if is_complete else None,
        "status": "COMPLETE" if is_complete else "INCOMPLETE",
        "missing_sources": missing,
    }


def _list_expenses_records(record_kind: str, day_from: date | None, day_to: date | None) -> list[dict[str, Any]]:
    with db() as conn:
        rows = fetch_module_rows(
            conn,
            "expenses_records",
            "spese-fiches",
            day_from=day_from,
            day_to=day_to,
        )
    return [row for row in rows if row.get("payload", {}).get("record_kind") == record_kind]


@app.get("/expenses/entries")
@app.get("/api/v1/expenses/entries")
def list_expense_entries(
    day_from: date | None = None,
    day_to: date | None = None,
    user: dict[str, Any] = Depends(get_current_user),
) -> list[dict[str, Any]]:
    return _list_expenses_records("EXPENSE_ENTRY", day_from, day_to)


@app.post("/expenses/entries", status_code=status.HTTP_201_CREATED)
@app.post("/api/v1/expenses/entries", status_code=status.HTTP_201_CREATED)
def create_expense_entry(
    payload: ModuleRecordCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    canonical = ModuleRecordCreate(
        operational_day_id=payload.operational_day_id,
        payload={**payload.payload, "entry_type": "EXPENSE_ENTRY"},
    )
    return create_module_record("spese-fiches", canonical, request, user)


@app.get("/chips/movements")
@app.get("/api/v1/chips/movements")
def list_chips_movements(
    day_from: date | None = None,
    day_to: date | None = None,
    user: dict[str, Any] = Depends(get_current_user),
) -> list[dict[str, Any]]:
    return _list_expenses_records("CHIPS_MOVEMENT", day_from, day_to)


@app.post("/chips/movements", status_code=status.HTTP_201_CREATED)
@app.post("/api/v1/chips/movements", status_code=status.HTTP_201_CREATED)
def create_chips_movement(
    payload: ModuleRecordCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    canonical = ModuleRecordCreate(
        operational_day_id=payload.operational_day_id,
        payload={**payload.payload, "entry_type": "CHIPS_MOVEMENT"},
    )
    return create_module_record("spese-fiches", canonical, request, user)


@app.get("/expenses/summary")
@app.get("/api/v1/expenses/summary")
def get_expenses_summary(
    from_date: date = Query(alias="from"),
    to_date: date = Query(alias="to"),
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    if from_date > to_date:
        raise HTTPException(status_code=422, detail="from deve precedere o coincidere con to")
    if from_date.year != to_date.year:
        raise HTTPException(status_code=422, detail="Il riepilogo Spese/Fiches non può attraversare due libri annuali")
    with db() as conn:
        summary = summarize_expenses(expenses_rows_between(conn, from_date.isoformat(), to_date.isoformat()))
        summary["dispositions"] = expense_disposition_summary(
            conn, from_date.isoformat(), to_date.isoformat()
        )
    return {"from": from_date.isoformat(), "to": to_date.isoformat(), **summary}


class DailyDraftRequest(BaseModel):
    expected_version: int = Field(ge=0)
    values: dict[str, str | None]


def daily_schema(module: str) -> dict[str, Any]:
    if module not in DAILY_SCHEMAS:
        raise HTTPException(404, "Modulo giornaliero non disponibile")
    return DAILY_SCHEMAS[module]


class TbopsCallRequest(BaseModel):
    method: str
    args: list[Any] = Field(default_factory=list, max_length=10)


def run_tbops_runtime(
    *, action: str, user: dict[str, Any], state: dict[str, Any],
    module: str | None = None, method: str | None = None, args: list[Any] | None = None,
    day: str | None = None,
) -> dict[str, Any]:
    node = shutil.which("node")
    if node is None:
        raise HTTPException(503, "Node.js è necessario per i moduli TB OPS locali")
    command = [node, str(BASE_DIR / "tbops_runtime.cjs")]
    try:
        process = subprocess.run(
            command,
            input=json.dumps({"action": action, "user": user, "state": state, "module": module,
                              "method": method, "args": args or [], "day": day}, ensure_ascii=False),
            text=True, capture_output=True, timeout=20, check=False,
        )
        output = json.loads(process.stdout)
    except (OSError, subprocess.TimeoutExpired, json.JSONDecodeError) as exc:
        raise HTTPException(503, "Runtime TB OPS non disponibile") from exc
    if process.returncode or "error" in output:
        raise HTTPException(422, output.get("error", "Errore nel modulo TB OPS"))
    return output


def tbops_state(conn: sqlite3.Connection) -> tuple[dict[str, Any], int]:
    row = conn.execute("SELECT sheets_json, version FROM tbops_state WHERE id = 1").fetchone()
    return (json.loads(row["sheets_json"]), row["version"]) if row else ({}, 0)


def record_tbops_revision(
    conn: sqlite3.Connection, *, version: int, action: str,
    old_state: dict[str, Any], new_state: dict[str, Any], user_id: int,
) -> dict[str, Any]:
    old_json = json.dumps(old_state, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    new_json = json.dumps(new_state, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    old_sha = hashlib.sha256(old_json.encode()).hexdigest()
    new_sha = hashlib.sha256(new_json.encode()).hexdigest()
    previous = conn.execute(
        "SELECT new_sha256 FROM tbops_revisions WHERE version = ?", (version - 1,)
    ).fetchone()
    if previous is not None and previous["new_sha256"] != old_sha:
        raise RuntimeError("TBOPS revision chain does not match current state")
    conn.execute(
        "INSERT INTO tbops_revisions "
        "(version, action, old_state_json, new_state_json, old_sha256, new_sha256, created_by, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (version, action, old_json, new_json, old_sha, new_sha, user_id, iso_now()),
    )
    return {"revision": version, "old_sha256": old_sha, "new_sha256": new_sha}


def check_tbops_call_rate(user_id: int) -> None:
    now = utcnow()
    limited = False
    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        row = conn.execute(
            "SELECT calls, window_started_at FROM tbops_call_windows WHERE user_id = ?", (user_id,)
        ).fetchone()
        within_window = bool(
            row and now - datetime.fromisoformat(row["window_started_at"]) < TBOPS_CALL_WINDOW
        )
        calls = row["calls"] + 1 if within_window else 1
        if calls > TBOPS_CALL_LIMIT:
            limited = True
        else:
            conn.execute(
                "INSERT INTO tbops_call_windows (user_id, calls, window_started_at) VALUES (?, ?, ?) "
                "ON CONFLICT(user_id) DO UPDATE SET calls=excluded.calls, "
                "window_started_at=excluded.window_started_at",
                (user_id, calls, row["window_started_at"] if within_window else now.isoformat()),
            )
    if limited:
        raise HTTPException(status_code=429, detail="Too many module calls", headers={"Retry-After": "60"})


def tbops_column(index: int) -> str:
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


@app.get("/tbops/operations")
def list_tbops_operations(
    module: str | None = None,
    day: date | None = None,
    limit: int = Query(50, ge=1, le=100),
    offset: int = Query(0, ge=0),
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    """Read-only register of the rows currently stored by the new modules."""
    if module and module not in {entry[0] for entry in TBOPS_SHEETS.values()}:
        raise HTTPException(404, "Modulo non trovato")
    with db() as conn:
        state, version = tbops_state(conn)
    operations: list[dict[str, Any]] = []
    for sheet, (slug, label) in TBOPS_SHEETS.items():
        if module and slug != module:
            continue
        for row_number, row in enumerate(state.get(sheet, [])[1:], start=2):
            if not isinstance(row, list):
                continue
            date_index = 3 if sheet == "FICHES" else 0
            raw_day = row[date_index] if len(row) > date_index else None
            try:
                operation_day = date.fromisoformat(str(raw_day)[:10]).isoformat()
            except (TypeError, ValueError):
                continue
            if day and operation_day != day.isoformat():
                continue
            values = [
                {"cell": f"{tbops_column(index)}{row_number}", "value": value}
                for index, value in enumerate(row, start=1)
                if value is not None and value != ""
            ]
            if len(values) <= 1:
                continue
            operations.append({
                "module": slug, "module_label": label, "sheet": sheet,
                "day": operation_day, "row_number": row_number,
                "record_id": f"{sheet}!{row_number}", "values": values,
            })
    operations.sort(key=lambda item: (item["day"], item["sheet"], item["row_number"]), reverse=True)
    return {"version": version, "total": len(operations), "limit": limit, "offset": offset,
            "items": operations[offset:offset + limit]}


@app.get("/tbops/cash-sources")
def get_tbops_cash_sources(
    day: date | None = None,
    user: dict[str, Any] = Depends(get_current_user),
) -> dict[str, Any]:
    check_tbops_call_rate(user["id"])
    with db() as conn:
        state, version = tbops_state(conn)
    output = run_tbops_runtime(
        action="cash_sources", user=user, state=state,
        day=day.isoformat() if day else None,
    )
    return {"result": output["result"], "version": version}


@app.get("/tbops/page/{module}")
def get_tbops_page(module: str, user: dict[str, Any] = Depends(get_current_user)) -> dict[str, Any]:
    check_tbops_call_rate(user["id"])
    with db() as conn:
        state, version = tbops_state(conn)
    output = run_tbops_runtime(action="page", user=user, state=state, module=module)
    return {"html": output["result"], "version": version}


@app.get("/tbops/revisions/{version}")
def get_tbops_revision(
    version: int,
    limit: int = Query(100, ge=1, le=500),
    offset: int = Query(0, ge=0),
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    with db() as conn:
        row = conn.execute("SELECT * FROM tbops_revisions WHERE version = ?", (version,)).fetchone()
    if row is None:
        raise HTTPException(status_code=404, detail="Revision not found")
    if (hashlib.sha256(row["old_state_json"].encode()).hexdigest() != row["old_sha256"]
            or hashlib.sha256(row["new_state_json"].encode()).hexdigest() != row["new_sha256"]):
        raise HTTPException(status_code=500, detail="Revision integrity check failed")
    old_state = json.loads(row["old_state_json"])
    new_state = json.loads(row["new_state_json"])
    changes = []
    for sheet in sorted(set(old_state) | set(new_state)):
        previous = old_state.get(sheet, [])
        current = new_state.get(sheet, [])
        for index in range(max(len(previous), len(current))):
            old_values = previous[index] if index < len(previous) else None
            new_values = current[index] if index < len(current) else None
            if old_values != new_values and not (old_values in (None, []) and new_values in (None, [])):
                changes.append({
                    "sheet": sheet, "row_number": index + 1,
                    "old_values": old_values, "new_values": new_values,
                })
    return {
        "version": version, "action": row["action"], "created_by": row["created_by"],
        "created_at": row["created_at"], "old_sha256": row["old_sha256"],
        "new_sha256": row["new_sha256"], "total_changes": len(changes),
        "limit": limit, "offset": offset, "items": changes[offset:offset + limit],
    }


@app.post("/tbops/call")
def call_tbops(
    payload: TbopsCallRequest, request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    if len(json.dumps(payload.args, ensure_ascii=False).encode()) > TBOPS_ARGS_MAX_BYTES:
        raise HTTPException(status_code=413, detail="Module request is too large")
    check_tbops_call_rate(user["id"])
    mutating = payload.method.startswith("salva")
    with db() as conn:
        if mutating:
            conn.execute("BEGIN IMMEDIATE")
        state, version = tbops_state(conn)
        output = run_tbops_runtime(action="call", user=user, state=state,
                                   method=payload.method, args=payload.args)
        if mutating:
            revision = record_tbops_revision(
                conn, version=version + 1, action=payload.method,
                old_state=state, new_state=output["state"], user_id=user["id"],
            )
            conn.execute(
                "INSERT INTO tbops_state (id, version, sheets_json, updated_at) VALUES (1, ?, ?, ?) "
                "ON CONFLICT(id) DO UPDATE SET version=excluded.version, "
                "sheets_json=excluded.sheets_json, updated_at=excluded.updated_at",
                (version + 1, json.dumps(output["state"], ensure_ascii=False), iso_now()),
            )
            write_audit(conn, user_id=user["id"], action=f"tbops_{payload.method}",
                        entity_table="tbops_state", record_id=version + 1,
                        old_value={"version": version, "state_sha256": revision["old_sha256"]},
                        new_value={"version": version + 1,
                                   "state_sha256": revision["new_sha256"],
                                   "module": TBOPS_SAVE_MODULES.get(payload.method),
                                   "day": payload.args[0] if payload.args else None,
                                   "args": payload.args}, request=request)
    return {"result": output["result"], "version": version + int(mutating)}


@app.post("/tbops/import-history")
def import_tbops_history(
    request: Request, user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, Any]:
    check_tbops_call_rate(user["id"])
    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        state, version = tbops_state(conn)
        output = run_tbops_runtime(action="import", user=user, state=state)
        revision = record_tbops_revision(
            conn, version=version + 1, action="import_history",
            old_state=state, new_state=output["state"], user_id=user["id"],
        )
        conn.execute(
            "INSERT INTO tbops_state (id, version, sheets_json, updated_at) VALUES (1, ?, ?, ?) "
            "ON CONFLICT(id) DO UPDATE SET version=excluded.version, "
            "sheets_json=excluded.sheets_json, updated_at=excluded.updated_at",
            (version + 1, json.dumps(output["state"], ensure_ascii=False), iso_now()),
        )
        write_audit(conn, user_id=user["id"], action="tbops_import_history",
                    entity_table="tbops_state", record_id=version + 1,
                    old_value={"version": version, "state_sha256": revision["old_sha256"]},
                    new_value={"version": version + 1, "state_sha256": revision["new_sha256"],
                               "imported": output["result"]["imported"]},
                    request=request)
    return {"result": output["result"], "version": version + 1}


@app.get("/daily-entry/schema")
def daily_entry_schema(user: dict[str, Any] = Depends(get_current_user)):
    today_value = palace_business_today()
    return {
        "today": today_value.isoformat(),
        "default_day": (today_value - timedelta(days=1)).isoformat(),
        "allowed_days": [(today_value + timedelta(days=i)).isoformat() for i in (-1, 0, 1)],
        "modules": DAILY_SCHEMAS,
    }


@app.get("/daily-entry/{module}/{day}")
def get_daily_entry(module: str, day: date, user: dict[str, Any] = Depends(get_current_user)):
    schema = daily_schema(module)
    selected = day.isoformat()
    with db() as conn:
        values, origins = archive_inputs(conn, module, selected)
        records = fetch_module_rows(conn, MODULE_TABLES[module], module, day_from=day, day_to=day)
        latest = records[-1] if records else None
        if latest:
            saved = latest["payload"]
            if isinstance(saved, str):
                saved = json.loads(saved)
            values = {k: str(v) for k, v in flatten_payload(module, saved).items() if v is not None}
            values["notes"] = saved.get("notes", "")
            origins = {k: f"Webapp · registrazione {latest['id']}" for k in values}
        draft = conn.execute("SELECT * FROM daily_entry_drafts WHERE module=? AND day=? ORDER BY version DESC LIMIT 1", (module, selected)).fetchone()
        # A newer committed snapshot takes precedence over an older draft.
        if draft and (not latest or draft["created_at"] > latest["created_at"]):
            values = json.loads(draft["values_json"])
            origins = {k: f"Bozza · revisione {draft['version']}" for k in values}
        historical = archive_rows(conn, schema["sheet"], before=selected)
        day_state = conn.execute("SELECT status FROM operational_days WHERE day=?", (selected,)).fetchone()
        imported = conn.execute("SELECT id, source_file, source_sha256, created_at FROM excel_history_imports ORDER BY id DESC LIMIT 1").fetchone()
        recent = fetch_module_rows(conn, MODULE_TABLES[module], module, day_to=day - timedelta(days=1))
        # One entry per date, preserving the complete source row for inspection.
        history = {r["day"]: dict(day=r["day"], source="Excel", row=r["row"], values=r["values"], formulas=r["formulas"]) for r in historical}
        for r in recent:
            history[r["day"]] = dict(day=r["day"], source="Webapp", id=r["id"], recorded_at=r["created_at"], values=r["payload"], formulas={})
    editable = abs((day - palace_business_today()).days) <= 1 and (not day_state or day_state["status"] == "open")
    return dict(module=module, day=selected, values=values, origins=origins,
                version=draft["version"] if draft else 0, editable=editable,
                recorded_at=draft["created_at"] if draft else (latest["created_at"] if latest else None),
                snapshot_id=latest["id"] if latest else None,
                archive=dict(imported) if imported else None,
                history=[history[k] for k in sorted(history, reverse=True)],
                missing=[f["key"] for f in schema["fields"] if values.get(f["key"]) in (None, "")])


@app.put("/daily-entry/{module}/{day}/draft")
def save_daily_entry_draft(module: str, day: date, payload: DailyDraftRequest, request: Request,
                           user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR))):
    schema = daily_schema(module)
    if abs((day - palace_business_today()).days) > 1:
        raise HTTPException(422, "Inserimento consentito soltanto per ieri, oggi o domani")
    allowed = {f["key"] for f in schema["fields"]} | {"notes"}
    if set(payload.values) - allowed:
        raise HTTPException(422, "Campi non riconosciuti: formule e totali non sono modificabili")
    values = {}
    for key, value in payload.values.items():
        if key == "notes":
            if len(value or "") > 4000:
                raise HTTPException(422, "Note troppo lunghe")
            values[key] = value or ""
        elif value not in (None, ""):
            try:
                number = Decimal(value.replace(",", "."))
                if not number.is_finite() or (module == "vlt" and number < 0):
                    raise InvalidOperation
            except InvalidOperation:
                raise HTTPException(422, f"Valore non valido: {key}")
            values[key] = format(number, "f")
    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        state = conn.execute("SELECT status FROM operational_days WHERE day=?", (day.isoformat(),)).fetchone()
        if state and state["status"] != "open":
            raise HTTPException(409, "Giornata chiusa")
        old = conn.execute("SELECT * FROM daily_entry_drafts WHERE module=? AND day=? ORDER BY version DESC LIMIT 1", (module, day.isoformat())).fetchone()
        version = old["version"] if old else 0
        if payload.expected_version != version:
            raise HTTPException(409, "La bozza è stata modificata: ricarica la giornata prima di salvare")
        now = iso_now()
        conn.execute("INSERT INTO daily_entry_drafts (module,day,version,values_json,created_by,created_at) VALUES (?,?,?,?,?,?)",
                     (module, day.isoformat(), version + 1, json.dumps(values), user["id"], now))
        write_audit(conn, user_id=user["id"], action="daily_entry_draft", entity_table="daily_entry_drafts",
                    record_id=f"{module}/{day}", old_value=json.loads(old["values_json"]) if old else None,
                    new_value=dict(values=values, version=version + 1, day=day.isoformat()), request=request)
    return dict(version=version + 1, recorded_at=now,
                missing=[f["key"] for f in schema["fields"] if f["key"] not in values])


@app.get("/{module_name}")
def list_module_records(module_name: str, user: dict[str, Any] = Depends(get_current_user)) -> list[dict[str, Any]]:
    table = module_or_404(module_name)
    with db() as conn:
        rows = fetch_module_rows(conn, table, module_name)
    return rows


@app.post("/{module_name}", status_code=status.HTTP_201_CREATED)
def create_module_record(
    module_name: str,
    payload: ModuleRecordCreate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    table = module_or_404(module_name)
    now = iso_now()
    with db() as conn:
        if payload.daily_version is not None:
            conn.execute("BEGIN IMMEDIATE")
        day = assert_operational_day_open(conn, payload.operational_day_id)
        if payload.daily_version is not None:
            schema = daily_schema(module_name)
            if abs((date.fromisoformat(day["day"]) - palace_business_today()).days) > 1:
                raise HTTPException(422, "Inserimento consentito soltanto per ieri, oggi o domani")
            last = conn.execute(f"SELECT * FROM {table} WHERE operational_day_id=? ORDER BY id DESC LIMIT 1", (payload.operational_day_id,)).fetchone()
            if last and json.loads(last["payload"]).get("daily_version") == payload.daily_version:
                return serialize_module_record(last, module_name)
            if (last["id"] if last else None) != payload.daily_snapshot_id:
                raise HTTPException(409, "Una registrazione più recente è disponibile: ricarica la giornata")
            draft = conn.execute("SELECT * FROM daily_entry_drafts WHERE module=? AND day=? ORDER BY version DESC LIMIT 1", (module_name, day["day"])).fetchone()
            if not draft or draft["version"] != payload.daily_version:
                raise HTTPException(409, "Bozza cambiata: ricarica la giornata")
            values = json.loads(draft["values_json"])
            required = ["operator_previous", "operator_current"] if module_name == "sport" else [f["key"] for f in schema["fields"]]
            missing = [key for key in required if values.get(key) in (None, "")]
            if missing:
                raise HTTPException(422, {"message": "Compilare i campi mancanti oppure inserire esplicitamente 0", "missing": missing})
            # Publish the stored draft, never arbitrary totals supplied by a client.
            payload.payload = entry_payload(module_name, values)
            if module_name == "sport":
                payload.payload["preserve_missing_products"] = True
        previous_vlt_record: dict[str, Any] | None = None
        previous_bar_pos_record: dict[str, Any] | None = None
        previous_sport_record: dict[str, Any] | None = None
        previous_fastbet_record: dict[str, Any] | None = None
        previous_esattore_record: dict[str, Any] | None = None
        previous_refill_record: dict[str, Any] | None = None
        expenses_record_kind: str | None = None
        enriched_payload = dict(payload.payload)
        enriched_payload.setdefault("module", module_name)
        enriched_payload.setdefault("module_label", MODULE_LABELS.get(module_name, module_name))
        if module_name != "cash" and "cash_cells" in enriched_payload:
            write_validation_failure(
                conn,
                user_id=user["id"],
                entity_table=table,
                record_id=day.get("day"),
                details={"error": "cash_cells is server-managed", "submitted_keys": sorted(enriched_payload)},
                request=request,
            )
            raise HTTPException(
                status_code=422,
                detail="cash_cells is server-managed and cannot be submitted by clients",
            )
        if module_name in {"spese-fiches", "spese", "expenses"}:
            raw_expenses = dict(payload.payload)
            forbidden = sorted(set(raw_expenses) & EXPENSES_SERVER_MANAGED_KEYS)
            if forbidden:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="expenses_records",
                    record_id=day.get("day"),
                    details={"error": "server-managed fields", "submitted_keys": forbidden},
                    request=request,
                )
                raise HTTPException(
                    status_code=422,
                    detail=f"Campi Spese/Fiches gestiti dal server: {', '.join(forbidden)}",
                )
            expenses_record_kind = str(raw_expenses.pop("entry_type", "")).strip().upper()
            try:
                if expenses_record_kind == "EXPENSE_ENTRY":
                    result = calculate_expense_entry(raw_expenses)
                    payload.amount = float(result["computed"]["signed_amount"])
                elif expenses_record_kind == "CHIPS_MOVEMENT":
                    result = calculate_chips_movement(raw_expenses)
                    payload.amount = float(result["raw_input"]["amount"])
                else:
                    raise ValueError("entry_type: usare EXPENSE_ENTRY o CHIPS_MOVEMENT")
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="expenses_records",
                    record_id=day.get("day"),
                    details={"error": str(exc), "record_kind": expenses_record_kind},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            enriched_payload = {
                **result,
                "date": day["day"],
                "gg": day["day"],
                "module": "spese-fiches",
                "module_label": MODULE_LABELS["spese-fiches"],
            }
        elif module_name == "refill":
            later_refill = conn.execute(
                """
                SELECT r.id, d.day
                FROM refill_records r
                JOIN operational_days d ON d.id = r.operational_day_id
                WHERE d.day > ?
                ORDER BY d.day, r.id
                LIMIT 1
                """,
                (day["day"],),
            ).fetchone()
            if later_refill is not None:
                raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={
                        "message": "Impossibile modificare lo storico Refill dopo una giornata successiva",
                        "first_later_day": later_refill["day"],
                    },
                )
            previous_refill_row = conn.execute(
                "SELECT * FROM refill_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_refill_row is not None:
                previous_refill_record = serialize_module_record(previous_refill_row, "refill")
            try:
                enriched_payload = calculate_refill_for_day(conn, dict(payload.payload), day["day"])
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="refill_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            payload.amount = float(enriched_payload["computed"]["daily_balance"])
        elif module_name == "fastbet":
            later_fastbet = conn.execute(
                """
                SELECT r.id, d.day
                FROM fastbet_records r
                JOIN operational_days d ON d.id = r.operational_day_id
                WHERE d.day > ?
                ORDER BY d.day, r.id
                LIMIT 1
                """,
                (day["day"],),
            ).fetchone()
            if later_fastbet is not None:
                raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={
                        "message": "Impossibile modificare lo storico Fastbet dopo una giornata successiva",
                        "first_later_day": later_fastbet["day"],
                    },
                )
            previous_fastbet_row = conn.execute(
                "SELECT * FROM fastbet_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_fastbet_row is not None:
                previous_fastbet_record = serialize_module_record(previous_fastbet_row, "fastbet")
            try:
                enriched_payload = calculate_fastbet_for_day(conn, dict(payload.payload), day["day"])
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="fastbet_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            payload.amount = float(enriched_payload["computed"]["daily_balance"])
        elif module_name == "sport":
            assert_sport_entry_day_allowed(day["day"])
            later_sport = conn.execute(
                """
                SELECT r.id, d.day
                FROM sport_records r
                JOIN operational_days d ON d.id = r.operational_day_id
                WHERE d.day > ?
                ORDER BY d.day, r.id
                LIMIT 1
                """,
                (day["day"],),
            ).fetchone()
            if later_sport is not None:
                previous = conn.execute("SELECT payload FROM sport_records WHERE operational_day_id=? ORDER BY id DESC LIMIT 1", (payload.operational_day_id,)).fetchone()
                previous_raw = json.loads(previous["payload"]).get("raw_inputs", {}) if previous else {}
                same_accounting = previous and all(
                    str(previous_raw.get(k)) == str(payload.payload.get(k)) or
                    (previous_raw.get(k) is not None and payload.payload.get(k) is not None and Decimal(str(previous_raw[k])) == Decimal(str(payload.payload[k])))
                    for k in ("operator_previous", "operator_current"))
                if not same_accounting:
                    raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={
                        "message": "Impossibile modificare lo storico Sport/VR/Ippica dopo una giornata successiva",
                        "first_later_day": later_sport["day"],
                    },
                )
            previous_sport_row = conn.execute(
                "SELECT * FROM sport_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_sport_row is not None:
                previous_sport_record = serialize_module_record(previous_sport_row, "sport")
            try:
                enriched_payload = calculate_sport_for_day(
                    conn,
                    payload.operational_day_id,
                    dict(payload.payload),
                    day["day"],
                )
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="sport_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            amount = enriched_payload["computed"]["balance_for_esattore"]
            payload.amount = None if amount is None else float(amount)
        elif module_name == "vlt":
            previous_vlt_row = conn.execute(
                "SELECT * FROM vlt_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_vlt_row is not None:
                previous_vlt_record = serialize_module_record(previous_vlt_row, "vlt")
            try:
                enriched_payload = calculate_vlt_for_day(
                    conn,
                    payload.operational_day_id,
                    dict(payload.payload),
                    day["day"],
                )
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="vlt_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            payload.amount = float(enriched_payload["computed"]["total_for_esattore"])
        elif module_name == "bar-pos":
            later_bar_pos = conn.execute(
                """
                SELECT r.id, d.day
                FROM bar_pos_sigarette_records r
                JOIN operational_days d ON d.id = r.operational_day_id
                WHERE d.day > ?
                ORDER BY d.day, r.id
                LIMIT 1
                """,
                (day["day"],),
            ).fetchone()
            if later_bar_pos is not None:
                raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={
                        "message": "Impossibile modificare lo storico Bar/POS dopo una giornata successiva",
                        "first_later_day": later_bar_pos["day"],
                    },
                )
            previous_bar_pos_row = conn.execute(
                "SELECT * FROM bar_pos_sigarette_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_bar_pos_row is not None:
                previous_bar_pos_record = serialize_module_record(previous_bar_pos_row, "bar-pos")
            try:
                enriched_payload = calculate_bar_pos_for_day(
                    conn,
                    payload.operational_day_id,
                    dict(payload.payload),
                    day["day"],
                )
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="bar_pos_sigarette_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            payload.amount = float(enriched_payload["computed"]["total_versamenti"])
        elif module_name == "esattore":
            later_esattore = conn.execute(
                """
                SELECT r.id, d.day
                FROM esattore_records r
                JOIN operational_days d ON d.id = r.operational_day_id
                WHERE d.day > ?
                ORDER BY d.day, r.id
                LIMIT 1
                """,
                (day["day"],),
            ).fetchone()
            if later_esattore is not None:
                raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={
                        "message": "Impossibile modificare lo storico Esattore dopo una giornata successiva",
                        "first_later_day": later_esattore["day"],
                    },
                )
            previous_esattore_row = conn.execute(
                "SELECT * FROM esattore_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            if previous_esattore_row is not None:
                previous_esattore_record = serialize_module_record(previous_esattore_row, "esattore")
            try:
                enriched_payload = calculate_esattore_for_day(
                    conn,
                    payload.operational_day_id,
                    dict(payload.payload),
                    day["day"],
                )
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="esattore_records",
                    record_id=day.get("day"),
                    details={"error": str(exc)},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            payload.amount = float(enriched_payload["computed"]["versato_corrente"])
        elif module_name == "cash":
            latest_row = conn.execute(
                "SELECT * FROM cash_records WHERE operational_day_id = ? ORDER BY id DESC LIMIT 1",
                (payload.operational_day_id,),
            ).fetchone()
            latest = row_to_dict(latest_row)
            previous_payload = (latest or {}).get("payload") or {}
            previous_version = int(previous_payload.get("version", 0))
            expected_version = int(enriched_payload.get("expected_version", 0))
            if expected_version != previous_version:
                raise HTTPException(
                    status_code=status.HTTP_409_CONFLICT,
                    detail={"message": "Cash session version conflict", "current_version": previous_version},
                )
            previous_fields = previous_payload.get("fields", {})
            submitted_fields = enriched_payload.get("fields", {})
            if not isinstance(submitted_fields, dict):
                raise HTTPException(status_code=422, detail="fields must be an object")
            merged_fields = {**previous_fields, **submitted_fields}
            system_cells, missing, provenance = derive_cash_system_cells(conn, payload.operational_day_id)
            try:
                calculated = calculate_cash(merged_fields, system_cells, missing_sources=missing)
            except ValueError as exc:
                write_validation_failure(
                    conn,
                    user_id=user["id"],
                    entity_table="cash_records",
                    record_id=day.get("day"),
                    details={"error": str(exc), "version": previous_version},
                    request=request,
                )
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            version = previous_version + 1
            enriched_payload = {
                **calculated,
                "version": version,
                "date": day.get("day"),
                "shift": enriched_payload.get("shift", "giorno"),
                "source_provenance": provenance,
                "module": module_name,
                "module_label": MODULE_LABELS[module_name],
            }
            payload.amount = float(calculated["computed"]["cash_total"])
        if payload.daily_version is not None:
            enriched_payload["daily_version"] = payload.daily_version
        cursor = conn.execute(
            f"""
            INSERT INTO {table} (operational_day_id, amount, payload, created_by, updated_by, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                payload.operational_day_id,
                payload.amount,
                json.dumps(enriched_payload, ensure_ascii=False, default=str),
                user["id"],
                user["id"],
                now,
                now,
            ),
        )
        new = serialize_module_record(get_row_or_404(conn, table, cursor.lastrowid), module_name)
        if module_name == "cash":
            previous_fields = previous_payload.get("fields", {})
            for coordinate, final_value in enriched_payload["fields"].items():
                old_value = previous_fields.get(coordinate)
                if str(old_value or "0.00") == str(final_value):
                    continue
                write_audit(
                    conn,
                    user_id=user["id"],
                    action="cash_field_update",
                    entity_table="cash_records",
                    record_id=f"{new['id']}:{coordinate}",
                    old_value={"value": old_value, "excel_coordinate": coordinate},
                    new_value={"value": final_value, "final_value": final_value, "excel_coordinate": coordinate},
                    request=request,
                )
            write_audit(
                conn,
                user_id=user["id"],
                action="cash_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value={"version": previous_version},
                new_value={"version": enriched_payload["version"], "computed": enriched_payload["computed"]},
                request=request,
            )
        elif module_name == "vlt":
            write_audit(
                conn,
                user_id=user["id"],
                action="vlt_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_vlt_record,
                new_value=new,
                request=request,
            )
        elif module_name == "sport":
            write_audit(
                conn,
                user_id=user["id"],
                action="sport_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_sport_record,
                new_value=new,
                request=request,
            )
        elif module_name == "fastbet":
            write_audit(
                conn,
                user_id=user["id"],
                action="fastbet_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_fastbet_record,
                new_value=new,
                request=request,
            )
        elif module_name == "bar-pos":
            write_audit(
                conn,
                user_id=user["id"],
                action="bar_pos_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_bar_pos_record,
                new_value=new,
                request=request,
            )
        elif module_name == "esattore":
            write_audit(
                conn,
                user_id=user["id"],
                action="esattore_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_esattore_record,
                new_value=new,
                request=request,
            )
        elif module_name == "refill":
            write_audit(
                conn,
                user_id=user["id"],
                action="refill_snapshot_create",
                entity_table=table,
                record_id=new["id"],
                old_value=previous_refill_record,
                new_value=new,
                request=request,
            )
        elif module_name in {"spese-fiches", "spese", "expenses"}:
            write_audit(
                conn,
                user_id=user["id"],
                action="expenses_entry_create" if expenses_record_kind == "EXPENSE_ENTRY" else "chips_movement_create",
                entity_table=table,
                record_id=new["id"],
                old_value=None,
                new_value=new,
                request=request,
            )
        else:
            write_audit(conn, user_id=user["id"], action="create", entity_table=table, record_id=new["id"], old_value=None, new_value=new, request=request)
        return new


@app.patch("/{module_name}/{record_id}")
def update_module_record(
    module_name: str,
    record_id: int,
    payload: ModuleRecordUpdate,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER, ROLE_OPERATOR)),
) -> dict[str, Any]:
    table = module_or_404(module_name)
    if module_name in {"cash", "vlt", "sport", "fastbet", "bar-pos", "esattore", "refill", "spese-fiches", "spese", "expenses"}:
        detail = {
            "cash": "Cash snapshots are immutable; create a new version",
            "vlt": "VLT snapshots are immutable; create a corrected snapshot",
            "sport": "Sport/VR/Ippica snapshots are immutable; create a corrected snapshot",
            "fastbet": "Fastbet snapshots are immutable; create a corrected snapshot",
            "bar-pos": "Bar/POS snapshots are immutable; create a corrected snapshot",
            "esattore": "Esattore snapshots are immutable; create a corrected snapshot",
            "refill": "Refill snapshots are immutable; create a corrected snapshot",
            "spese-fiches": "Spese/Fiches records are immutable; create a correcting entry",
            "spese": "Spese/Fiches records are immutable; create a correcting entry",
            "expenses": "Spese/Fiches records are immutable; create a correcting entry",
        }[module_name]
        raise HTTPException(status_code=status.HTTP_405_METHOD_NOT_ALLOWED, detail=detail)
    changes = payload.model_dump(exclude_unset=True)
    if not changes:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="No changes supplied")
    if "payload" in changes:
        enriched_payload = dict(changes["payload"])
        enriched_payload.setdefault("module", module_name)
        enriched_payload.setdefault("module_label", MODULE_LABELS.get(module_name, module_name))
        if "cash_cells" in enriched_payload:
            raise HTTPException(
                status_code=422,
                detail="cash_cells is server-managed and cannot be submitted by clients",
            )
        changes["payload"] = json.dumps(enriched_payload, ensure_ascii=False, default=str)
    changes.update({"updated_by": user["id"], "updated_at": iso_now()})
    with db() as conn:
        old = serialize_module_record(get_row_or_404(conn, table, record_id), module_name)
        if "operational_day_id" in changes:
            assert_operational_day_open(conn, changes["operational_day_id"])
        else:
            assert_operational_day_open(conn, old["operational_day_id"])
        assignments = ", ".join(f"{key} = ?" for key in changes)
        conn.execute(f"UPDATE {table} SET {assignments} WHERE id = ?", (*changes.values(), record_id))
        new = serialize_module_record(get_row_or_404(conn, table, record_id), module_name)
        write_audit(conn, user_id=user["id"], action="update", entity_table=table, record_id=record_id, old_value=old, new_value=new, request=request)
        return new


@app.delete("/{module_name}/{record_id}")
def delete_module_record(
    module_name: str,
    record_id: int,
    request: Request,
    user: dict[str, Any] = Depends(require_roles(ROLE_ADMIN, ROLE_MANAGER)),
) -> dict[str, bool]:
    table = module_or_404(module_name)
    if module_name in {"cash", "vlt", "sport", "fastbet", "bar-pos", "esattore", "refill", "spese-fiches", "spese", "expenses"}:
        detail = {
            "cash": "Cash snapshots cannot be deleted; use a future void workflow",
            "vlt": "VLT snapshots cannot be deleted; use a future void workflow",
            "sport": "Sport/VR/Ippica snapshots cannot be deleted; use a future void workflow",
            "fastbet": "Fastbet snapshots cannot be deleted; use a future void workflow",
            "bar-pos": "Bar/POS snapshots cannot be deleted; use a future void workflow",
            "esattore": "Esattore snapshots cannot be deleted; use a future void workflow",
            "refill": "Refill snapshots cannot be deleted; use a future void workflow",
            "spese-fiches": "Spese/Fiches records cannot be deleted; create a reversing entry",
            "spese": "Spese/Fiches records cannot be deleted; create a reversing entry",
            "expenses": "Spese/Fiches records cannot be deleted; create a reversing entry",
        }[module_name]
        raise HTTPException(status_code=status.HTTP_405_METHOD_NOT_ALLOWED, detail=detail)
    with db() as conn:
        old = serialize_module_record(get_row_or_404(conn, table, record_id), module_name)
        conn.execute(f"DELETE FROM {table} WHERE id = ?", (record_id,))
        write_audit(conn, user_id=user["id"], action="delete", entity_table=table, record_id=record_id, old_value=old, new_value=None, request=request)
    return {"ok": True}
