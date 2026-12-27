from __future__ import annotations

import json
import csv
import io
import shutil
import sqlite3
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from backend import main


SOURCE = Path(__file__).resolve().parents[1] / "Contabilità Palace 2026.xlsx"
pytestmark = pytest.mark.skipif(not SOURCE.is_file(), reason="Workbook Palace privato non disponibile")


@pytest.fixture
def legacy_app(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    database = tmp_path / "legacy.sqlite3"
    workbook = tmp_path / SOURCE.name
    shutil.copy2(SOURCE, workbook)
    monkeypatch.setattr(main, "DATABASE_PATH", database)
    monkeypatch.setattr(main, "EXCEL_SOURCE_PATH", workbook)
    monkeypatch.setattr(main, "DEFAULT_ADMIN_EMAIL", "legacy-admin@palace.local")
    monkeypatch.setattr(main, "DEFAULT_ADMIN_PASSWORD", "legacy-password")
    main.init_db()
    client = TestClient(main.app)
    login = client.post("/auth/login", json={"email": "legacy-admin@palace.local", "password": "legacy-password"})
    assert login.status_code == 200, login.text
    headers = {"Authorization": f"Bearer {login.json()['access_token']}"}

    preview = client.get("/admin/excel-import/spese-fiches/preview", headers=headers).json()
    imported = client.post(
        "/admin/excel-import/spese-fiches/apply",
        headers=headers,
        json={"source_sha256": preview["source"]["sha256"], "confirm": True},
    )
    assert imported.status_code == 200, imported.text

    with main.db() as conn:
        day = conn.execute("SELECT id FROM operational_days WHERE day = '2026-10-14'").fetchone()
        now = main.iso_now()
        if day is None:
            cursor = conn.execute(
                """
                INSERT INTO operational_days (day, status, notes, created_by, updated_by, created_at, updated_at)
                VALUES ('2026-10-14', 'closed', 'Test legacy', 1, 1, ?, ?)
                """,
                (now, now),
            )
            day_id = cursor.lastrowid
        else:
            day_id = day["id"]
        cursor = conn.execute(
            """
            INSERT INTO expenses_records
                (operational_day_id, amount, payload, created_by, updated_by, created_at, updated_at)
            VALUES (?, -86, ?, 1, 1, ?, ?)
            """,
            (
                day_id,
                json.dumps({"gg": "2026-10-14", "tipo": "spesa", "documento": "Scontrino 442", "importo": -86}),
                now,
                now,
            ),
        )
        legacy_id = cursor.lastrowid
    yield client, headers, database, legacy_id


def disposition(client: TestClient, headers: dict[str, str], record_id: int, action: str, expected: str):
    return client.post(
        f"/admin/expenses/legacy-records/{record_id}/disposition",
        headers=headers,
        json={
            "action": action,
            "expected_status": expected,
            "reason": "Record prototipale estraneo allo storico Excel verificato",
            "confirm": True,
        },
    )


def test_quarantine_and_restore_are_reversible_and_change_all_read_paths(legacy_app) -> None:
    client, headers, _, legacy_id = legacy_app
    before = client.get("/expenses/summary?from=2026-01-01&to=2026-12-31", headers=headers).json()
    assert before["totals"]["outflows"] is None
    assert before["dispositions"] == {"active_legacy_records": 1, "quarantined_legacy_records": 0}

    quarantined = disposition(client, headers, legacy_id, "QUARANTINE", "ACTIVE")
    assert quarantined.status_code == 200, quarantined.text
    assert quarantined.json()["current_status"] == "QUARANTINED"
    assert quarantined.json()["excluded_from_summary"] is True

    after = client.get("/expenses/summary?from=2026-01-01&to=2026-12-31", headers=headers).json()
    assert after["totals"]["outflows"] == "1772.57"
    assert after["totals"]["inflows"] == "1771.12"
    assert after["cash_cells"]["M22"] == "1.45"
    assert after["dispositions"] == {"active_legacy_records": 0, "quarantined_legacy_records": 1}
    with main.db() as conn:
        cash_book = main.expenses_summary_for_day(conn, "2026-12-31")
    assert cash_book["cash_cells"]["M22"] == "16.45"
    assert all(record["id"] != legacy_id for record in client.get("/spese-fiches", headers=headers).json())
    for endpoint in ("/reports/spese-fiches/csv", "/reports/csv"):
        report_rows = list(csv.DictReader(io.StringIO(client.get(endpoint, headers=headers).text)))
        assert not any(
            row["module"] == "spese-fiches" and row["id"] == str(legacy_id)
            for row in report_rows
        )

    restored = disposition(client, headers, legacy_id, "RESTORE", "QUARANTINED")
    assert restored.status_code == 200, restored.text
    assert restored.json()["current_status"] == "ACTIVE"
    restored_summary = client.get("/expenses/summary?from=2026-01-01&to=2026-12-31", headers=headers).json()
    assert restored_summary["totals"]["outflows"] is None
    assert restored_summary["dispositions"]["active_legacy_records"] == 1


def test_permissions_validation_conflict_and_canonical_protection(legacy_app) -> None:
    client, headers, _, legacy_id = legacy_app
    missing_confirmation = client.post(
        f"/admin/expenses/legacy-records/{legacy_id}/disposition",
        headers=headers,
        json={"action": "QUARANTINE", "expected_status": "ACTIVE", "reason": "Motivo", "confirm": False},
    )
    assert missing_confirmation.status_code == 422

    quarantined = disposition(client, headers, legacy_id, "QUARANTINE", "ACTIVE")
    assert quarantined.status_code == 200
    stale = disposition(client, headers, legacy_id, "QUARANTINE", "ACTIVE")
    assert stale.status_code == 409

    canonical_id = client.get("/expenses/entries", headers=headers).json()[0]["id"]
    canonical = disposition(client, headers, canonical_id, "QUARANTINE", "ACTIVE")
    assert canonical.status_code == 409

    with main.db() as conn:
        now = main.iso_now()
        conn.execute(
            """
            INSERT INTO users (name, email, password_hash, role, is_active, created_at, updated_at)
            VALUES ('Manager', 'manager@palace.local', ?, 'manager', 1, ?, ?)
            """,
            (main.hash_password("manager-password"), now, now),
        )
    login = client.post("/auth/login", json={"email": "manager@palace.local", "password": "manager-password"}).json()
    manager_headers = {"Authorization": f"Bearer {login['access_token']}"}
    assert client.get("/admin/expenses/legacy-records", headers=manager_headers).status_code == 200
    assert disposition(client, manager_headers, legacy_id, "RESTORE", "QUARANTINED").status_code == 403


def test_disposition_and_audit_rollback_together_and_ledger_is_append_only(
    legacy_app,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    client, headers, database, legacy_id = legacy_app
    original_write_audit = main.write_audit

    def fail_audit(*args, **kwargs):
        if kwargs.get("action") == "legacy_expense_quarantine":
            raise RuntimeError("forced audit failure")
        return original_write_audit(*args, **kwargs)

    monkeypatch.setattr(main, "write_audit", fail_audit)
    failing_client = TestClient(main.app, raise_server_exceptions=False)
    response = disposition(failing_client, headers, legacy_id, "QUARANTINE", "ACTIVE")
    assert response.status_code == 500
    with sqlite3.connect(database) as conn:
        assert conn.execute("SELECT COUNT(*) FROM expense_record_dispositions").fetchone()[0] == 0

    monkeypatch.setattr(main, "write_audit", original_write_audit)
    assert disposition(client, headers, legacy_id, "QUARANTINE", "ACTIVE").status_code == 200
    with sqlite3.connect(database) as conn:
        disposition_id = conn.execute("SELECT id FROM expense_record_dispositions").fetchone()[0]
        with pytest.raises(sqlite3.IntegrityError, match="append-only"):
            conn.execute("UPDATE expense_record_dispositions SET reason = 'alterato' WHERE id = ?", (disposition_id,))
        with pytest.raises(sqlite3.IntegrityError, match="append-only"):
            conn.execute("DELETE FROM expense_record_dispositions WHERE id = ?", (disposition_id,))


def test_restore_rejects_a_record_changed_outside_the_application(legacy_app) -> None:
    client, headers, database, legacy_id = legacy_app
    assert disposition(client, headers, legacy_id, "QUARANTINE", "ACTIVE").status_code == 200
    with sqlite3.connect(database) as conn:
        conn.execute("UPDATE expenses_records SET amount = -99 WHERE id = ?", (legacy_id,))
        conn.commit()

    restored = disposition(client, headers, legacy_id, "RESTORE", "QUARANTINED")
    assert restored.status_code == 409
    assert "cambiato dopo la quarantena" in restored.text
