from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from backend import main


SOURCE = Path(__file__).resolve().parents[1] / "Contabilità Palace 2026.xlsx"
pytestmark = pytest.mark.skipif(not SOURCE.is_file(), reason="Workbook Palace privato non disponibile")


@pytest.fixture
def isolated_import_app(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    database = tmp_path / "isolated.sqlite3"
    workbook = tmp_path / SOURCE.name
    shutil.copy2(SOURCE, workbook)
    monkeypatch.setattr(main, "DATABASE_PATH", database)
    monkeypatch.setattr(main, "EXCEL_SOURCE_PATH", workbook)
    monkeypatch.setattr(main, "DEFAULT_ADMIN_EMAIL", "import-admin@palace.local")
    monkeypatch.setattr(main, "DEFAULT_ADMIN_PASSWORD", "import-password")
    main.init_db()
    client = TestClient(main.app)
    login = client.post("/auth/login", json={"email": "import-admin@palace.local", "password": "import-password"})
    assert login.status_code == 200, login.text
    headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
    yield client, headers, database, workbook


def _preview(client: TestClient, headers: dict[str, str]) -> dict:
    response = client.get("/admin/excel-import/spese-fiches/preview", headers=headers)
    assert response.status_code == 200, response.text
    return response.json()


def _apply(client: TestClient, headers: dict[str, str], source_hash: str):
    return client.post(
        "/admin/excel-import/spese-fiches/apply",
        headers=headers,
        json={"source_sha256": source_hash, "confirm": True},
    )


def test_apply_is_idempotent_on_an_isolated_database(isolated_import_app) -> None:
    client, headers, _, _ = isolated_import_app
    preview = _preview(client, headers)

    first = _apply(client, headers, preview["source"]["sha256"])
    second = _apply(client, headers, preview["source"]["sha256"])

    assert first.status_code == 200, first.text
    assert first.json()["imported"] == 26
    assert first.json()["skipped"] == 0
    assert second.status_code == 200, second.text
    assert second.json()["imported"] == 0
    assert second.json()["skipped"] == 26
    after = _preview(client, headers)
    assert after["ledger"] == {"new_records": 0, "already_imported": 26, "conflicts": 0}


def test_apply_rejects_a_file_changed_after_preview(isolated_import_app) -> None:
    client, headers, _, workbook = isolated_import_app
    preview = _preview(client, headers)
    with workbook.open("ab") as handle:
        handle.write(b"\nchanged-after-preview")

    response = _apply(client, headers, preview["source"]["sha256"])

    assert response.status_code == 409
    assert "cambiato dopo l'anteprima" in response.text
    with main.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM excel_import_records").fetchone()[0] == 0
        assert conn.execute("SELECT COUNT(*) FROM expenses_records").fetchone()[0] == 0


def test_existing_source_key_with_different_hash_blocks_preview_and_apply(isolated_import_app) -> None:
    client, headers, _, _ = isolated_import_app
    preview = _preview(client, headers)
    applied = _apply(client, headers, preview["source"]["sha256"])
    assert applied.status_code == 200, applied.text
    with main.db() as conn:
        conn.execute(
            "UPDATE excel_import_records SET record_hash = ? WHERE module = ? AND source_key = ?",
            ("f" * 64, "spese-fiches", "SPESE $ FICHES!F9:G9"),
        )

    conflicted = _preview(client, headers)
    response = _apply(client, headers, preview["source"]["sha256"])

    assert conflicted["can_apply"] is False
    assert conflicted["ledger"]["conflicts"] == 1
    assert response.status_code == 409
    assert "Conflitto" in response.text


def test_import_rolls_back_every_record_when_a_mid_batch_audit_fails(
    isolated_import_app,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    client, headers, _, _ = isolated_import_app
    preview = _preview(client, headers)
    original_write_audit = main.write_audit
    record_events = 0

    def fail_during_second_record(*args, **kwargs):
        nonlocal record_events
        if kwargs.get("action") == "excel_import_record_create":
            record_events += 1
            if record_events == 2:
                raise RuntimeError("forced audit failure")
        return original_write_audit(*args, **kwargs)

    monkeypatch.setattr(main, "write_audit", fail_during_second_record)
    failing_client = TestClient(main.app, raise_server_exceptions=False)
    response = _apply(failing_client, headers, preview["source"]["sha256"])

    assert response.status_code == 500
    with main.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM excel_import_records").fetchone()[0] == 0
        assert conn.execute("SELECT COUNT(*) FROM expenses_records").fetchone()[0] == 0
        assert conn.execute("SELECT COUNT(*) FROM operational_days").fetchone()[0] == 0


def test_manager_can_preview_but_cannot_apply(isolated_import_app) -> None:
    client, headers, _, _ = isolated_import_app
    created = client.post(
        "/users",
        headers=headers,
        json={
            "name": "Import Manager",
            "email": "import-manager@palace.local",
            "password": "manager-password",
            "role": "manager",
            "is_active": True,
        },
    )
    assert created.status_code == 201, created.text
    login = client.post("/auth/login", json={"email": "import-manager@palace.local", "password": "manager-password"})
    manager_headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
    preview = _preview(client, manager_headers)

    response = _apply(client, manager_headers, preview["source"]["sha256"])

    assert response.status_code == 403
