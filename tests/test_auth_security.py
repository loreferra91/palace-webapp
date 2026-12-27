from __future__ import annotations

import sqlite3
import tempfile
import unittest
from datetime import timedelta
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

from backend import main


class AuthSecurityTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.original_path = main.DATABASE_PATH
        self.original_email = main.DEFAULT_ADMIN_EMAIL
        self.original_password = main.DEFAULT_ADMIN_PASSWORD
        main.DATABASE_PATH = Path(self.temp.name) / "test.sqlite3"
        main.DEFAULT_ADMIN_EMAIL = "admin@example.test"
        main.DEFAULT_ADMIN_PASSWORD = "test-password"
        main.init_db()
        self.client = TestClient(main.app)
        login = self.client.post("/auth/login", json={
            "email": "admin@example.test", "password": "test-password",
        })
        self.assertEqual(login.status_code, 200, login.text)
        self.admin_token = login.json()["access_token"]
        self.headers = {"Authorization": f"Bearer {self.admin_token}"}

    def tearDown(self) -> None:
        main.DATABASE_PATH = self.original_path
        main.DEFAULT_ADMIN_EMAIL = self.original_email
        main.DEFAULT_ADMIN_PASSWORD = self.original_password
        self.temp.cleanup()

    def test_failed_logins_are_limited_and_correct_password_cannot_bypass_window(self) -> None:
        for _ in range(main.LOGIN_FAILURE_LIMIT - 1):
            response = self.client.post("/auth/login", json={
                "email": "admin@example.test", "password": "incorrect",
            })
            self.assertEqual(response.status_code, 401, response.text)
        blocked = self.client.post("/auth/login", json={
            "email": "admin@example.test", "password": "incorrect",
        })
        self.assertEqual(blocked.status_code, 429)
        correct = self.client.post("/auth/login", json={
            "email": "admin@example.test", "password": "test-password",
        })
        self.assertEqual(correct.status_code, 429)
        with main.db() as conn:
            conn.execute(
                "UPDATE login_attempts SET window_started_at = ?",
                ((main.utcnow() - main.LOGIN_WINDOW - timedelta(seconds=1)).isoformat(),),
            )
        recovered = self.client.post("/auth/login", json={
            "email": "admin@example.test", "password": "test-password",
        })
        self.assertEqual(recovered.status_code, 200, recovered.text)

    def test_password_change_and_deactivation_revoke_sessions(self) -> None:
        created = self.client.post("/users", headers=self.headers, json={
            "name": "Operatore", "email": "operator@example.test",
            "password": "operator-password", "role": "operator",
        })
        self.assertEqual(created.status_code, 201, created.text)
        user_id = created.json()["id"]
        original_login = self.client.post("/auth/login", json={
            "email": "operator@example.test", "password": "operator-password",
        })
        original_headers = {"Authorization": f"Bearer {original_login.json()['access_token']}"}
        changed = self.client.patch(f"/users/{user_id}", headers=self.headers, json={
            "password": "new-operator-password",
        })
        self.assertEqual(changed.status_code, 200, changed.text)
        self.assertEqual(self.client.get("/users/me", headers=original_headers).status_code, 401)
        new_login = self.client.post("/auth/login", json={
            "email": "operator@example.test", "password": "new-operator-password",
        })
        self.assertEqual(new_login.status_code, 200, new_login.text)
        new_headers = {"Authorization": f"Bearer {new_login.json()['access_token']}"}
        disabled = self.client.patch(f"/users/{user_id}", headers=self.headers, json={"is_active": False})
        self.assertEqual(disabled.status_code, 200, disabled.text)
        self.assertEqual(self.client.get("/users/me", headers=new_headers).status_code, 401)

    def test_logout_audit_does_not_store_token(self) -> None:
        response = self.client.post("/auth/logout", headers=self.headers)
        self.assertEqual(response.status_code, 200, response.text)
        with main.db() as conn:
            row = conn.execute(
                "SELECT old_value FROM audit_log WHERE action='logout' ORDER BY id DESC LIMIT 1"
            ).fetchone()
        self.assertNotIn(self.admin_token, row["old_value"])

    def test_tbops_revision_preserves_old_and_new_rows_and_rejects_large_calls(self) -> None:
        first = self.client.post("/tbops/call", headers=self.headers, json={
            "method": "salvaGv", "args": ["2026-12-04", {"pag1": "25"}],
        })
        self.assertEqual(first.status_code, 200, first.text)
        second = self.client.post("/tbops/call", headers=self.headers, json={
            "method": "salvaGv", "args": ["2026-12-04", {"pag1": "30"}],
        })
        self.assertEqual(second.status_code, 200, second.text)
        revision = self.client.get("/tbops/revisions/2", headers=self.headers)
        self.assertEqual(revision.status_code, 200, revision.text)
        self.assertEqual(revision.json()["version"], 2)
        self.assertTrue(any(
            item["old_values"] != item["new_values"]
            for item in revision.json()["items"] if item["sheet"] == "GRATTA_VINCI"
        ))
        with self.assertRaises(sqlite3.IntegrityError):
            with main.db() as conn:
                conn.execute("DELETE FROM tbops_revisions WHERE version = 1")
        oversized = self.client.post("/tbops/call", headers=self.headers, json={
            "method": "leggiGv", "args": ["x" * (main.TBOPS_ARGS_MAX_BYTES + 1)],
        })
        self.assertEqual(oversized.status_code, 413)

    def test_tbops_call_rate_limit(self) -> None:
        with patch.object(main, "TBOPS_CALL_LIMIT", 1):
            first = self.client.get("/tbops/cash-sources", headers=self.headers)
            second = self.client.get("/tbops/cash-sources", headers=self.headers)
        self.assertEqual(first.status_code, 200, first.text)
        self.assertEqual(second.status_code, 429)


if __name__ == "__main__":
    unittest.main()
