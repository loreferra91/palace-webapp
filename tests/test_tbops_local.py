from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

from backend import main


class TbopsLocalTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.original_path = main.DATABASE_PATH
        self.original_email = main.DEFAULT_ADMIN_EMAIL
        self.original_password = main.DEFAULT_ADMIN_PASSWORD
        main.DATABASE_PATH = Path(self.temp.name) / "palace.sqlite3"
        main.DEFAULT_ADMIN_EMAIL = "admin@example.test"
        main.DEFAULT_ADMIN_PASSWORD = "test-password"
        main.init_db()
        self.client = TestClient(main.app)
        login = self.client.post("/auth/login", json={"email": "admin@example.test", "password": "test-password"})
        self.headers = {"Authorization": f"Bearer {login.json()['access_token']}"}

    def tearDown(self) -> None:
        main.DATABASE_PATH = self.original_path
        main.DEFAULT_ADMIN_EMAIL = self.original_email
        main.DEFAULT_ADMIN_PASSWORD = self.original_password
        self.temp.cleanup()

    def test_all_new_pages_render_and_history_feeds_cash(self) -> None:
        empty_sources = self.client.get("/tbops/cash-sources", headers=self.headers)
        self.assertEqual(empty_sources.status_code, 200, empty_sources.text)
        self.assertFalse(any(empty_sources.json()["result"]["available"].values()))
        for module in ("vlt", "refill", "esattore", "bar", "siga", "sport", "fastbet", "gv", "spese", "report"):
            response = self.client.get(f"/tbops/page/{module}", headers=self.headers)
            self.assertEqual(response.status_code, 200, response.text)
            self.assertIn("<html>", response.json()["html"])
        self.assertEqual(self.client.get("/tbops/page/cassa", headers=self.headers).status_code, 422)
        imported = self.client.post("/tbops/import-history", headers=self.headers)
        self.assertEqual(imported.status_code, 200, imported.text)
        self.assertEqual(imported.json()["result"]["imported"]["VLT"], 341)
        self.assertEqual(imported.json()["result"]["cash"]["t"]["gv"], -23)
        register = self.client.get("/tbops/operations?module=vlt&limit=2", headers=self.headers)
        self.assertEqual(register.status_code, 200, register.text)
        self.assertEqual(register.json()["total"], 341)
        self.assertEqual(len(register.json()["items"]), 2)
        self.assertEqual(register.json()["items"][0]["module"], "vlt")
        self.assertGreaterEqual(register.json()["items"][0]["day"], register.json()["items"][1]["day"])
        live_sources = self.client.get("/tbops/cash-sources", headers=self.headers)
        self.assertEqual(live_sources.status_code, 200, live_sources.text)
        self.assertEqual(live_sources.json()["result"]["cells"]["M13"], -442.95)
        second = self.client.post("/tbops/import-history", headers=self.headers)
        self.assertEqual(second.status_code, 422)
        self.assertEqual(live_sources.json()["result"]["cash"]["t"]["sport"], 17522.84)
        self.assertEqual(live_sources.json()["result"]["cash"]["t"]["refill"], 400)
        day = self.client.post("/operational-days", headers=self.headers,
                               json={"day": "2026-12-04", "status": "open"})
        self.assertEqual(day.status_code, 201, day.text)
        with main.db() as conn:
            cells, missing, provenance = main.derive_cash_system_cells(conn, day.json()["id"])
        self.assertEqual(cells["M13"], "-442.95")
        self.assertEqual(cells["M14"], "4019.05")
        self.assertEqual(cells["M16"], "511.14")
        self.assertEqual(cells["M17"], "17522.84")
        # FICHES is a single mutable balance, imported after the selected day.
        # Without a dated revision, its historical value cannot be inferred.
        self.assertNotIn("M21", cells)
        self.assertTrue(any("M21: saldo FICHES aggiornato" in item for item in missing))
        self.assertEqual(cells["M23"], "400")
        self.assertEqual(cells["AJ12"], "0")
        self.assertFalse(any(item.startswith("M13:") for item in missing))
        self.assertEqual(provenance["M13"], "tbops.esattore.M13@2026-12-04")

    def test_cash_sources_exclude_future_rows_and_blank_vlt_is_incomplete(self) -> None:
        day = self.client.post("/operational-days", headers=self.headers,
                               json={"day": "2026-12-04", "status": "open"})
        self.assertEqual(day.status_code, 201, day.text)
        blank = self.client.post("/tbops/call", headers=self.headers,
                                 json={"method": "salvaVlt", "args": ["2026-12-04", {}]})
        self.assertEqual(blank.status_code, 200, blank.text)
        first_sources = self.client.get("/tbops/cash-sources?day=2026-12-04", headers=self.headers).json()["result"]
        self.assertFalse(first_sources["available"]["AJ12"])
        self.assertIn("AJ12", first_sources["missing_reasons"])

        for saved_day, amount in (("2026-12-04", "10"), ("2026-12-05", "20")):
            saved = self.client.post("/tbops/call", headers=self.headers,
                                     json={"method": "salvaVlt", "args": [saved_day, {"g0_3": amount}]})
            self.assertEqual(saved.status_code, 200, saved.text)
        historical = self.client.get("/tbops/cash-sources?day=2026-12-04", headers=self.headers).json()["result"]
        self.assertEqual(historical["day"], "2026-12-04")
        self.assertEqual(historical["cells"]["AJ12"], 10)
        current = self.client.get("/tbops/cash-sources?day=2026-12-05", headers=self.headers).json()["result"]
        self.assertEqual(current["cells"]["AJ12"], 20)
        with main.db() as conn:
            cells, missing, provenance = main.derive_cash_system_cells(conn, day.json()["id"])
        self.assertEqual(cells["AJ12"], "10")
        self.assertEqual(provenance["AJ12"], "tbops.vlt.AJ12@2026-12-04")
        self.assertFalse(any(item.startswith("AJ12:") for item in missing))

    def test_fastbet_cumulative_is_limited_to_selected_day(self) -> None:
        day = self.client.post("/operational-days", headers=self.headers,
                               json={"day": "2026-12-04", "status": "open"})
        self.assertEqual(day.status_code, 201, day.text)
        for saved_day, amount in (("2026-12-04", "10"), ("2026-12-05", "20")):
            saved = self.client.post("/tbops/call", headers=self.headers,
                                     json={"method": "salvaFastbet", "args": [saved_day, {"ricarica": amount}]})
            self.assertEqual(saved.status_code, 200, saved.text)
        with main.db() as conn:
            cells, _, _ = main.derive_cash_system_cells(conn, day.json()["id"])
        self.assertEqual(cells["M16"], "10")

    def test_saved_gratta_vinci_updates_new_cash_and_is_audited(self) -> None:
        save = self.client.post("/tbops/call", headers=self.headers,
                                json={"method": "salvaGv", "args": ["2026-12-04", {"pag1": "25", "prelievo": "10"}]})
        self.assertEqual(save.status_code, 200, save.text)
        cash = self.client.get("/tbops/cash-sources?day=2026-12-04", headers=self.headers)
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["result"]["cash"]["t"]["gv"], -15)
        audit = self.client.get("/audit-log", headers=self.headers).json()
        self.assertTrue(any(row["action"] == "tbops_salvaGv" for row in audit))
        with main.db() as conn:
            self.assertIsNotNone(conn.execute("SELECT name FROM sqlite_master WHERE name='cash_records'").fetchone())

    def test_new_module_register_tracks_current_rows_and_audit_identifies_module(self) -> None:
        empty = self.client.get("/tbops/operations", headers=self.headers)
        self.assertEqual(empty.json()["total"], 0)
        first = self.client.post("/tbops/call", headers=self.headers, json={
            "method": "salvaRefill", "args": ["2026-12-04", [
                {"awp": "9", "op": "FABIO", "imp": "50"},
                {"awp": "10", "op": "MARCO", "imp": "25"},
            ], "20"],
        })
        self.assertEqual(first.status_code, 200, first.text)
        operations = self.client.get("/tbops/operations?module=refill&day=2026-12-04", headers=self.headers).json()
        self.assertEqual(operations["total"], 3)
        self.assertEqual({row["sheet"] for row in operations["items"]}, {"REFILL", "REFILL_RICEVUTI"})
        page = self.client.get("/tbops/operations?module=refill&day=2026-12-04&limit=1&offset=1", headers=self.headers).json()
        self.assertEqual(len(page["items"]), 1)
        self.assertEqual(page["total"], 3)
        self.assertEqual(self.client.get("/tbops/operations?module=unknown", headers=self.headers).status_code, 404)
        audit = self.client.get("/audit-log", headers=self.headers).json()
        saved = next(row for row in audit if row["action"] == "tbops_salvaRefill")
        self.assertEqual(saved["module"], "refill")
        self.assertEqual(saved["operation_day"], "2026-12-04")

        replacement = self.client.post("/tbops/call", headers=self.headers, json={
            "method": "salvaRefill", "args": ["2026-12-04", [{"awp": "23", "op": "MARCO", "imp": "100"}], "10"],
        })
        self.assertEqual(replacement.status_code, 200, replacement.text)
        current = self.client.get("/tbops/operations?module=refill&day=2026-12-04", headers=self.headers).json()
        self.assertEqual(current["total"], 2)
        self.assertFalse(any(entry["value"] == "AWP 9" for row in current["items"] for entry in row["values"]))
        self.assertTrue(any(entry["value"] == "AWP 23" for row in current["items"] for entry in row["values"]))

    def test_operator_sees_only_own_audit_events(self) -> None:
        created = self.client.post("/users", headers=self.headers, json={
            "name": "Operatore", "email": "operator@example.test", "password": "operator-password", "role": "operator",
        })
        self.assertEqual(created.status_code, 201, created.text)
        login = self.client.post("/auth/login", json={"email": "operator@example.test", "password": "operator-password"})
        operator_headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
        saved = self.client.post("/tbops/call", headers=operator_headers,
                                 json={"method": "salvaGv", "args": ["2026-12-04", {"pag1": "25"}]})
        self.assertEqual(saved.status_code, 200, saved.text)
        own = self.client.get("/audit-log", headers=operator_headers)
        self.assertEqual(own.status_code, 200, own.text)
        self.assertTrue(any(row["action"] == "tbops_salvaGv" and row["module"] == "gv" for row in own.json()))
        self.assertFalse(any(row["action"] == "users_create" for row in own.json()))
        self.assertEqual(self.client.get("/tbops/operations?module=gv", headers=operator_headers).status_code, 200)

    def test_module_save_rolls_back_if_audit_write_fails(self) -> None:
        original = main.write_audit

        def fail_module_audit(*args, **kwargs):
            if kwargs.get("action") == "tbops_salvaGv":
                raise RuntimeError("audit unavailable")
            return original(*args, **kwargs)

        with patch.object(main, "write_audit", side_effect=fail_module_audit):
            with self.assertRaises(RuntimeError):
                self.client.post("/tbops/call", headers=self.headers,
                                 json={"method": "salvaGv", "args": ["2026-12-04", {"pag1": "25"}]})
        self.assertEqual(self.client.get("/tbops/operations?module=gv", headers=self.headers).json()["total"], 0)
        self.assertFalse(any(row["action"] == "tbops_salvaGv"
                             for row in self.client.get("/audit-log", headers=self.headers).json()))

    def test_vlt_before_and_after_fields_survive_save_and_reload(self) -> None:
        values = {f"g{i}_{k}": str(i * 100 + k + 1)
                  for i in range(5) for k in range(6)
                  if not (i == 1 and k in (2, 5))}
        saved = self.client.post("/tbops/call", headers=self.headers,
                                 json={"method": "salvaVlt", "args": ["2026-12-04", values]})
        self.assertEqual(saved.status_code, 200, saved.text)
        loaded = self.client.post("/tbops/call", headers=self.headers,
                                  json={"method": "leggiVlt", "args": ["2026-12-04"]})
        self.assertEqual(loaded.status_code, 200, loaded.text)
        self.assertTrue(loaded.json()["result"]["trovato"])
        self.assertEqual(loaded.json()["result"]["valori"],
                         {key: int(value) for key, value in values.items()})

    def test_every_operating_module_saves_and_sport_phases_keep_prior_values(self) -> None:
        calls = [
            ("salvaVlt", ["2026-12-04", {"g0_0": "100", "g0_1": "40"}]),
            ("salvaRefill", ["2026-12-04", [{"awp": "9", "op": "FABIO", "imp": "50"}], "20"]),
            ("salvaEsattore", ["2026-12-04", {"versatoSport": "10"}]),
            ("salvaBarPos", ["2026-12-04", {"barVenduto": "30"}]),
            ("salvaDistr", ["2026-12-04", {"prelievo": "5"}]),
            ("salvaSportFase", ["2026-12-04", "prec", {"gPrec": "10"}]),
            ("salvaSportFase", ["2026-12-04", "corso", {"gCorso": "5"}]),
            ("salvaSportFase", ["2026-12-04", "mattina", {"sportNetto": "8", "sportPag": "3"}]),
            ("salvaFastbet", ["2026-12-04", {"ricarica": "20", "prelievo": "5"}]),
            ("salvaGv", ["2026-12-04", {"pag1": "25", "prelievo": "10"}]),
            ("salvaSpese", ["2026-12-04", [{"desc": "Spesa", "imp": "4"}], [], "0", "0"]),
        ]
        for method, args in calls:
            response = self.client.post("/tbops/call", headers=self.headers,
                                        json={"method": method, "args": args})
            self.assertEqual(response.status_code, 200, f"{method}: {response.text}")
            if method == "salvaVlt":
                self.assertEqual(response.json()["result"]["avviso"], "")
        sport = self.client.post("/tbops/call", headers=self.headers,
                                 json={"method": "leggiSport", "args": ["2026-12-04"]})
        self.assertEqual(sport.json()["result"]["valori"]["gPrec"], 10)
        self.assertEqual(sport.json()["result"]["valori"]["gCorso"], 5)
        cash = self.client.get("/tbops/cash-sources?day=2026-12-04", headers=self.headers)
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["result"]["cash"]["t"]["gv"], -15)
        self.assertEqual(cash.json()["result"]["cash"]["t"]["refill"], 30)

    def test_legacy_cash_calls_are_blocked_but_saved_rows_remain_readable(self) -> None:
        for method in ("leggiCassa", "salvaCassa", "calcolaCassa"):
            response = self.client.post("/tbops/call", headers=self.headers,
                                        json={"method": method, "args": ["2026-12-04", {}]})
            self.assertEqual(response.status_code, 422, method)
        report = self.client.post("/tbops/call", headers=self.headers,
                                  json={"method": "reportApp", "args": ["2026-12-04"]})
        self.assertEqual(report.status_code, 200, report.text)
        with main.db() as conn:
            conn.execute(
                "INSERT INTO tbops_state (id, version, sheets_json, updated_at) VALUES (1, 1, ?, ?)",
                ('{"CONTA_CASSA":[[],["2026-12-04T12:00:00.000Z",1]]}', main.iso_now()),
            )
        history = self.client.get("/tbops/operations?module=cassa&day=2026-12-04", headers=self.headers)
        self.assertEqual(history.status_code, 200, history.text)
        self.assertEqual(history.json()["total"], 1)


if __name__ == "__main__":
    unittest.main()
