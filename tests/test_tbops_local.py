from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path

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
        for module in ("vlt", "refill", "esattore", "bar", "siga", "sport", "fastbet", "gv", "spese", "cassa", "report"):
            response = self.client.get(f"/tbops/page/{module}", headers=self.headers)
            self.assertEqual(response.status_code, 200, response.text)
            self.assertIn("<html>", response.json()["html"])
        imported = self.client.post("/tbops/import-history", headers=self.headers)
        self.assertEqual(imported.status_code, 200, imported.text)
        self.assertEqual(imported.json()["result"]["imported"]["VLT"], 341)
        self.assertEqual(imported.json()["result"]["cash"]["t"]["gv"], -23)
        live_sources = self.client.get("/tbops/cash-sources", headers=self.headers)
        self.assertEqual(live_sources.status_code, 200, live_sources.text)
        self.assertEqual(live_sources.json()["result"]["cells"]["M13"], -442.95)
        second = self.client.post("/tbops/import-history", headers=self.headers)
        self.assertEqual(second.status_code, 422)
        cash = self.client.post("/tbops/call", headers=self.headers,
                                json={"method": "calcolaCassa", "args": ["2026-12-04", {}]})
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["result"]["tot"]["sport"], 17522.84)
        self.assertEqual(cash.json()["result"]["tot"]["refill"], 400)
        day = self.client.post("/operational-days", headers=self.headers,
                               json={"day": "2026-12-04", "status": "open"})
        self.assertEqual(day.status_code, 201, day.text)
        with main.db() as conn:
            cells, missing, provenance = main.derive_cash_system_cells(conn, day.json()["id"])
        self.assertEqual(cells["M13"], "-442.95")
        self.assertEqual(cells["M14"], "4019.05")
        self.assertEqual(cells["M16"], "511.14")
        self.assertEqual(cells["M17"], "17522.84")
        self.assertEqual(cells["M21"], "120")
        self.assertEqual(cells["M23"], "400")
        self.assertEqual(cells["AJ12"], "0")
        self.assertFalse(any(item.startswith("M13:") for item in missing))
        self.assertEqual(provenance["M13"], "tbops.esattore.M13")

    def test_saved_gratta_vinci_updates_new_cash_and_is_audited(self) -> None:
        save = self.client.post("/tbops/call", headers=self.headers,
                                json={"method": "salvaGv", "args": ["2026-12-04", {"pag1": "25", "prelievo": "10"}]})
        self.assertEqual(save.status_code, 200, save.text)
        cash = self.client.post("/tbops/call", headers=self.headers,
                                json={"method": "calcolaCassa", "args": ["2026-12-04", {}]})
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["result"]["tot"]["gv"], -15)
        audit = self.client.get("/audit-log", headers=self.headers).json()
        self.assertTrue(any(row["action"] == "tbops_salvaGv" for row in audit))
        with main.db() as conn:
            self.assertIsNotNone(conn.execute("SELECT name FROM sqlite_master WHERE name='cash_records'").fetchone())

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
            ("salvaCassa", ["2026-12-04", {"b0": "1"}]),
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
        cash = self.client.post("/tbops/call", headers=self.headers,
                                json={"method": "calcolaCassa", "args": ["2026-12-04", {}]})
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["result"]["tot"]["gv"], -15)
        self.assertEqual(cash.json()["result"]["tot"]["refill"], 30)


if __name__ == "__main__":
    unittest.main()
