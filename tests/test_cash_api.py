from __future__ import annotations

import os
import json
import sys
import tempfile
import unittest
from pathlib import Path

from fastapi.testclient import TestClient


BACKEND_DIR = Path(__file__).resolve().parents[1] / "backend"
PRIVATE_WORKBOOK_AVAILABLE = (Path(__file__).resolve().parents[1] / "Contabilità Palace 2026.xlsx").is_file()
sys.path.insert(0, str(BACKEND_DIR))


class CashApiTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.temp_dir = tempfile.TemporaryDirectory()
        os.environ["PALACE_DB_PATH"] = str(Path(cls.temp_dir.name) / "test.sqlite3")
        os.environ["PALACE_ADMIN_EMAIL"] = "test-admin@palace.local"
        os.environ["PALACE_ADMIN_PASSWORD"] = "test-password"
        os.environ["PALACE_CASH_SOURCE_MODE"] = "legacy"
        import main

        main.init_db()
        cls.main = main
        cls.client = TestClient(main.app)
        login = cls.client.post("/auth/login", json={"email": "test-admin@palace.local", "password": "test-password"})
        cls.headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
        day = cls.client.post(
            "/operational-days",
            headers=cls.headers,
            json={"day": "2026-10-10", "status": "open"},
        )
        cls.day_id = day.json()["id"]

    @classmethod
    def tearDownClass(cls) -> None:
        os.environ.pop("PALACE_CASH_SOURCE_MODE", None)
        cls.temp_dir.cleanup()

    def test_cash_save_is_versioned_and_server_calculated(self) -> None:
        first = self.client.post(
            "/cash",
            headers=self.headers,
            json={"operational_day_id": self.day_id, "payload": {"expected_version": 0, "fields": {"M10": "100.00"}}},
        )
        self.assertEqual(first.status_code, 201, first.text)
        self.assertEqual(first.json()["payload"]["version"], 1)
        self.assertEqual(first.json()["payload"]["computed"]["cash_total"], "100.00")
        self.assertEqual(first.json()["payload"]["status"], "INCOMPLETE")
        audit = self.client.get("/audit-log", headers=self.headers).json()
        field_event = next(row for row in audit if row["action"] == "cash_field_update")
        self.assertEqual(field_event["old_value"]["value"], None)
        self.assertEqual(field_event["new_value"]["final_value"], "100.00")

        conflict = self.client.post(
            "/cash",
            headers=self.headers,
            json={"operational_day_id": self.day_id, "payload": {"expected_version": 0, "fields": {"M10": "200.00"}}},
        )
        self.assertEqual(conflict.status_code, 409)

    def test_operational_report_uses_decimal_latest_snapshots_and_all_movements(self) -> None:
        records = [
            {"id": 1, "module": "vlt", "day": "2026-11-01", "payload": {"computed": {"netwin": "99.99"}}},
            {"id": 2, "module": "vlt", "day": "2026-11-01", "payload": {"computed": {"netwin": "0.20"}}},
            {"id": 3, "module": "vlt", "day": "2026-11-02", "payload": {"computed": {"netwin": "0.10"}}},
            {"id": 4, "module": "cash", "day": "2026-11-01", "payload": {"status": "BALANCED", "computed": {"difference": "0.00"}}},
            {"id": 5, "module": "cash", "day": "2026-11-01", "payload": {"status": "INCOMPLETE", "computed": {"difference": "0.00"}}},
            {"id": 6, "module": "sport", "day": "2026-11-01", "payload": {}},
            {"id": 7, "module": "spese-fiches", "day": "2026-11-01", "payload": {"record_kind": "EXPENSE_ENTRY", "computed": {"signed_amount": "-1.00"}}},
            {"id": 8, "module": "spese-fiches", "day": "2026-11-01", "payload": {"record_kind": "EXPENSE_ENTRY", "computed": {"signed_amount": "2.00"}}},
            {"id": 9, "module": "vlt", "day": None, "payload": {"computed": {"netwin": "500.00"}}},
        ]
        summary = self.main.build_report_summary(
            records,
            self.main.date(2026, 11, 1),
            self.main.date(2026, 11, 2),
        )
        self.assertEqual(summary["formula_version"], "palace-operational-report-v1")
        self.assertEqual(summary["metrics"]["vlt_netwin"]["value"], "0.30")
        self.assertEqual(summary["metrics"]["vlt_netwin"]["snapshot_count"], 2)
        self.assertEqual(summary["metrics"]["cash_balanced"], {"count": 0, "snapshot_count": 1})
        self.assertEqual(summary["metrics"]["expense_movements"]["count"], 2)
        self.assertEqual(summary["excluded"], {"undated": 1, "superseded_snapshots": 2})
        sport = next(item for item in summary["records"] if item["module"] == "sport")
        self.assertIsNone(sport["value"])
        self.assertEqual(
            self.main.report_metric({"module": "vlt", "payload": {"computed": {"netwin": None}, "incasso": "1.25"}})["value"],
            "1.25",
        )

        unauthenticated = self.client.get("/reports/summary?day_from=2026-10-10&day_to=2026-10-10")
        self.assertEqual(unauthenticated.status_code, 401)
        response = self.client.get(
            "/reports/summary?day_from=2026-10-10&day_to=2026-10-10",
            headers=self.headers,
        )
        self.assertEqual(response.status_code, 200, response.text)
        self.assertEqual(response.json()["report_kind"], "operational_web_summary")
        self.assertEqual(len(response.json()["coverage"]), 8)
        invalid = self.client.get(
            "/reports/summary?day_from=2026-10-11&day_to=2026-10-10",
            headers=self.headers,
        )
        self.assertEqual(invalid.status_code, 422)
        unknown = self.client.get(
            "/reports/summary?day_from=2026-10-10&day_to=2026-10-10&module_name=unknown",
            headers=self.headers,
        )
        self.assertEqual(unknown.status_code, 404)
        exported = self.client.get(
            "/reports/summary/csv?day_from=2026-10-10&day_to=2026-10-10",
            headers=self.headers,
        )
        self.assertEqual(exported.status_code, 200, exported.text)
        self.assertTrue(exported.text.startswith("formula_version,module,module_label,day,record_id,indicator,value,scope,status"))

    def test_excel_vlt_report_reproduces_report_product_table(self) -> None:
        calculated = self.main.calculate_vlt(
            {
                "providers": {
                    "novomatic": {
                        "before": {"bill_in": "10", "total_payout": "2", "bet": "4"},
                        "after": {"bill_in": "1", "total_payout": "3", "bet": "5"},
                    },
                    "spielo": {
                        "before": {"incasso_den": "10", "paga": "1"},
                        "after": {"incasso_den": "5", "paga": "2"},
                    },
                    "inspired": {
                        "before": {"banconote_in": "7", "biglietti_riscossi": "2", "bet": "9"},
                        "after": {"banconote_in": "1", "biglietti_riscossi": "1", "bet": "1"},
                    },
                    "wmg": {
                        "before": {"note_in": "4", "total_paid": "1", "total_bet": "6"},
                        "after": {"note_in": "1", "total_paid": "1", "total_bet": "1"},
                    },
                    "ares": {
                        "before": {"bill_in": "3", "redeemed_tickets": "1", "total_bet": "5"},
                        "after": {"bill_in": "1", "redeemed_tickets": "1", "total_bet": "1"},
                    },
                }
            },
            {"bill_ticket_after": "0"},
            operational_day="2026-10-14",
        )
        report = self.main.build_excel_vlt_report(calculated, self.main.date(2026, 10, 14))
        self.assertEqual(report["formula_version"], "report-vlt-excel-2026-v1")
        self.assertEqual(report["status"], "COMPLETE")
        self.assertEqual([row["product"] for row in report["products"]], ["NOVO", "SPIELO", "INSPIRED", "WMG", "ARES/NEXT"])
        self.assertEqual(report["products"][0]["bill_in"], "11.00")
        self.assertEqual(report["products"][1]["bet"], "34.50")
        self.assertEqual(report["products"][4]["source_formulas"]["ticket"], "APPOGGIO!AL384+APPOGGIO!AO384")
        self.assertEqual(report["totals"], {"bill_in": "43.00", "ticket": "15.00", "bet": "66.50", "net": "28.00"})

        missing = self.client.get("/reports/excel/vlt?day=2030-01-01", headers=self.headers)
        self.assertEqual(missing.status_code, 200, missing.text)
        self.assertEqual(missing.json()["status"], "INCOMPLETE")
        self.assertIsNone(missing.json()["totals"]["bill_in"])

    def test_excel_sport_report_reproduces_product_table_without_copying_ref_error(self) -> None:
        calculated = self.main.calculate_sport(
            {
                "sport_net": "100.00",
                "sport_voided": "999.00",
                "sport_paid": "40.00",
                "ippica_net": "30.00",
                "ippica_voided": "888.00",
                "ippica_paid": "10.00",
                "virtual_net": "50.00",
                "virtual_voided": "777.00",
                "virtual_paid": "5.00",
                "operator_previous": "0.00",
                "operator_current": "0.00",
                "reported_balance": "125.00",
            },
            previous_operator_current="0.00",
        )
        report = self.main.build_excel_sport_report(calculated, self.main.date(2026, 10, 17))
        self.assertEqual(report["formula_version"], "report-sport-excel-2026-v1")
        self.assertEqual(report["status"], "COMPLETE")
        self.assertEqual([row["product"] for row in report["products"]], ["SPORT", "IPPICA", "VIRTUAL"])
        self.assertEqual(report["products"][0]["net"], "60.00")
        self.assertEqual(report["products"][1]["source_cells"], {"played": "SPORT-VR-IPPICA!U", "paid": "SPORT-VR-IPPICA!W"})
        self.assertEqual(report["products"][2]["played"], "50.00")
        self.assertEqual(report["totals"], {"played": "180.00", "paid": "55.00", "net": "125.00"})
        self.assertEqual(report["source_anomalies"][0]["cell"], "REPORT!AH291")

        missing = self.client.get("/reports/excel/sport?day=2030-01-01", headers=self.headers)
        self.assertEqual(missing.status_code, 200, missing.text)
        self.assertEqual(missing.json()["status"], "INCOMPLETE")
        self.assertIsNone(missing.json()["totals"]["played"])

    def test_excel_bar_tabacchi_report_reproduces_product_table(self) -> None:
        calculated = self.main.calculate_bar_pos(
            {
                "bar_venduto": "120.50",
                "bar_omaggio": "0",
                "bar_versamento": "0",
                "bar_pos": "0",
                "pos2_prima_00": "0",
                "pos3_prima_00": "0",
                "pos4_prima_00": "0",
                "pos4_dopo_00": "0",
                "sigarette_venduto": "30.25",
                "sigarette_versamento": "0",
                "distributore_venduto": "0",
                "distributore_scontrini_resto": "0",
                "distributore_prelievo": "0",
                "distributore_pos": "0",
            },
            previous_pos4_after="0",
            cumulative_is_trusted=True,
        )
        report = self.main.build_excel_bar_tabacchi_report(calculated, self.main.date(2026, 10, 17))
        self.assertEqual(report["formula_version"], "report-bar-tabacchi-excel-2026-v1")
        self.assertEqual(report["status"], "COMPLETE")
        self.assertEqual([row["product"] for row in report["products"]], ["RISTO-BAR", "TABACCHI"])
        self.assertEqual([row["sold"] for row in report["products"]], ["120.50", "30.25"])
        self.assertEqual(report["products"][0]["source_cell"], "BAR - POS - SIGARETTE!C")
        self.assertEqual(report["products"][1]["report_cell"], "REPORT!C25")
        self.assertEqual(report["totals"], {"sold": "150.75"})

        missing = self.client.get("/reports/excel/bar-tabacchi?day=2030-01-01", headers=self.headers)
        self.assertEqual(missing.status_code, 200, missing.text)
        self.assertEqual(missing.json()["status"], "INCOMPLETE")
        self.assertIsNone(missing.json()["totals"]["sold"])

    def test_excel_archived_trends_preserve_cached_values_and_formula_provenance(self) -> None:
        rows = [
            {"row_number": 2, "values": {"B": "2026-10-07T00:00:00"}, "formulas": {"B": "=TODAY()-1"}},
            {"row_number": 5, "values": {"G": "AGOSTO", "H": 474050, "K": 39, "L": 82809}, "formulas": {}},
            {"row_number": 6, "values": {"G": "SETTEMBRE", "H": 467186, "K": 40, "L": 104915}, "formulas": {}},
            {"row_number": 7, "values": {"G": "OTTOBRE", "H": 118275, "K": 41, "L": 55120}, "formulas": {"H": "=+VLT!BO17", "L": "=+VLT!BO61"}},
            {"row_number": 11, "values": {"G": "AGOSTO", "H": 199029.92, "K": 39, "L": 38005.18}, "formulas": {}},
            {"row_number": 12, "values": {"G": "SETTEMBRE", "H": 210792.75, "K": 40, "L": 47110.48}, "formulas": {}},
            {"row_number": 13, "values": {"G": "OTTOBRE", "H": 43350.01, "K": 41, "L": 16293.69}, "formulas": {"H": "=+VLT!BS17", "L": "=+VLT!BO115"}},
            {"row_number": 17, "values": {"G": "AGOSTO", "H": 492923.25, "K": 39, "L": 112874.95}, "formulas": {}},
            {"row_number": 18, "values": {"G": "SETTEMBRE", "H": 679160.45, "K": 40, "L": 154762.40}, "formulas": {}},
            {"row_number": 19, "values": {"G": "OTTOBRE", "H": 165519.15, "K": 41, "L": 58492.40}, "formulas": {"H": "=+'SPORT-VR-IPPICA'!AW17", "L": "=+'SPORT-VR-IPPICA'!AS115"}},
            {"row_number": 23, "values": {"G": "AGOSTO", "H": 67427.40, "K": 39, "L": 23888.76}, "formulas": {}},
            {"row_number": 24, "values": {"G": "SETTEMBRE", "H": 54782.77, "K": 40, "L": 28480.96}, "formulas": {}},
            {"row_number": 25, "values": {"G": "OTTOBRE", "H": 20705.62, "K": 41, "L": 7082.44}, "formulas": {"H": "=+'SPORT-VR-IPPICA'!AS17", "L": "=+'SPORT-VR-IPPICA'!AS61"}},
        ]
        report = self.main.build_excel_trends_report(
            {"id": 1, "source_file": "source.xlsx", "source_sha256": "a" * 64, "import_version": "archive-v1", "created_at": "2026-10-26"},
            rows,
        )
        self.assertEqual(report["formula_version"], "report-trends-excel-archive-2026-v1")
        self.assertEqual(report["status"], "COMPLETE")
        self.assertEqual(report["as_of"], "2026-10-07T00:00:00")
        groups = {group["key"]: group for group in report["groups"]}
        self.assertEqual(groups["vlt_monthly"]["points"][2]["primary"], "118275.00")
        self.assertEqual(groups["vlt_monthly"]["points"][2]["secondary"], "43350.01")
        self.assertEqual(groups["vlt_weekly"]["points"][0]["label"], "WK 39")
        self.assertEqual(groups["sport_weekly"]["points"][2]["secondary"], "7082.44")
        self.assertEqual(groups["sport_monthly"]["points"][2]["value_origin"]["primary"], "cached_formula")

        missing = self.main.build_excel_trends_report(None, [])
        self.assertEqual(missing["status"], "INCOMPLETE")
        self.assertTrue(missing["missing_sources"])

    def test_operator_can_open_day_but_cannot_create_it_closed(self) -> None:
        email = "operator-day@palace.local"
        password = "operator-password"
        created_user = self.client.post(
            "/users",
            headers=self.headers,
            json={"name": "Operatore giornata", "email": email, "password": password, "role": "operator"},
        )
        self.assertEqual(created_user.status_code, 201, created_user.text)
        login = self.client.post("/auth/login", json={"email": email, "password": password})
        operator_headers = {"Authorization": f"Bearer {login.json()['access_token']}"}

        opened = self.client.post(
            "/operational-days",
            headers=operator_headers,
            json={"day": "2026-12-30", "status": "open"},
        )
        self.assertEqual(opened.status_code, 201, opened.text)

        closed = self.client.post(
            "/operational-days",
            headers=operator_headers,
            json={"day": "2026-12-31", "status": "closed"},
        )
        self.assertEqual(closed.status_code, 403, closed.text)

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_admin_setting_supplies_literal_excel_cell_with_provenance(self) -> None:
        setting_key = "cash.acconto_bet1"
        try:
            checksum = self.client.get("/admin/cash-settings/preview", headers=self.headers).json()["source"]["sha256"]
            configured = self.client.put(
                "/admin/cash-settings",
                headers=self.headers,
                json={"values": {setting_key: "123.45"}, "confirm": True, "source_sha256": checksum},
            )
            self.assertEqual(configured.status_code, 200, configured.text)
            settings = self.client.get("/settings/all", headers=self.headers)
            self.assertEqual(settings.json()[setting_key], "123.45")

            day = self.client.post(
                "/operational-days",
                headers=self.headers,
                json={"day": "2026-12-14", "status": "open"},
            ).json()
            preview = self.client.post(
                "/cash/preview",
                headers=self.headers,
                json={"operational_day_id": day["id"], "fields": {}},
            )
            self.assertEqual(preview.status_code, 200, preview.text)
            self.assertEqual(preview.json()["cells"]["P14"], "123.45")
            self.assertEqual(preview.json()["source_provenance"]["P14"], "settings.cash.acconto_bet1")
            self.assertFalse(any(item.startswith("P14:") for item in preview.json()["missing_sources"]))
            self.assertTrue(any(item.startswith("P15:") for item in preview.json()["missing_sources"]))
            audit = self.client.get("/audit-log", headers=self.headers).json()
            self.assertTrue(any(row["action"] == "settings_change" and row["record_id"] == setting_key for row in audit))
        finally:
            with self.main.db() as conn:
                conn.execute("DELETE FROM settings WHERE key = ?", (setting_key,))

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_cash_setting_preview_and_numeric_validation(self) -> None:
        preview = self.client.get("/admin/cash-settings/preview", headers=self.headers)
        self.assertEqual(preview.status_code, 200, preview.text)
        self.assertEqual(preview.json()["database_writes"], 0)
        self.assertEqual(preview.json()["observed_literals"], 8)
        self.assertEqual(preview.json()["requires_manual_decision"], [])
        self.assertTrue(preview.json()["ready_to_apply"])
        self.assertEqual(preview.json()["automatic_values"], 7)

        invalid = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={
                "values": {"cash.fondo_cassa": "non numerico"},
                "confirm": True,
                "source_sha256": preview.json()["source"]["sha256"],
            },
        )
        self.assertEqual(invalid.status_code, 422, invalid.text)
        settings = self.client.get("/settings/all", headers=self.headers).json()
        self.assertNotEqual(settings.get("cash.fondo_cassa"), "non numerico")

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_cash_settings_batch_is_atomic_audited_and_checksum_guarded(self) -> None:
        keys = ["cash.fondo_cassa", "cash.acconto_bet1"]
        checksum = self.client.get("/admin/cash-settings/preview", headers=self.headers).json()["source"]["sha256"]
        with self.main.db() as conn:
            conn.execute("DELETE FROM settings WHERE key IN (?, ?)", keys)

        invalid = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={"values": {keys[0]: "100.00", keys[1]: "non numerico"}, "confirm": True, "source_sha256": checksum},
        )
        self.assertEqual(invalid.status_code, 422, invalid.text)
        after_invalid = self.client.get("/settings/all", headers=self.headers).json()
        self.assertNotIn(keys[0], after_invalid)
        self.assertNotIn(keys[1], after_invalid)

        checksum_conflict = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={"values": {keys[0]: "100.00"}, "confirm": True, "source_sha256": "0" * 64},
        )
        self.assertEqual(checksum_conflict.status_code, 409, checksum_conflict.text)
        self.assertNotIn(keys[0], self.client.get("/settings/all", headers=self.headers).json())

        preview = self.client.get("/admin/cash-settings/preview", headers=self.headers).json()
        saved = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={
                "values": {keys[0]: "100", keys[1]: "200,5"},
                "confirm": True,
                "source_sha256": preview["source"]["sha256"],
            },
        )
        self.assertEqual(saved.status_code, 200, saved.text)
        self.assertTrue(saved.json()["atomic"])
        self.assertEqual(saved.json()["updated"], 2)
        settings = self.client.get("/settings/all", headers=self.headers).json()
        self.assertEqual(settings[keys[0]], "100.00")
        self.assertEqual(settings[keys[1]], "200.50")
        audit = self.client.get("/audit-log", headers=self.headers).json()
        for key in keys:
            self.assertTrue(any(row["action"] == "settings_change" and row["record_id"] == key for row in audit))

        with self.main.db() as conn:
            conn.execute("DELETE FROM settings WHERE key IN (?, ?)", keys)

    def test_cash_settings_batch_requires_explicit_confirmation(self) -> None:
        response = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={"values": {"cash.fondo_cassa": "100.00"}, "confirm": False},
        )
        self.assertEqual(response.status_code, 422, response.text)

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_z_cash_excel_sources_apply_is_audited_idempotent_and_completes_contract(self) -> None:
        preview = self.client.get("/admin/cash-settings/preview", headers=self.headers).json()
        setting_keys = [entry["key"] for entry in preview["entries"]]
        with self.main.db() as conn:
            conn.execute(
                f"DELETE FROM settings WHERE key IN ({','.join('?' for _ in setting_keys)})",
                tuple(setting_keys),
            )

        applied = self.client.post(
            "/admin/cash-sources/apply",
            headers=self.headers,
            json={"source_sha256": preview["source"]["sha256"], "confirm": True},
        )
        self.assertEqual(applied.status_code, 200, applied.text)
        self.assertEqual(applied.json()["settings_created"], 9)
        self.assertEqual(applied.json()["baselines_created"], 7)

        day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-12-15", "status": "open"},
        ).json()
        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": day["id"], "fields": {}},
        )
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertFalse(any(item.startswith(("AJ12:", "M13:", "M14:", "M15:", "M16:", "M17:", "M19:", "M23:", "M24:", "M25:", "M26:", "P14:", "P15:", "P16:", "P17:", "P18:")) for item in cash.json()["missing_sources"]))
        self.assertEqual(cash.json()["cells"]["M19"], "40000.00")
        self.assertEqual(cash.json()["cells"]["M26"], "0.00")
        self.assertEqual(cash.json()["cells"]["M17"], "4891.46")
        self.assertTrue(cash.json()["source_provenance"]["M17"].startswith("excel_baseline.CONTA CASSA!M17@"))

        second = self.client.post(
            "/admin/cash-sources/apply",
            headers=self.headers,
            json={"source_sha256": preview["source"]["sha256"], "confirm": True},
        )
        self.assertEqual(second.status_code, 200, second.text)
        self.assertTrue(second.json()["idempotent"])
        audit = self.client.get("/audit-log", headers=self.headers).json()
        self.assertTrue(any(row["action"] == "cash_excel_baseline_import" for row in audit))
        self.assertTrue(any(row["action"] == "cash_excel_setting_import" for row in audit))

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_cash_settings_batch_is_admin_only_and_m26_stays_manual(self) -> None:
        manager_email = "manager-cash-settings@palace.local"
        manager_password = "manager-password"
        created = self.client.post(
            "/users",
            headers=self.headers,
            json={"name": "Manager cassa", "email": manager_email, "password": manager_password, "role": "manager"},
        )
        self.assertEqual(created.status_code, 201, created.text)
        login = self.client.post("/auth/login", json={"email": manager_email, "password": manager_password})
        manager_headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
        checksum = self.client.get("/admin/cash-settings/preview", headers=self.headers).json()["source"]["sha256"]

        forbidden = self.client.put(
            "/admin/cash-settings",
            headers=manager_headers,
            json={"values": {"cash.sovvenzione_sede": "10.00"}, "confirm": True, "source_sha256": checksum},
        )
        self.assertEqual(forbidden.status_code, 403, forbidden.text)
        self.assertNotIn("cash.sovvenzione_sede", self.client.get("/settings/all", headers=self.headers).json())

        manual = self.client.put(
            "/admin/cash-settings",
            headers=self.headers,
            json={"values": {"cash.sovvenzione_sede": "10.00"}, "confirm": True, "source_sha256": checksum},
        )
        self.assertEqual(manual.status_code, 200, manual.text)
        self.assertEqual(
            self.client.get("/settings/all", headers=self.headers).json()["cash.sovvenzione_sede"],
            "10.00",
        )
        with self.main.db() as conn:
            conn.execute("DELETE FROM settings WHERE key = ?", ("cash.sovvenzione_sede",))

    def test_legacy_endpoint_rejects_cash_setting_bypass(self) -> None:
        response = self.client.put(
            "/settings/cash.fondo_cassa",
            headers=self.headers,
            json={"value": "100.00"},
        )
        self.assertEqual(response.status_code, 409, response.text)
        self.assertNotIn("cash.fondo_cassa", self.client.get("/settings/all", headers=self.headers).json())

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_excel_import_preview_is_read_only(self) -> None:
        preview = self.client.get("/admin/excel-import/preview", headers=self.headers)
        self.assertEqual(preview.status_code, 200, preview.text)
        self.assertEqual(preview.json()["mode"], "DRY_RUN")
        self.assertEqual(preview.json()["database_writes"], 0)
        self.assertEqual(preview.json()["source"]["file_name"], "Contabilità Palace 2026.xlsx")
        self.assertGreater(preview.json()["totals"]["activity_rows"], 0)

    def test_rejects_closed_day_and_non_editable_coordinate(self) -> None:
        invalid = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": self.day_id, "fields": {"J19": "1.00"}},
        )
        self.assertEqual(invalid.status_code, 422)

        self.client.patch(
            f"/operational-days/{self.day_id}",
            headers=self.headers,
            json={"status": "closed"},
        )
        closed = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": self.day_id, "fields": {}},
        )
        self.assertEqual(closed.status_code, 409)

    def test_automatic_cells_require_explicit_source_contract(self) -> None:
        new_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-11", "status": "open"},
        )
        new_day_id = new_day.json()["id"]
        self.client.post(
            "/sport",
            headers=self.headers,
            json={
                "operational_day_id": new_day_id,
                "payload": {"saldo_corrente": "999.00", "netto": "999.00"},
            },
        )
        preview = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": new_day_id, "fields": {}},
        )
        self.assertEqual(preview.status_code, 200, preview.text)
        self.assertNotIn("M17", preview.json()["source_provenance"])
        self.assertTrue(any(item.startswith("M17: esattore") for item in preview.json()["missing_sources"]))
        self.assertNotIn("M19", preview.json()["cells"])
        self.assertIn("M19: impostazione cash.fondo_cassa non configurata", preview.json()["missing_sources"])
        self.assertFalse(any(item.startswith(("P13:", "P25:", "T16:")) for item in preview.json()["missing_sources"]))

        spoofed = self.client.post(
            "/esattore",
            headers=self.headers,
            json={
                "operational_day_id": new_day_id,
                "payload": {"cash_cells": {"M17": "123.45"}},
            },
        )
        self.assertEqual(spoofed.status_code, 422)
        self.assertIn("server-managed", spoofed.text)

    def test_expenses_and_chips_use_canonical_endpoints_and_feed_cash(self) -> None:
        expenses_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-11-20", "status": "open"},
        ).json()
        common = {"operator": "Giulia"}
        outflow = self.client.post(
            "/api/v1/expenses/entries",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "payload": {**common, "direction": "OUTFLOW", "category": "REAL_EXPENSE", "amount": "100.10", "description": "Acquisto"}},
        )
        self.assertEqual(outflow.status_code, 201, outflow.text)
        self.assertEqual(outflow.json()["payload"]["excel_cells"], {"C": "100.10", "D": "0.00"})
        self.client.post(
            "/api/v1/expenses/entries",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "payload": {**common, "direction": "INFLOW", "category": "RETURN", "amount": "20.05", "description": "Rientro"}},
        )
        self.client.post(
            "/api/v1/chips/movements",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "payload": {**common, "movement_type": "BALANCE", "amount": "4340"}},
        )
        self.client.post(
            "/api/v1/chips/movements",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "payload": {**common, "movement_type": "REIMBURSEMENT", "amount": "1275"}},
        )

        summary = self.client.get(
            "/api/v1/expenses/summary?from=2026-11-20&to=2026-11-20",
            headers=self.headers,
        )
        self.assertEqual(summary.status_code, 200, summary.text)
        self.assertEqual(summary.json()["cash_cells"], {"M22": "80.05", "M21": "3065.00"})

        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "fields": {}},
        )
        self.assertEqual(cash.json()["cells"]["M21"], "3065.00")
        self.assertEqual(cash.json()["cells"]["M22"], "80.05")

        spoofed = self.client.post(
            "/api/v1/expenses/entries",
            headers=self.headers,
            json={"operational_day_id": expenses_day["id"], "payload": {**common, "computed": {}, "direction": "OUTFLOW", "category": "REAL_EXPENSE", "amount": 1, "description": "x"}},
        )
        self.assertEqual(spoofed.status_code, 422)
        immutable = self.client.patch(
            f"/spese-fiches/{outflow.json()['id']}", headers=self.headers, json={"amount": 1}
        )
        self.assertEqual(immutable.status_code, 405)

    def test_sport_is_server_calculated_and_feeds_esattore_j(self) -> None:
        original_today = os.environ.get("PALACE_BUSINESS_TODAY")
        os.environ["PALACE_BUSINESS_TODAY"] = "2026-12-01"
        try:
            previous_day = self.client.post(
                "/operational-days",
                headers=self.headers,
                json={"day": "2026-11-30", "status": "open"},
            ).json()
            previous = self.client.post(
                "/sport",
                headers=self.headers,
                json={
                    "operational_day_id": previous_day["id"],
                    "payload": {"operator_previous": "0", "operator_current": "40"},
                },
            )
            self.assertEqual(previous.status_code, 201, previous.text)

            sport_day = self.client.post(
                "/operational-days",
                headers=self.headers,
                json={"day": "2026-12-01", "status": "open"},
            ).json()
            saved = self.client.post(
                "/sport",
                headers=self.headers,
                json={
                    "operational_day_id": sport_day["id"],
                    "amount": 999999,
                    "payload": {
                        "operator_previous": "100",
                        "operator_current": "25",
                        "sport_net": "100",
                        "sport_paid": "25",
                        "virtual_net": "50",
                        "virtual_paid": "10",
                        "ippica_net": "20",
                        "ippica_paid": "5",
                    },
                },
            )
            self.assertEqual(saved.status_code, 201, saved.text)
            payload = saved.json()["payload"]
            self.assertEqual(saved.json()["amount"], 85.0)
            self.assertEqual(payload["status"], "COMPLETE")
            self.assertEqual(payload["excel_cells"]["F"], "85.00")
            self.assertEqual(payload["excel_cells"]["AA"], "130.00")
            self.assertEqual(payload["esattore_cells"], {"SPORT": "85.00"})
            self.assertEqual(payload["esattore_cells_origin"], "server")

            esattore = self.client.post(
                "/esattore/preview",
                headers=self.headers,
                json={"operational_day_id": sport_day["id"], "payload": {}},
            )
            self.assertEqual(esattore.status_code, 200, esattore.text)
            self.assertEqual(esattore.json()["excel_cells"]["J"], "85.00")
            self.assertEqual(esattore.json()["source_provenance"]["J"], "sport.esattore_cells.SPORT")

            spoofed = self.client.post(
                "/sport",
                headers=self.headers,
                json={"operational_day_id": sport_day["id"], "payload": {"computed": {"calculated_balance": "1"}}},
            )
            self.assertEqual(spoofed.status_code, 422)
            self.assertIn("gestiti dal server", spoofed.text)

            forbidden_day = self.client.post(
                "/operational-days",
                headers=self.headers,
                json={"day": "2026-11-29", "status": "open"},
            ).json()
            forbidden = self.client.post(
                "/sport/preview",
                headers=self.headers,
                json={"operational_day_id": forbidden_day["id"], "payload": {}},
            )
            self.assertEqual(forbidden.status_code, 422)
            self.assertIn("ieri, oggi o domani", forbidden.text)

            immutable = self.client.patch(
                f"/sport/{saved.json()['id']}",
                headers=self.headers,
                json={"amount": 1},
            )
            self.assertEqual(immutable.status_code, 405)
        finally:
            if original_today is None:
                os.environ.pop("PALACE_BUSINESS_TODAY", None)
            else:
                os.environ["PALACE_BUSINESS_TODAY"] = original_today

    def test_fastbet_is_server_calculated_and_feeds_cash_m16(self) -> None:
        fastbet_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2027-01-05", "status": "open"},
        ).json()
        saved = self.client.post(
            "/fastbet",
            headers=self.headers,
            json={
                "operational_day_id": fastbet_day["id"],
                "amount": 999999,
                "payload": {
                    "ricarica": "1200",
                    "prelievo": "40",
                    "versamento": "1000",
                    "ticket_vlt_stampati": "50",
                },
            },
        )
        self.assertEqual(saved.status_code, 201, saved.text)
        payload = saved.json()["payload"]
        self.assertEqual(saved.json()["amount"], 160.0)
        self.assertEqual(payload["excel_cells"]["E"], "1160.00")
        self.assertEqual(payload["excel_totals"]["H384"], "160.00")
        self.assertEqual(payload["cash_cells"], {"M16": "160.00"})
        self.assertEqual(payload["cash_cells_origin"], "server")

        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": fastbet_day["id"], "fields": {}},
        )
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["cells"]["M16"], "160.00")
        self.assertEqual(cash.json()["source_provenance"]["M16"], "fastbet.cash_cells.M16")

        spoofed = self.client.post(
            "/fastbet",
            headers=self.headers,
            json={"operational_day_id": fastbet_day["id"], "payload": {"computed": {"drawer_balance": "1"}}},
        )
        self.assertEqual(spoofed.status_code, 422)
        self.assertIn("gestiti dal server", spoofed.text)

        immutable = self.client.patch(
            f"/fastbet/{saved.json()['id']}",
            headers=self.headers,
            json={"amount": 1},
        )
        self.assertEqual(immutable.status_code, 405)

    def test_refill_is_versioned_immutable_and_feeds_cash_m23(self) -> None:
        machine = self.client.post(
            "/awp/machines",
            headers=self.headers,
            json={"machine_code": "AWP-REFILL-TEST", "location": "Sala principale"},
        )
        self.assertEqual(machine.status_code, 201, machine.text)
        received_machine = self.client.post(
            "/awp/machines",
            headers=self.headers,
            json={"machine_code": "ESATTORE-REFILL-TEST", "location": "Cassa"},
        )
        self.assertEqual(received_machine.status_code, 201, received_machine.text)
        refill_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2030-01-01", "status": "open"},
        ).json()
        saved = self.client.post(
            "/awp/refills",
            headers=self.headers,
            json={
                "operational_day_id": refill_day["id"],
                "amount": 999999,
                "payload": {
                    "operations": [
                        {"type": "ISSUED", "machine_code": "AWP-REFILL-TEST", "operator": "Marco", "amount": "200"},
                        {"type": "RECEIVED", "machine_code": "ESATTORE-REFILL-TEST", "operator": "Giulia", "amount": "150"},
                    ]
                },
            },
        )
        self.assertEqual(saved.status_code, 201, saved.text)
        payload = saved.json()["payload"]
        self.assertEqual(saved.json()["amount"], 50.0)
        self.assertEqual(payload["excel_cells"], {"D": "200.00", "E": "150.00", "F": "50.00"})
        self.assertEqual(payload["cash_cells"], {"M23": "50.00"})
        self.assertEqual(payload["cash_cells_origin"], "server")

        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": refill_day["id"], "fields": {}},
        )
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["cells"]["M23"], "50.00")
        self.assertEqual(cash.json()["source_provenance"]["M23"], "refill.cash_cells.M23")

        reconciliation = self.client.get(
            "/awp/reconciliation?from=2030-01-01&to=2030-12-31", headers=self.headers
        )
        self.assertEqual(reconciliation.status_code, 200, reconciliation.text)
        self.assertEqual(reconciliation.json()["issued"], "200.00")
        self.assertEqual(reconciliation.json()["received"], "150.00")
        self.assertEqual(reconciliation.json()["balance"], "50.00")
        self.assertEqual(reconciliation.json()["status"], "COMPLETE")

        spoofed = self.client.post(
            "/refill",
            headers=self.headers,
            json={"operational_day_id": refill_day["id"], "payload": {"computed": {"daily_balance": "1"}}},
        )
        self.assertEqual(spoofed.status_code, 422)
        self.assertIn("gestiti dal server", spoofed.text)

        immutable = self.client.patch(
            f"/refill/{saved.json()['id']}", headers=self.headers, json={"amount": 1}
        )
        self.assertEqual(immutable.status_code, 405)

        audit = self.client.get("/audit-log", headers=self.headers).json()
        self.assertTrue(any(row["action"] == "refill_snapshot_create" for row in audit))

        next_book_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2031-01-01", "status": "open"},
        ).json()
        next_book_preview = self.client.post(
            "/refill/preview",
            headers=self.headers,
            json={
                "operational_day_id": next_book_day["id"],
                "payload": {
                    "operations": [
                        {"type": "ISSUED", "machine_code": "AWP-REFILL-TEST", "operator": "Marco", "amount": "10"}
                    ]
                },
            },
        )
        self.assertEqual(next_book_preview.status_code, 200, next_book_preview.text)
        self.assertEqual(next_book_preview.json()["cash_cells"], {"M23": "10.00"})

    def test_refill_legacy_history_is_fail_closed(self) -> None:
        machine = self.client.post(
            "/awp/machines",
            headers=self.headers,
            json={"machine_code": "AWP-LEGACY-TEST", "location": "Sala test"},
        )
        self.assertEqual(machine.status_code, 201, machine.text)
        legacy_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2040-01-01", "status": "open"},
        ).json()
        with self.main.db() as conn:
            now = self.main.iso_now()
            user_id = conn.execute("SELECT id FROM users WHERE email = ?", ("test-admin@palace.local",)).fetchone()["id"]
            conn.execute(
                """
                INSERT INTO refill_records
                    (operational_day_id, amount, payload, created_by, updated_by, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (legacy_day["id"], 999, json.dumps({"legacy": True}), user_id, user_id, now, now),
            )
        next_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2040-01-02", "status": "open"},
        ).json()
        saved = self.client.post(
            "/awp/refills",
            headers=self.headers,
            json={
                "operational_day_id": next_day["id"],
                "payload": {
                    "operations": [
                        {"type": "ISSUED", "machine_code": "AWP-LEGACY-TEST", "operator": "QA", "amount": "25"}
                    ]
                },
            },
        )
        self.assertEqual(saved.status_code, 201, saved.text)
        payload = saved.json()["payload"]
        self.assertEqual(payload["status"], "INCOMPLETE")
        self.assertEqual(payload["excel_cells"]["F"], "25.00")
        self.assertEqual(payload["excel_totals"], {})
        self.assertEqual(payload["cash_cells"], {})

        reconciliation = self.client.get(
            "/awp/reconciliation?from=2040-01-01&to=2040-12-31", headers=self.headers
        )
        self.assertEqual(reconciliation.status_code, 200, reconciliation.text)
        self.assertEqual(reconciliation.json()["status"], "INCOMPLETE")
        self.assertIsNone(reconciliation.json()["issued"])
        self.assertIsNone(reconciliation.json()["received"])
        self.assertIsNone(reconciliation.json()["balance"])

    def test_unapproved_read_only_cell_is_not_accepted_from_arbitrary_module(self) -> None:
        new_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-12", "status": "open"},
        )
        new_day_id = new_day.json()["id"]
        spoofed = self.client.post(
            "/vlt",
            headers=self.headers,
            json={
                "operational_day_id": new_day_id,
                "payload": {"cash_cells": {"P14": "5000.00"}},
            },
        )
        self.assertEqual(spoofed.status_code, 422)
        preview = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": new_day_id, "fields": {}},
        )
        self.assertNotIn("P14", preview.json()["cells"])
        self.assertTrue(any(item.startswith("P14:") for item in preview.json()["missing_sources"]))

    def test_vlt_is_server_calculated_and_feeds_cash_aj12(self) -> None:
        first_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-13", "status": "open"},
        ).json()
        first = self.client.post(
            "/vlt",
            headers=self.headers,
            json={
                "operational_day_id": first_day["id"],
                "amount": 999999,
                "payload": {
                    "providers": {
                        "novomatic": {
                            "after": {"bill_in": "100", "total_payout": "0", "bet": "0"}
                        }
                    }
                },
            },
        )
        self.assertEqual(first.status_code, 201, first.text)
        self.assertEqual(first.json()["amount"], 0.0)
        self.assertEqual(first.json()["payload"]["status"], "INCOMPLETE")
        self.assertEqual(first.json()["payload"]["cash_cells"]["AJ12"], "100.00")

        second_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-14", "status": "open"},
        ).json()
        second = self.client.post(
            "/vlt",
            headers=self.headers,
            json={
                "operational_day_id": second_day["id"],
                "payload": {
                    "providers": {
                        "novomatic": {
                            "before": {"bill_in": "200", "total_payout": "50", "bet": "0"},
                            "after": {"bill_in": "20", "total_payout": "5", "bet": "0"},
                        }
                    }
                },
            },
        )
        self.assertEqual(second.status_code, 201, second.text)
        saved = second.json()["payload"]
        self.assertEqual(saved["computed"]["netwin"], "65.00")
        self.assertEqual(saved["previous_day_after"]["operational_day"], "2026-10-13")
        self.assertEqual(saved["cash_cells"]["AJ12"], "15.00")
        self.assertEqual(saved["cash_cells_origin"], "server")
        audit = self.client.get("/audit-log", headers=self.headers).json()
        vlt_event = next(row for row in audit if row["action"] == "vlt_snapshot_create")
        self.assertEqual(vlt_event["new_value"]["payload"]["computed"]["netwin"], "65.00")

        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": second_day["id"], "fields": {}},
        )
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["cells"]["AJ12"], "15.00")
        self.assertEqual(cash.json()["source_provenance"]["AJ12"], "vlt.cash_cells.AJ12")

        spoofed = self.client.post(
            "/vlt",
            headers=self.headers,
            json={
                "operational_day_id": second_day["id"],
                "payload": {"providers": {}, "computed": {"bill_ticket_after": "999"}},
            },
        )
        self.assertEqual(spoofed.status_code, 422)
        self.assertIn("gestiti dal server", spoofed.text)

        immutable = self.client.patch(
            f"/vlt/{second.json()['id']}",
            headers=self.headers,
            json={"amount": 1},
        )
        self.assertEqual(immutable.status_code, 405)

    def test_bar_pos_is_server_calculated_and_feeds_cash(self) -> None:
        first_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-15", "status": "open"},
        ).json()
        first = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": first_day["id"],
                "amount": 999999,
                "payload": {
                    "bar_venduto": "1000",
                    "bar_versamento": "400",
                    "bar_pos": "100",
                    "pos2_prima_00": "100",
                    "pos3_prima_00": "20",
                    "pos4_prima_00": "30",
                    "pos4_dopo_00": "40",
                    "sigarette_venduto": "800",
                    "sigarette_versamento": "700",
                    "distributore_scontrini_resto": "50",
                    "distributore_prelievo": "300",
                },
            },
        )
        self.assertEqual(first.status_code, 201, first.text)
        saved = first.json()["payload"]
        self.assertEqual(first.json()["amount"], 1100.0)
        self.assertEqual(saved["computed"]["total_per_shift"], "190.00")
        self.assertIsNone(saved["computed"]["total_for_esattore"])
        self.assertEqual(saved["cash_cells"], {"M14": "350.00", "M15": "500.00"})
        self.assertEqual(saved["cash_cells_origin"], "server")

        correction = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": first_day["id"],
                "payload": {
                    "bar_venduto": "1100",
                    "bar_versamento": "400",
                    "bar_pos": "100",
                    "pos2_prima_00": "100",
                    "pos3_prima_00": "20",
                    "pos4_prima_00": "30",
                    "pos4_dopo_00": "50",
                    "sigarette_venduto": "800",
                    "sigarette_versamento": "700",
                    "distributore_scontrini_resto": "50",
                    "distributore_prelievo": "300",
                },
            },
        )
        self.assertEqual(correction.status_code, 201, correction.text)
        self.assertEqual(correction.json()["payload"]["cash_cells"]["M15"], "600.00")

        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": first_day["id"], "fields": {}},
        )
        self.assertEqual(cash.status_code, 200, cash.text)
        self.assertEqual(cash.json()["cells"]["M14"], "350.00")
        self.assertEqual(cash.json()["cells"]["M15"], "600.00")

        second_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-16", "status": "open"},
        ).json()
        second = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": second_day["id"],
                "payload": {
                    "pos2_prima_00": "10",
                    "pos3_prima_00": "20",
                    "pos4_prima_00": "30",
                    "pos4_dopo_00": "99",
                },
            },
        )
        self.assertEqual(second.status_code, 201, second.text)
        second_payload = second.json()["payload"]
        self.assertEqual(second_payload["computed"]["total_per_shift"], "159.00")
        self.assertEqual(second_payload["computed"]["total_for_esattore"], "110.00")
        self.assertEqual(second_payload["previous_day_after"]["operational_day"], "2026-10-15")
        self.assertEqual(second_payload["excel_totals"]["M384"], "359.00")
        self.assertEqual(second_payload["excel_totals"]["N384"], "110.00")
        self.assertEqual(second_payload["esattore_cells"]["POS_TOTAL"], "110.00")

        historical_rewrite = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={"operational_day_id": first_day["id"], "payload": {}},
        )
        self.assertEqual(historical_rewrite.status_code, 409)

        spoofed = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": second_day["id"],
                "payload": {"computed": {"total_per_shift": "999"}},
            },
        )
        self.assertEqual(spoofed.status_code, 422)
        audit = self.client.get("/audit-log", headers=self.headers).json()
        rejected = next(
            row for row in audit
            if row["action"] == "validation_failed" and row["entity_table"] == "bar_pos_sigarette_records"
        )
        self.assertIn("gestiti dal server", rejected["new_value"]["error"])

        gap_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-17", "status": "open"},
        ).json()
        self.assertTrue(gap_day["id"])
        after_gap = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-18", "status": "open"},
        ).json()
        missing_previous = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": after_gap["id"],
                "payload": {"pos2_prima_00": "10", "pos4_dopo_00": "20"},
            },
        )
        self.assertEqual(missing_previous.status_code, 201, missing_previous.text)
        missing_payload = missing_previous.json()["payload"]
        self.assertIsNone(missing_payload["computed"]["total_for_esattore"])
        self.assertEqual(missing_payload["previous_day_after"]["operational_day"], "2026-10-17")

        immutable = self.client.patch(
            f"/bar-pos/{second.json()['id']}",
            headers=self.headers,
            json={"amount": 1},
        )
        self.assertEqual(immutable.status_code, 405)

    def test_esattore_is_server_calculated_and_feeds_cash_m13(self) -> None:
        baseline_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-21", "status": "open"},
        ).json()
        baseline_payload = {
            "esattore_formula_version": self.main.ESATTORE_FORMULA_VERSION,
            "raw_inputs": {},
            "excel_totals": {"K384": "100.00", "O384": "90.00", "M384": "0.00", "P384": "0.00"},
            "last_settlements": {"K": "-5.00", "M": "0.00"},
            "stream_status": {"vlt": "COMPLETE", "sport": "INCOMPLETE"},
            "cash_cells": {"M13": "10.00"},
            "cash_cells_origin": "server",
            "cash_formula_version": self.main.FORMULA_VERSION,
            "status": "INCOMPLETE",
        }
        with self.main.db() as conn:
            now = self.main.iso_now()
            conn.execute(
                """
                INSERT INTO esattore_records (
                    operational_day_id, amount, payload, created_by, updated_by, created_at, updated_at
                ) VALUES (?, ?, ?, 1, 1, ?, ?)
                """,
                (baseline_day["id"], 0, json.dumps(baseline_payload), now, now),
            )

        previous_bar = self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={"operational_day_id": baseline_day["id"], "payload": {"pos4_dopo_00": "5"}},
        )
        self.assertEqual(previous_bar.status_code, 201, previous_bar.text)

        for day_text in ("2026-10-22", "2026-10-23", "2026-10-24"):
            operational_day = self.client.post(
                "/operational-days",
                headers=self.headers,
                json={"day": day_text, "status": "open"},
            ).json()
            vlt = self.client.post(
                "/vlt",
                headers=self.headers,
                json={
                    "operational_day_id": operational_day["id"],
                    "payload": {"providers": {"novomatic": {"before": {"bill_in": "100"}}}},
                },
            )
            self.assertEqual(vlt.status_code, 201, vlt.text)
            bar = self.client.post(
                "/bar-pos",
                headers=self.headers,
                json={
                    "operational_day_id": operational_day["id"],
                    "payload": {"pos2_prima_00": "10", "pos4_dopo_00": "5"},
                },
            )
            self.assertEqual(bar.status_code, 201, bar.text)

        current_day = self.client.post(
            "/operational-days",
            headers=self.headers,
            json={"day": "2026-10-26", "status": "open"},
        ).json()
        self.client.post(
            "/vlt",
            headers=self.headers,
            json={
                "operational_day_id": current_day["id"],
                "payload": {"providers": {"novomatic": {"before": {"bill_in": "100"}}}},
            },
        )
        self.client.post(
            "/bar-pos",
            headers=self.headers,
            json={
                "operational_day_id": current_day["id"],
                "payload": {"pos2_prima_00": "10", "pos4_dopo_00": "5"},
            },
        )

        preview = self.client.post(
            "/esattore/preview",
            headers=self.headers,
            json={"operational_day_id": current_day["id"], "payload": {"versato_vlt": "20"}},
        )
        self.assertEqual(preview.status_code, 200, preview.text)
        self.assertEqual(preview.json()["excel_cells"]["K"], "255.00")
        self.assertEqual(preview.json()["excel_cells"]["L"], "250.00")
        self.assertEqual(preview.json()["cash_cells"]["M13"], "245.00")
        self.assertNotIn("M17", preview.json()["cash_cells"])

        saved = self.client.post(
            "/esattore",
            headers=self.headers,
            json={"operational_day_id": current_day["id"], "payload": {"versato_vlt": "20"}},
        )
        self.assertEqual(saved.status_code, 201, saved.text)
        self.assertEqual(saved.json()["payload"]["cash_cells"]["M13"], "245.00")
        cash = self.client.post(
            "/cash/preview",
            headers=self.headers,
            json={"operational_day_id": current_day["id"], "fields": {}},
        )
        self.assertEqual(cash.json()["cells"]["M13"], "245.00")

        spoofed = self.client.post(
            "/esattore",
            headers=self.headers,
            json={"operational_day_id": current_day["id"], "payload": {"vlt": "999"}},
        )
        self.assertEqual(spoofed.status_code, 422)
        immutable = self.client.patch(
            f"/esattore/{saved.json()['id']}",
            headers=self.headers,
            json={"amount": 1},
        )
        self.assertEqual(immutable.status_code, 405)

    @unittest.skipUnless(PRIVATE_WORKBOOK_AVAILABLE, "Workbook Palace privato non disponibile")
    def test_zz_spese_excel_import_is_admin_only_checked_and_idempotent(self) -> None:
        preview = self.client.get("/admin/excel-import/spese-fiches/preview", headers=self.headers)
        self.assertEqual(preview.status_code, 200, preview.text)
        body = preview.json()
        self.assertTrue(body["can_apply"])
        self.assertEqual(body["totals"]["records"], 26)
        self.assertEqual(body["ledger"]["new_records"], 26)
        self.assertTrue(all(item["status"] == "MATCH" for item in body["reconciliation"]))

        stale = self.client.post(
            "/admin/excel-import/spese-fiches/apply",
            headers=self.headers,
            json={"source_sha256": "0" * 64, "confirm": True},
        )
        self.assertEqual(stale.status_code, 409)

        first = self.client.post(
            "/admin/excel-import/spese-fiches/apply",
            headers=self.headers,
            json={"source_sha256": body["source"]["sha256"], "confirm": True},
        )
        self.assertEqual(first.status_code, 200, first.text)
        self.assertEqual(first.json()["imported"], 26)
        self.assertEqual(first.json()["skipped"], 0)

        second = self.client.post(
            "/admin/excel-import/spese-fiches/apply",
            headers=self.headers,
            json={"source_sha256": body["source"]["sha256"], "confirm": True},
        )
        self.assertEqual(second.status_code, 200, second.text)
        self.assertEqual(second.json()["imported"], 0)
        self.assertEqual(second.json()["skipped"], 26)

        after = self.client.get("/admin/excel-import/spese-fiches/preview", headers=self.headers).json()
        self.assertEqual(after["ledger"], {"new_records": 0, "already_imported": 26, "conflicts": 0})
        audit = self.client.get("/audit-log", headers=self.headers).json()
        self.assertTrue(any(row["action"] == "excel_import_batch_apply" for row in audit))


if __name__ == "__main__":
    unittest.main()
