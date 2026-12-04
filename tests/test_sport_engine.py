from __future__ import annotations

import sys
import unittest
from pathlib import Path


BACKEND_DIR = Path(__file__).resolve().parents[1] / "backend"
sys.path.insert(0, str(BACKEND_DIR))

from sport_engine import SPORT_FORMULA_VERSION, calculate_sport, manifest


class SportEngineTest(unittest.TestCase):
    def test_operator_daily_balance_feeds_esattore_while_products_stay_informational(self) -> None:
        result = calculate_sport(
            {
                "sport_net": "1885.20",
                "sport_voided": "10.00",
                "sport_paid": "1252.84",
                "virtual_net": "765.90",
                "virtual_voided": "20.00",
                "virtual_paid": "519.77",
                "ippica_net": "0",
                "ippica_voided": "30.00",
                "ippica_paid": "0",
                "reported_balance": "878.49",
                "operator_previous": "100",
                "operator_current": "25",
            },
            previous_operator_current="20",
        )
        self.assertEqual(result["sport_formula_version"], SPORT_FORMULA_VERSION)
        self.assertEqual(result["excel_cells"]["AA"], "878.49")
        self.assertEqual(result["excel_cells"]["F"], "105.00")
        self.assertEqual(result["computed"]["voided_total"], "60.00")
        self.assertEqual(result["computed"]["operator_balance"], "105.00")
        self.assertEqual(result["computed"]["virtual_ippica_balance"], "246.13")
        self.assertEqual(result["esattore_cells"], {"SPORT": "105.00"})
        self.assertEqual(result["status"], "COMPLETE")

    def test_legacy_reported_value_does_not_change_accounting_output(self) -> None:
        result = calculate_sport(
            {
                "sport_net": "100",
                "sport_paid": "25",
                "virtual_net": "50",
                "virtual_paid": "10",
                "ippica_net": "20",
                "ippica_paid": "5",
                "reported_balance": "120",
            },
            previous_operator_current="10",
        )
        self.assertEqual(result["computed"]["calculated_balance"], "130.00")
        self.assertEqual(result["computed"]["reported_balance"], "120.00")
        self.assertEqual(result["computed"]["delta"], "10.00")
        self.assertEqual(result["esattore_cells"]["SPORT"], "-10.00")
        self.assertEqual(result["status"], "COMPLETE")

    def test_missing_previous_day_e_stays_incomplete(self) -> None:
        result = calculate_sport({"sport_net": "0", "sport_paid": "0", "operator_previous": "10", "operator_current": "5"})
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertIsNone(result["computed"]["operator_balance"])
        self.assertEqual(result["esattore_cells"], {})
        self.assertEqual(result["missing_sources"], ["F: manca E della giornata precedente"])

    def test_partial_amounts_are_rounded_to_cents_without_using_voided_values(self) -> None:
        result = calculate_sport(
            {
                "sport_net": "10.005",
                "sport_voided": "99.99",
                "sport_paid": "1.004",
                "virtual_net": "2.335",
                "virtual_paid": "0.335",
                "ippica_net": "0",
                "ippica_paid": "0",
                "reported_balance": "11.01",
            }
        )
        self.assertEqual(result["excel_cells"]["AA"], "11.01")
        self.assertEqual(result["computed"]["voided_total"], "99.99")
        self.assertEqual(result["status"], "INCOMPLETE")

    def test_non_numeric_and_boolean_values_are_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "sport_net: valore numerico non valido"):
            calculate_sport({"sport_net": "dieci", "reported_balance": "0"})
        with self.assertRaisesRegex(ValueError, "operator_current: valore booleano non ammesso"):
            calculate_sport({"sport_net": "0", "operator_current": True})

    def test_manifest_documents_original_formula(self) -> None:
        data = manifest()
        self.assertEqual(data["formulas"]["AA"], "=I+O+U-K-Q-W")
        self.assertIn("non partecipano", data["notes"]["voided"])
        self.assertIn("!F", data["formulas"]["ESATTORE.J"])


if __name__ == "__main__":
    unittest.main()
