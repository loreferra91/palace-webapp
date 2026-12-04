from __future__ import annotations

import unittest

from backend.refill_engine import REFILL_FORMULA_VERSION, calculate_refill, manifest


class RefillEngineTest(unittest.TestCase):
    def test_daily_and_cumulative_excel_formulas_without_ten_item_limit(self) -> None:
        operations = [
            {"type": "ISSUED", "machine_code": f"AWP-{index}", "operator": "Marco", "amount": "10.00"}
            for index in range(1, 12)
        ]
        operations.append(
            {"type": "RECEIVED", "machine_code": "ESATTORE", "operator": "Giulia", "amount": "75.25"}
        )
        result = calculate_refill(
            {"operations": operations},
            prior_cumulative={"issued": "100.00", "received": "80.00"},
        )

        self.assertEqual(result["refill_formula_version"], REFILL_FORMULA_VERSION)
        self.assertEqual(result["computed"]["operation_count"], 12)
        self.assertEqual(result["excel_cells"], {"D": "110.00", "E": "75.25", "F": "34.75"})
        self.assertEqual(result["excel_totals"]["F384"], "54.75")
        self.assertEqual(result["cash_cells"], {"M23": "54.75"})

    def test_workbook_row_384_reconciles_to_zero(self) -> None:
        result = calculate_refill(
            {
                "operations": [
                    {"type": "RECEIVED", "machine_code": "ESATTORE", "operator": "Marco", "amount": "30721"}
                ]
            },
            prior_cumulative={"issued": "30721", "received": "0"},
        )
        self.assertEqual(result["excel_totals"]["D384"], "30721.00")
        self.assertEqual(result["excel_totals"]["E384"], "30721.00")
        self.assertEqual(result["excel_totals"]["F384"], "0.00")

    def test_untrusted_history_does_not_publish_m23(self) -> None:
        result = calculate_refill(
            {"operations": [{"type": "ISSUED", "machine_code": "AWP-1", "operator": "Marco", "amount": "10"}]},
            cumulative_is_trusted=False,
        )
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertEqual(result["cash_cells"], {})
        self.assertEqual(result["excel_totals"], {})
        self.assertEqual(result["cumulative"], {})
        self.assertIsNone(result["computed"]["cumulative_balance"])
        self.assertEqual(result["excel_cells"], {"D": "10.00", "E": "0.00", "F": "10.00"})

    def test_invalid_operations_are_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "inserire almeno un movimento"):
            calculate_refill({"operations": []})
        with self.assertRaisesRegex(ValueError, "usare ISSUED o RECEIVED"):
            calculate_refill(
                {"operations": [{"type": "OTHER", "machine_code": "AWP-1", "operator": "Marco", "amount": "10"}]}
            )
        with self.assertRaisesRegex(ValueError, "maggiore di zero"):
            calculate_refill(
                {"operations": [{"type": "ISSUED", "machine_code": "AWP-1", "operator": "Marco", "amount": "0"}]}
            )

    def test_manifest_documents_original_formulas(self) -> None:
        formulas = manifest()["formulas"]
        self.assertEqual(formulas["F"], "=D-E")
        self.assertEqual(formulas["F384"], "=SUM(F6:F383)")
        self.assertEqual(formulas["CONTA CASSA.M23"], "=REFILL!F384")


if __name__ == "__main__":
    unittest.main()
