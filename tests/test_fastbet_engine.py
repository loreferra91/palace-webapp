from __future__ import annotations

import unittest

from backend.fastbet_engine import FASTBET_FORMULA_VERSION, calculate_fastbet, manifest


class FastbetEngineTest(unittest.TestCase):
    def test_daily_and_cumulative_excel_formulas(self) -> None:
        result = calculate_fastbet(
            {
                "ricarica": "1200.25",
                "prelievo": "40.10",
                "versamento": "1000",
                "ticket_vlt_stampati": "50",
            },
            prior_cumulative={
                "ricarica": "100",
                "prelievo": "10",
                "versamento": "80",
                "ticket_vlt_stampati": "5",
            },
        )
        self.assertEqual(result["fastbet_formula_version"], FASTBET_FORMULA_VERSION)
        self.assertEqual(result["excel_cells"]["E"], "1160.15")
        self.assertEqual(result["computed"]["daily_balance"], "160.15")
        self.assertEqual(result["excel_totals"]["H384"], "170.15")
        self.assertEqual(result["excel_totals"]["J384"], "55.00")
        self.assertEqual(result["cash_cells"], {"M16": "170.15"})

    def test_reproduces_workbook_row_384(self) -> None:
        result = calculate_fastbet(
            {},
            prior_cumulative={
                "ricarica": "484745.42",
                "prelievo": "183406.46",
                "versamento": "302192.00",
                "ticket_vlt_stampati": "4930.00",
            },
        )
        self.assertEqual(result["excel_totals"]["E384"], "301338.96")
        self.assertEqual(result["excel_totals"]["F384"], "-302192.00")
        self.assertEqual(result["excel_totals"]["H384"], "-853.04")
        self.assertEqual(result["excel_totals"]["J384"], "4930.00")

    def test_untrusted_history_does_not_publish_cash_cell(self) -> None:
        result = calculate_fastbet({"ricarica": "10"}, cumulative_is_trusted=False)
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertEqual(result["cash_cells"], {})
        self.assertTrue(result["missing_sources"])

    def test_invalid_values_are_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "ricarica: valore numerico non valido"):
            calculate_fastbet({"ricarica": "x"})
        with self.assertRaisesRegex(ValueError, "versamento: valore booleano non ammesso"):
            calculate_fastbet({"versamento": True})

    def test_manifest_documents_original_formulas(self) -> None:
        formulas = manifest()["formulas"]
        self.assertEqual(formulas["H384"], "=E384+F384")
        self.assertEqual(formulas["CONTA CASSA.M16"], "='FASTBET-TICKET STAMPATI'!H384")


if __name__ == "__main__":
    unittest.main()
