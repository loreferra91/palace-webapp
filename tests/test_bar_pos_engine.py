from __future__ import annotations

import unittest

from backend.bar_pos_engine import BAR_POS_FORMULA_VERSION, calculate_bar_pos


class BarPosEngineTest(unittest.TestCase):
    def test_reproduces_daily_excel_pos_formulas(self) -> None:
        result = calculate_bar_pos(
            {
                "pos2_prima_00": "100.10",
                "pos3_prima_00": "20.20",
                "pos4_prima_00": "30.30",
                "pos4_dopo_00": "40.40",
            },
            previous_pos4_after="55.50",
        )
        self.assertEqual(result["bar_pos_formula_version"], BAR_POS_FORMULA_VERSION)
        self.assertEqual(result["excel_cells"]["M"], "191.00")
        self.assertEqual(result["excel_cells"]["N"], "206.10")
        self.assertEqual(result["status"], "COMPLETE")

    def test_reproduces_workbook_row_384_cash_balances(self) -> None:
        result = calculate_bar_pos(
            {},
            previous_pos4_after="0",
            prior_cumulative={
                "bar_venduto": "78450.73",
                "bar_versamento": "46000.00",
                "bar_pos": "30610.54",
                "sigarette_venduto": "149009.50",
                "sigarette_versamento": "150595.00",
                "distributore_scontrini_resto": "319.30",
                "distributore_prelievo": "3527.05",
                "pos_total_per_shift": "1066767.63",
                "pos_total_for_esattore": "1069703.63",
            },
        )
        self.assertEqual(result["cash_cells"]["M14"], "1622.25")
        self.assertEqual(result["cash_cells"]["M15"], "1840.19")
        self.assertEqual(result["excel_totals"]["DISTRIBUTORE_J3"], "3207.75")
        self.assertEqual(result["excel_totals"]["M384"], "1066767.63")
        self.assertEqual(result["excel_totals"]["N384"], "1069703.63")

    def test_missing_previous_day_is_explicit(self) -> None:
        result = calculate_bar_pos({}, previous_pos4_after=None)
        self.assertIsNone(result["computed"]["total_for_esattore"])
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertIn("giorno operativo precedente", result["missing_sources"][0])

    def test_uses_decimal_rounding(self) -> None:
        result = calculate_bar_pos(
            {"bar_venduto": "0.105", "bar_versamento": "0.005"},
            previous_pos4_after="0",
        )
        self.assertEqual(result["raw_inputs"]["bar_venduto"], "0.11")
        self.assertEqual(result["raw_inputs"]["bar_versamento"], "0.01")
        self.assertEqual(result["computed"]["bar_balance"], "0.10")


if __name__ == "__main__":
    unittest.main()
