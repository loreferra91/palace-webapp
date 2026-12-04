from __future__ import annotations

import unittest

from backend.vlt_engine import VLT_FORMULA_VERSION, calculate_vlt


def provider_fixture() -> dict:
    return {
        "providers": {
            "novomatic": {
                "before": {"bill_in": "6195", "total_payout": "2735.45", "bet": "16428"},
                "after": {"bill_in": "130", "total_payout": "0", "bet": "1018.7"},
            },
            "spielo": {
                "before": {"incasso_den": "2530", "paga": "2534.34"},
                "after": {"incasso_den": "15", "paga": "30"},
            },
            "inspired": {
                "before": {"banconote_in": "2735", "biglietti_riscossi": "1526.6", "bet": "5560.35"},
                "after": {"banconote_in": "0", "biglietti_riscossi": "0", "bet": "94"},
            },
            "wmg": {
                "before": {"note_in": "515", "total_paid": "424.1", "total_bet": "1070"},
                "after": {"note_in": "0", "total_paid": "0", "total_bet": "17"},
            },
            "ares": {
                "before": {"bill_in": "690", "redeemed_tickets": "421.25", "total_bet": "1790.7"},
                "after": {"bill_in": "0", "redeemed_tickets": "0", "total_bet": "0"},
            },
        }
    }


class VltEngineTest(unittest.TestCase):
    def test_reproduces_excel_row_nine(self) -> None:
        result = calculate_vlt(
            provider_fixture(),
            {"bill_ticket_after": "0"},
            operational_day="2025-12-25",
        )

        self.assertEqual(result["vlt_formula_version"], VLT_FORMULA_VERSION)
        self.assertEqual(result["excel_cells"]["AL"], "12665.00")
        self.assertEqual(result["excel_cells"]["AM"], "7641.74")
        self.assertEqual(result["excel_cells"]["AN"], "30668.05")
        self.assertEqual(result["excel_cells"]["AO"], "145.00")
        self.assertEqual(result["excel_cells"]["AP"], "30.00")
        self.assertEqual(result["excel_cells"]["AQ"], "1164.20")
        self.assertEqual(result["excel_cells"]["AR"], "5023.26")
        self.assertEqual(result["excel_cells"]["AS"], "115.00")
        self.assertEqual(result["excel_cells"]["AU"], "5138.26")
        self.assertEqual(result["excel_cells"]["BI"], "145.00")
        self.assertEqual(result["status"], "COMPLETE")

    def test_bi_uses_as_after_historical_bootstrap(self) -> None:
        result = calculate_vlt(
            provider_fixture(),
            {"bill_ticket_after": "0"},
            operational_day="2026-01-03",
        )
        self.assertEqual(result["excel_cells"]["BI"], "115.00")

    def test_missing_previous_day_does_not_become_zero(self) -> None:
        result = calculate_vlt(provider_fixture())

        self.assertIsNone(result["computed"]["netwin"])
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertEqual(result["missing_sources"], ["VLT!AS giorno operativo precedente"])
        self.assertEqual(result["computed"]["total_for_esattore"], "5023.26")

    def test_rejects_negative_meter_input(self) -> None:
        payload = provider_fixture()
        payload["providers"]["novomatic"]["before"]["bill_in"] = "-1"
        with self.assertRaisesRegex(ValueError, "non può essere negativo"):
            calculate_vlt(payload, {"bill_ticket_after": "0"})


if __name__ == "__main__":
    unittest.main()
