from __future__ import annotations

import unittest

from backend.cash_engine import (
    AUTOMATIC_SOURCE_CONTRACT,
    EDITABLE_CELLS,
    SETTING_SOURCE_CONTRACT,
    calculate_cash,
    manifest,
)


class CashEngineTest(unittest.TestCase):
    def test_excel_fixture_reconciles_to_zero(self) -> None:
        fields = {coordinate: "0" for coordinate in EDITABLE_CELLS}
        fields.update({
            "D13": "600", "D18": "87", "D19": "145", "D20": "264", "D21": "57",
            "D22": "101", "D23": "460", "D24": "72", "D25": "34",
            "I12": "1", "I13": "282", "I14": "415", "I15": "151", "I16": "192",
            "M10": "10000", "M11": "2790", "P10": "-3.25", "P12": "1080", "P24": "160.38",
        })
        system = {
            "M13": "-100", "M14": "1622.25", "M15": "1840.19", "M16": "-853.04",
            "M17": "4891.46", "M19": "40000", "M21": "0", "M22": "16.45", "M23": "0",
            "M24": "0", "M25": "0", "M26": "0", "AJ12": "-90",
            "P14": "2000", "P15": "240", "P16": "2000", "P17": "3000", "P18": "500",
        }

        result = calculate_cash(fields, system)

        self.assertEqual(result["computed"]["total_coins"], "557.28")
        self.assertEqual(result["computed"]["total_banknotes"], "24970.00")
        self.assertEqual(result["computed"]["cash_total"], "47294.41")
        self.assertEqual(result["computed"]["amount_to_deposit"], "7294.41")
        self.assertEqual(result["computed"]["expected_total"], "47294.41")
        self.assertEqual(result["computed"]["difference"], "0.00")
        self.assertEqual(result["status"], "BALANCED")

    def test_rejects_non_whitelisted_cell(self) -> None:
        with self.assertRaisesRegex(ValueError, "Celle non modificabili: M19"):
            calculate_cash({"M19": "1"})

    def test_rejects_formula_cell_even_if_yellow(self) -> None:
        self.assertEqual(manifest()["yellow_cell_count"], 35)
        self.assertEqual(manifest()["editable_cell_count"], 34)
        with self.assertRaisesRegex(ValueError, "Celle non modificabili: U17"):
            calculate_cash({"U17": "1"})

    def test_marks_missing_automatic_sources_incomplete(self) -> None:
        result = calculate_cash({}, {}, missing_sources=["M13: esattore"])
        self.assertEqual(result["status"], "INCOMPLETE")
        self.assertEqual(result["missing_sources"], ["M13: esattore"])

    def test_manifest_exposes_verified_excel_source_contract(self) -> None:
        source_contract = manifest()["automatic_source_contract"]
        self.assertEqual(source_contract, AUTOMATIC_SOURCE_CONTRACT)
        self.assertEqual(source_contract["M17"]["module"], "esattore")
        self.assertEqual(source_contract["M17"]["excel_formula"], "=ESATTORE!V384")
        self.assertIn("DISTRIBUTORE SIGA", source_contract["M14"]["excel_formula"])
        self.assertEqual(manifest()["setting_source_contract"]["M19"]["default_policy"], "forbidden")
        self.assertEqual(manifest()["setting_source_contract"], SETTING_SOURCE_CONTRACT)
        self.assertEqual(SETTING_SOURCE_CONTRACT["P14"]["setting"], "cash.acconto_bet1")
        self.assertEqual(SETTING_SOURCE_CONTRACT["M26"]["setting"], "cash.sovvenzione_sede")
        self.assertNotIn("P13", manifest()["unresolved_read_only_cells"])
        self.assertNotIn("P25", manifest()["unresolved_read_only_cells"])
        self.assertNotIn("T16", manifest()["unresolved_read_only_cells"])
        self.assertNotIn("P13", manifest()["formulas"]["J22"])
        self.assertNotIn("P25", manifest()["formulas"]["J22"])
        self.assertNotIn("T16", manifest()["formulas"]["J19"])

    def test_retired_internal_support_cells_do_not_affect_totals(self) -> None:
        baseline = calculate_cash({}, {})
        with_retired_values = calculate_cash({}, {"P13": "999", "P25": "888", "T16": "777"})
        self.assertEqual(with_retired_values["computed"], baseline["computed"])


if __name__ == "__main__":
    unittest.main()
