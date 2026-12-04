from __future__ import annotations

import sys
import unittest
from pathlib import Path


BACKEND_DIR = Path(__file__).resolve().parents[1] / "backend"
sys.path.insert(0, str(BACKEND_DIR))

from esattore_engine import ESATTORE_FORMULA_VERSION, calculate_esattore, settlement_windows


class EsattoreEngineTest(unittest.TestCase):
    def test_monday_vlt_period_carry_and_cash_residual(self) -> None:
        result = calculate_esattore(
            {"versato_vlt": "15", "varie": "-5"},
            operational_day="2026-01-05",
            current_sources={"vlt": "500", "pos": "150", "sport": None},
            vlt_period_rows=[
                {"day": "2026-01-01", "balance": "100", "bonifico": "10"},
                {"day": "2026-01-02", "balance": "-20", "bonifico": "0"},
                {"day": "2026-01-03", "balance": "30", "bonifico": "5"},
            ],
            prior_totals={"K384": "1000", "O384": "900", "M384": "2000", "P384": "1900"},
            previous_settlements={"K": "-20", "M": "40"},
            prior_stream_trust={"vlt": True, "sport": True},
        )
        self.assertEqual(result["esattore_formula_version"], ESATTORE_FORMULA_VERSION)
        self.assertEqual(result["excel_cells"]["I"], "350.00")
        self.assertEqual(result["excel_cells"]["K"], "120.00")
        self.assertEqual(result["excel_cells"]["L"], "100.00")
        self.assertEqual(result["excel_totals"]["W384"], "205.00")
        self.assertEqual(result["cash_cells"]["M13"], "205.00")
        self.assertEqual(result["cash_cells"]["M17"], "100.00")
        self.assertEqual(result["status"], "INCOMPLETE")

    def test_tuesday_sport_period_and_negative_carry(self) -> None:
        sport_rows = [
            {"day": f"2026-01-{day:02d}", "balance": str(value), "bonifico": "10" if day == 6 else "0"}
            for day, value in zip(range(6, 13), (10, 20, 30, 40, 50, 60, 70), strict=True)
        ]
        result = calculate_esattore(
            {"versato_sport": "100", "varie": "5"},
            operational_day="2026-01-13",
            current_sources={"vlt": "0", "pos": "0", "sport": "9"},
            sport_period_rows=sport_rows,
            prior_totals={"K384": "1000", "O384": "900", "M384": "2000", "P384": "1900"},
            previous_settlements={"K": "20", "M": "-50"},
            prior_stream_trust={"vlt": True, "sport": True},
        )
        self.assertEqual(result["excel_cells"]["M"], "295.00")
        self.assertEqual(result["excel_cells"]["N"], "245.00")
        self.assertEqual(result["excel_totals"]["V384"], "295.00")
        self.assertEqual(result["cash_cells"], {"M13": "100.00", "M17": "295.00"})

    def test_excel_zero_guard_short_circuits_sport_week(self) -> None:
        result = calculate_esattore(
            {},
            operational_day="2026-01-13",
            current_sources={"vlt": "0", "pos": "0", "sport": "0"},
            sport_period_rows=[{"day": "2026-01-06", "balance": "0", "bonifico": "99"}],
            prior_totals={},
            previous_settlements={},
            prior_stream_trust={"vlt": True, "sport": True},
        )
        self.assertEqual(result["excel_cells"]["M"], "0.00")
        self.assertEqual(result["stream_status"]["sport"], "COMPLETE")

    def test_missing_vlt_period_never_becomes_zero(self) -> None:
        result = calculate_esattore(
            {},
            operational_day="2026-01-05",
            current_sources={"vlt": "10", "pos": "2", "sport": "0"},
            vlt_period_rows=[],
            prior_totals={"K384": "100", "O384": "90"},
            prior_stream_trust={"vlt": True, "sport": True},
        )
        self.assertIsNone(result["excel_cells"]["K"])
        self.assertNotIn("M13", result["cash_cells"])
        self.assertTrue(any("VLT: sorgente giornaliera mancante" in item for item in result["missing_sources"]))

    def test_schedule_matches_excel_weekdays(self) -> None:
        monday = settlement_windows("2026-01-05")
        thursday = settlement_windows("2026-01-08")
        tuesday = settlement_windows("2026-01-13")
        self.assertEqual((monday["vlt"]["from"].isoformat(), monday["vlt"]["to"].isoformat()), ("2026-01-01", "2026-01-03"))
        self.assertEqual((thursday["vlt"]["from"].isoformat(), thursday["vlt"]["to"].isoformat()), ("2026-01-04", "2026-01-07"))
        self.assertEqual((tuesday["sport"]["from"].isoformat(), tuesday["sport"]["to"].isoformat()), ("2026-01-06", "2026-01-12"))


if __name__ == "__main__":
    unittest.main()
