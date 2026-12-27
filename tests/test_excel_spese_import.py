from pathlib import Path

import pytest

from backend.excel_spese_import import preview_spese_fiches_import


SOURCE = Path(__file__).resolve().parents[1] / "Contabilità Palace 2026.xlsx"
pytestmark = pytest.mark.skipif(not SOURCE.is_file(), reason="Workbook Palace privato non disponibile")


def test_spese_fiches_mapping_reconciles_original_workbook_to_the_cent() -> None:
    result = preview_spese_fiches_import(SOURCE)

    assert result["status"] == "READY"
    assert result["can_apply"] is True
    assert result["database_writes"] == 0
    assert result["totals"] == {
        "records": 26,
        "outflows": 19,
        "inflows": 5,
        "chips_movements": 2,
    }
    assert result["issues"] == []
    assert all(item["status"] == "MATCH" and item["delta"] == "0.00" for item in result["reconciliation"])
    assert {item["coordinate"]: item["expected"] for item in result["reconciliation"]} == {
        "C384": "1787.57",
        "D384": "1771.12",
        "M21": "0.00",
        "M22": "16.45",
    }


def test_spese_fiches_mapping_preserves_formula_amounts_as_resolved_inputs() -> None:
    result = preview_spese_fiches_import(SOURCE)
    by_key = {item["source_key"]: item for item in result["records"]}

    assert by_key["SPESE $ FICHES!F204:G204"]["payload"]["raw_input"]["amount"] == "446.35"
    assert by_key["SPESE $ FICHES!F227:G227"]["payload"]["raw_input"]["amount"] == "198.18"
    assert by_key["SPESE $ FICHES!D240"]["payload"]["raw_input"]["direction"] == "INFLOW"
