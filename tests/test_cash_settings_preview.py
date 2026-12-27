from __future__ import annotations

from pathlib import Path

import pytest

from backend.excel_import_audit import preview_cash_setting_literals

SOURCE = Path(__file__).resolve().parents[1] / "Contabilità Palace 2026.xlsx"
pytestmark = pytest.mark.skipif(not SOURCE.is_file(), reason="Workbook Palace privato non disponibile")

def test_cash_setting_preview_reads_literals_without_writes() -> None:
    preview = preview_cash_setting_literals(SOURCE)
    entries = {entry["coordinate"]: entry for entry in preview["entries"]}

    assert preview["mode"] == "DRY_RUN"
    assert preview["database_writes"] == 0
    assert preview["observed_literals"] == 8
    assert preview["requires_manual_decision"] == []
    assert preview["ready_to_apply"] is True
    assert preview["automatic_values"] == 7
    assert entries["M19"]["suggested_value"] == "40000.00"
    assert entries["P14"]["suggested_value"] == "2000.00"
    assert entries["M25"]["suggested_value"] == "0.00"
    assert entries["M26"]["suggested_value"] == "0.00"
    assert entries["M26"]["state"] == "BLANK_FORMULA_ZERO"
    automatic = {entry["coordinate"]: entry for entry in preview["automatic_entries"]}
    assert automatic["AJ12"]["value"] == "-90.00"
    assert automatic["M17"]["value"] == "4891.46"
