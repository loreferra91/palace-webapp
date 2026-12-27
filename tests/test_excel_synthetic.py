"""Public, generated workbook fixture for the expense import contract."""

from __future__ import annotations

from datetime import date

from openpyxl import Workbook

from backend.excel_spese_import import preview_spese_fiches_import


def test_synthetic_spese_workbook_reconciles_without_private_file(tmp_path):
    source = tmp_path / "spese-synthetic.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "SPESE $ FICHES"
    sheet["B2"] = 5
    sheet["C2"] = 1
    sheet["B6"] = date(2026, 1, 2)
    sheet["D6"] = 2
    sheet["F6"] = "Materiale"
    sheet["G6"] = 1.25
    sheet["C384"] = 1.25
    sheet["D384"] = 2
    workbook.save(source)

    preview = preview_spese_fiches_import(source)

    assert preview["status"] == "READY"
    assert preview["database_writes"] == 0
    assert preview["totals"] == {"records": 4, "outflows": 1, "inflows": 1, "chips_movements": 2}
    assert {item["coordinate"]: item["mapped"] for item in preview["reconciliation"]} == {
        "C384": "1.25", "D384": "2.00", "M21": "4.00", "M22": "-0.75"
    }
