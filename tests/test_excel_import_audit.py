from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

from backend.excel_import_audit import audit_excel_history


def test_excel_history_audit_is_read_only_and_counts_literal_activity(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "TEST"
    sheet["B2"] = datetime(2026, 1, 1)
    sheet["C2"] = 100
    sheet["D2"] = "=C2*2"
    sheet["B3"] = datetime(2026, 1, 2)
    sheet["C3"] = 0
    book.save(source)

    result = audit_excel_history(source, ({
        "module": "test",
        "sheet": "TEST",
        "date_column": "B",
        "input_columns": ("B", "C", "D"),
    },))

    assert result["mode"] == "DRY_RUN"
    assert result["database_writes"] == 0
    assert result["source"]["sha256"]
    assert result["totals"]["dated_rows"] == 2
    assert result["totals"]["activity_rows"] == 1
    assert result["totals"]["literal_input_cells"] == 1
    assert result["sheets"][0]["first_day"] == "2026-01-01"
    assert result["sheets"][0]["last_day"] == "2026-01-02"


def test_excel_history_audit_reports_missing_sheet_without_writing(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    book = Workbook()
    book.save(source)

    result = audit_excel_history(source, ({
        "module": "missing",
        "sheet": "NOT PRESENT",
        "date_column": "A",
        "input_columns": ("B",),
    },))

    assert result["database_writes"] == 0
    assert result["totals"]["missing_sheets"] == 1
    assert result["sheets"][0]["status"] == "MISSING_SHEET"
