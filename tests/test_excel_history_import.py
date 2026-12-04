from __future__ import annotations

from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook

from backend import main
from backend.excel_history_import import preview_excel_history


def _workbook(path: Path) -> Path:
    book = Workbook()
    sheet = book.active
    sheet.title = "CONTA CASSA"
    sheet["A1"] = "Voce"
    sheet["B1"] = "Valore"
    sheet["A2"] = "Incasso"
    sheet["B2"] = 10
    sheet["C2"] = "=B2*2"
    password_sheet = book.create_sheet("PWD")
    password_sheet["A1"] = "segreto"
    book.save(path)
    return path


def test_preview_preserves_values_formulas_and_excludes_password_sheet(tmp_path: Path) -> None:
    source = _workbook(tmp_path / "source.xlsx")

    preview = preview_excel_history(source, include_records=True)

    assert preview["totals"] == {
        "sheets": 1,
        "excluded_sheets": 1,
        "rows": 2,
        "cells": 5,
        "formulas": 1,
    }
    assert preview["excluded_sheets"] == ["PWD"]
    row = next(item for item in preview["records"] if item["row_number"] == 2)
    assert row["values"] == {"A": "Incasso", "B": 10}
    assert row["formulas"] == {"C": "=B2*2"}


@pytest.fixture
def isolated_history_app(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    database = tmp_path / "history.sqlite3"
    source = _workbook(tmp_path / "source.xlsx")
    monkeypatch.setattr(main, "DATABASE_PATH", database)
    monkeypatch.setattr(main, "EXCEL_SOURCE_PATH", source)
    monkeypatch.setattr(main, "DEFAULT_ADMIN_EMAIL", "history-admin@palace.local")
    monkeypatch.setattr(main, "DEFAULT_ADMIN_PASSWORD", "history-password")
    main.init_db()
    client = TestClient(main.app)
    login = client.post("/auth/login", json={"email": "history-admin@palace.local", "password": "history-password"})
    assert login.status_code == 200, login.text
    headers = {"Authorization": f"Bearer {login.json()['access_token']}"}
    yield client, headers


def test_full_history_import_is_idempotent_and_browsable(isolated_history_app) -> None:
    client, headers = isolated_history_app
    preview = client.get("/admin/excel-import/full/preview", headers=headers)
    assert preview.status_code == 200, preview.text
    source_hash = preview.json()["source"]["sha256"]

    first = client.post(
        "/admin/excel-import/full/apply",
        headers=headers,
        json={"source_sha256": source_hash, "confirm": True},
    )
    second = client.post(
        "/admin/excel-import/full/apply",
        headers=headers,
        json={"source_sha256": source_hash, "confirm": True},
    )

    assert first.status_code == 200, first.text
    assert first.json()["already_imported"] is False
    assert second.status_code == 200, second.text
    assert second.json()["already_imported"] is True

    sheets = client.get("/admin/excel-history/sheets", headers=headers)
    rows = client.get("/admin/excel-history/rows?sheet=CONTA%20CASSA", headers=headers)
    significant = client.get("/admin/excel-history/significant-cells?sheet=CONTA%20CASSA", headers=headers)
    assert sheets.status_code == 200, sheets.text
    assert sheets.json()["sheets"][0]["rows"] == 2
    assert rows.status_code == 200, rows.text
    assert rows.json()["rows"][1]["formulas"] == {"C": "=B2*2"}
    assert significant.status_code == 200, significant.text
    assert significant.json()["counts"] == {
        "numeric_nonzero": 1,
        "numeric_zero_hidden": 0,
        "text_or_other": 3,
        "formula_without_cached_value": 1,
    }
    assert [cell["coordinate"] for cell in significant.json()["cells"]] == ["A1", "B1", "A2", "B2", "C2"]

    audit = client.get("/audit-log", headers=headers).json()
    assert sum(item["action"] == "excel_history_import_apply" for item in audit) == 1
