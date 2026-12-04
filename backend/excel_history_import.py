from __future__ import annotations

import hashlib
import json
import math
import warnings
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


IMPORT_VERSION = "excel-workbook-archive-2026-v1"
EXCLUDED_SHEETS = frozenset({"PWD"})


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _json_value(value: Any) -> Any:
    if value is None or isinstance(value, (str, bool, int)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if hasattr(value, "text"):
        return str(value.text)
    return str(value)


def _record_hash(record: dict[str, Any]) -> str:
    stable = {
        "sheet_name": record["sheet_name"],
        "row_number": record["row_number"],
        "values": record["values"],
        "formulas": record["formulas"],
    }
    encoded = json.dumps(stable, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def preview_excel_history(path: str | Path, *, include_records: bool = False) -> dict[str, Any]:
    """Create an immutable row-level representation of the workbook.

    Cached values and original formulas are kept separately. Blank cells are not
    materialized, so a blank can never be confused with a numeric zero.
    """
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(source)

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Conditional Formatting extension is not supported.*")
        warnings.filterwarnings("ignore", message="Sparkline Group extension is not supported.*")
        formula_book = load_workbook(source, read_only=True, data_only=False, keep_links=False)
        value_book = load_workbook(source, read_only=True, data_only=True, keep_links=False)

    records: list[dict[str, Any]] = []
    sheets: list[dict[str, Any]] = []
    total_cells = 0
    total_formulas = 0
    try:
        for sheet_index, sheet_name in enumerate(formula_book.sheetnames):
            formula_sheet = formula_book[sheet_name]
            value_sheet = value_book[sheet_name]
            if sheet_name in EXCLUDED_SHEETS:
                sheets.append({
                    "sheet_name": sheet_name,
                    "sheet_index": sheet_index,
                    "sheet_state": formula_sheet.sheet_state,
                    "status": "EXCLUDED_SENSITIVE",
                    "rows": 0,
                    "cells": 0,
                    "formulas": 0,
                })
                continue

            sheet_rows = 0
            sheet_cells = 0
            sheet_formulas = 0
            max_column = max(formula_sheet.max_column, value_sheet.max_column)
            max_row = max(formula_sheet.max_row, value_sheet.max_row)
            formula_rows = formula_sheet.iter_rows(min_row=1, max_row=max_row, max_col=max_column)
            value_rows = value_sheet.iter_rows(min_row=1, max_row=max_row, max_col=max_column)
            for row_number, (formula_row, value_row) in enumerate(zip(formula_rows, value_rows), start=1):
                values: dict[str, Any] = {}
                formulas: dict[str, Any] = {}
                for column_index, (formula_cell, value_cell) in enumerate(zip(formula_row, value_row), start=1):
                    column = get_column_letter(column_index)
                    formula_value = formula_cell.value
                    cached_value = value_cell.value
                    is_formula = formula_cell.data_type == "f" or (
                        isinstance(formula_value, str) and formula_value.startswith("=")
                    )
                    if is_formula:
                        formulas[column] = _json_value(formula_value)
                        sheet_formulas += 1
                    if cached_value is not None:
                        values[column] = _json_value(cached_value)
                    elif not is_formula and formula_value is not None:
                        values[column] = _json_value(formula_value)
                if not values and not formulas:
                    continue
                populated_columns = set(values) | set(formulas)
                sheet_rows += 1
                sheet_cells += len(populated_columns)
                record = {
                    "sheet_name": sheet_name,
                    "sheet_index": sheet_index,
                    "sheet_state": formula_sheet.sheet_state,
                    "row_number": row_number,
                    "values": values,
                    "formulas": formulas,
                }
                record["record_hash"] = _record_hash(record)
                records.append(record)

            total_cells += sheet_cells
            total_formulas += sheet_formulas
            sheets.append({
                "sheet_name": sheet_name,
                "sheet_index": sheet_index,
                "sheet_state": formula_sheet.sheet_state,
                "status": "READY",
                "rows": sheet_rows,
                "cells": sheet_cells,
                "formulas": sheet_formulas,
            })
    finally:
        formula_book.close()
        value_book.close()

    result: dict[str, Any] = {
        "source": {
            "file_name": source.name,
            "size_bytes": source.stat().st_size,
            "sha256": _sha256(source),
        },
        "import_version": IMPORT_VERSION,
        "mode": "DRY_RUN",
        "database_writes": 0,
        "status": "READY",
        "excluded_sheets": sorted(EXCLUDED_SHEETS),
        "totals": {
            "sheets": sum(item["status"] == "READY" for item in sheets),
            "excluded_sheets": sum(item["status"] != "READY" for item in sheets),
            "rows": len(records),
            "cells": total_cells,
            "formulas": total_formulas,
        },
        "sheets": sheets,
    }
    if include_records:
        result["records"] = records
    return result
