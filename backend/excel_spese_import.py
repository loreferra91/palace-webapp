from __future__ import annotations

import hashlib
import json
import warnings
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

try:
    from .expenses_engine import calculate_chips_movement, calculate_expense_entry, summarize_expenses
except ImportError:  # pragma: no cover - direct backend execution
    from expenses_engine import calculate_chips_movement, calculate_expense_entry, summarize_expenses


CENT = Decimal("0.01")
IMPORT_VERSION = "spese-fiches-excel-import-2026-v1"
SHEET_NAME = "SPESE $ FICHES"
EXPENSE_PAIRS = (("F", "G"), ("I", "J"), ("L", "M"), ("O", "P"), ("R", "S"), ("U", "V"), ("X", "Y"))


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _money(value: Any, *, coordinate: str, allow_zero: bool = True) -> Decimal:
    if isinstance(value, bool) or value in (None, ""):
        raise ValueError(f"{coordinate}: importo mancante")
    try:
        result = Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"{coordinate}: importo non numerico") from exc
    if result < 0 or (not allow_zero and result == 0):
        raise ValueError(f"{coordinate}: importo non valido")
    return result


def _record_hash(record: dict[str, Any]) -> str:
    stable = {
        "source_key": record["source_key"],
        "day": record["day"],
        "record_kind": record["record_kind"],
        "payload": record["payload"],
    }
    encoded = json.dumps(stable, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def _source_day(value: Any, coordinate: str) -> str:
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    raise ValueError(f"{coordinate}: data mancante o non valida")


def _append_record(
    records: list[dict[str, Any]],
    *,
    source_key: str,
    source_cells: list[str],
    day: str,
    payload: dict[str, Any],
) -> None:
    record = {
        "source_key": source_key,
        "source_cells": source_cells,
        "day": day,
        "record_kind": payload["record_kind"],
        "payload": payload,
    }
    record["record_hash"] = _record_hash(record)
    records.append(record)


def preview_spese_fiches_import(path: str | Path) -> dict[str, Any]:
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(source)

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Conditional Formatting extension is not supported.*")
        warnings.filterwarnings("ignore", message="Sparkline Group extension is not supported.*")
        formula_book = load_workbook(source, read_only=True, data_only=False)
        value_book = load_workbook(source, read_only=True, data_only=True)
    try:
        if SHEET_NAME not in formula_book.sheetnames or SHEET_NAME not in value_book.sheetnames:
            raise ValueError(f"Foglio non presente: {SHEET_NAME}")
        formula_sheet = formula_book[SHEET_NAME]
        value_sheet = value_book[SHEET_NAME]
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Conditional Formatting extension is not supported.*")
            warnings.filterwarnings("ignore", message="Sparkline Group extension is not supported.*")
            formula_rows = list(formula_sheet.iter_rows(min_row=1, max_row=384, max_col=25))
            value_rows = list(value_sheet.iter_rows(min_row=1, max_row=384, max_col=25))

        issues: list[str] = []
        records: list[dict[str, Any]] = []
        dated_years: list[int] = []
        for row_number in range(6, 384):
            formula_row = formula_rows[row_number - 1]
            value_row = value_rows[row_number - 1]
            day_value = value_row[1].value
            if isinstance(day_value, (date, datetime)):
                dated_years.append(day_value.year)

            inflow_value = value_row[3].value
            if inflow_value not in (None, "", 0):
                try:
                    day = _source_day(day_value, f"B{row_number}")
                    amount = _money(inflow_value, coordinate=f"D{row_number}", allow_zero=False)
                    payload = calculate_expense_entry({
                        "direction": "INFLOW",
                        "category": "ADJUSTMENT",
                        "amount": str(amount),
                        "description": f"Entrata storica Excel D{row_number}",
                        "document": f"{SHEET_NAME}!D{row_number}",
                        "operator": "Importazione Excel",
                        "notes": "Valore letterale della colonna ENTRATE.",
                    })
                    _append_record(
                        records,
                        source_key=f"{SHEET_NAME}!D{row_number}",
                        source_cells=[f"B{row_number}", f"D{row_number}"],
                        day=day,
                        payload=payload,
                    )
                except ValueError as exc:
                    issues.append(str(exc))

            for description_column, amount_column in EXPENSE_PAIRS:
                description_index = ord(description_column) - ord("A")
                amount_index = ord(amount_column) - ord("A")
                description = value_row[description_index].value
                amount_value = value_row[amount_index].value
                if description in (None, "") and amount_value in (None, "", 0):
                    continue
                coordinate = f"{description_column}{row_number}:{amount_column}{row_number}"
                try:
                    day = _source_day(day_value, f"B{row_number}")
                    if description in (None, ""):
                        raise ValueError(f"{coordinate}: descrizione mancante")
                    amount = _money(amount_value, coordinate=f"{amount_column}{row_number}", allow_zero=False)
                    payload = calculate_expense_entry({
                        "direction": "OUTFLOW",
                        "category": "REAL_EXPENSE",
                        "amount": str(amount),
                        "description": str(description).strip(),
                        "document": f"{SHEET_NAME}!{coordinate}",
                        "operator": "Importazione Excel",
                        "notes": (
                            f"Importo ricavato dal valore calcolato di {amount_column}{row_number}."
                            if formula_row[amount_index].data_type == "f"
                            else "Valore letterale del foglio storico."
                        ),
                    })
                    _append_record(
                        records,
                        source_key=f"{SHEET_NAME}!{coordinate}",
                        source_cells=[f"B{row_number}", f"{description_column}{row_number}", f"{amount_column}{row_number}"],
                        day=day,
                        payload=payload,
                    )
                except ValueError as exc:
                    issues.append(str(exc))

        primary_year = max(dated_years) if dated_years else None
        if primary_year is None:
            issues.append("Impossibile determinare l'anno contabile per B2/C2")
        else:
            baseline_day = date(primary_year, 1, 1).isoformat()
            for coordinate, movement_type in (("B2", "BALANCE"), ("C2", "REIMBURSEMENT")):
                try:
                    column_index = ord(coordinate[0]) - ord("A")
                    value = value_rows[1][column_index].value
                    amount = _money(value, coordinate=coordinate, allow_zero=False)
                    payload = calculate_chips_movement({
                        "movement_type": movement_type,
                        "amount": str(amount),
                        "description": "Baseline fiches dal foglio storico",
                        "source_ref": f"{SHEET_NAME}!{coordinate}",
                        "operator": "Importazione Excel",
                        "notes": f"Baseline attribuita al {baseline_day}; la data non è presente nella cella sorgente.",
                    })
                    _append_record(
                        records,
                        source_key=f"{SHEET_NAME}!{coordinate}",
                        source_cells=[coordinate],
                        day=baseline_day,
                        payload=payload,
                    )
                except ValueError as exc:
                    issues.append(str(exc))

        summary = summarize_expenses({"day": item["day"], "payload": item["payload"]} for item in records)
        expected = {
            "C384": _money(value_rows[383][2].value, coordinate="C384"),
            "D384": _money(value_rows[383][3].value, coordinate="D384"),
            "M21": _money(value_rows[1][1].value, coordinate="B2") - _money(value_rows[1][2].value, coordinate="C2"),
        }
        expected["M22"] = expected["C384"] - expected["D384"]
        actual = {
            "C384": Decimal(summary["excel_totals"].get("C384", "0")),
            "D384": Decimal(summary["excel_totals"].get("D384", "0")),
            "M21": Decimal(summary["cash_cells"].get("M21", "0")),
            "M22": Decimal(summary["cash_cells"].get("M22", "0")),
        }
        reconciliation = []
        for coordinate in ("C384", "D384", "M21", "M22"):
            delta = (actual[coordinate] - expected[coordinate]).quantize(CENT)
            reconciliation.append({
                "coordinate": coordinate,
                "expected": format(expected[coordinate], ".2f"),
                "mapped": format(actual[coordinate], ".2f"),
                "delta": format(delta, ".2f"),
                "status": "MATCH" if delta == 0 else "MISMATCH",
            })
            if delta != 0:
                issues.append(f"{coordinate}: differenza {delta}")

        source_hash = _sha256(source)
        outflows = sum(item["record_kind"] == "EXPENSE_ENTRY" and item["payload"]["raw_input"]["direction"] == "OUTFLOW" for item in records)
        inflows = sum(item["record_kind"] == "EXPENSE_ENTRY" and item["payload"]["raw_input"]["direction"] == "INFLOW" for item in records)
        chips = sum(item["record_kind"] == "CHIPS_MOVEMENT" for item in records)
        return {
            "module": "spese-fiches",
            "sheet": SHEET_NAME,
            "import_version": IMPORT_VERSION,
            "source": {"file_name": source.name, "sha256": source_hash, "size_bytes": source.stat().st_size},
            "mode": "DRY_RUN",
            "database_writes": 0,
            "status": "READY" if not issues else "BLOCKED",
            "can_apply": not issues,
            "totals": {"records": len(records), "outflows": outflows, "inflows": inflows, "chips_movements": chips},
            "reconciliation": reconciliation,
            "issues": issues,
            "records": records,
        }
    finally:
        formula_book.close()
        value_book.close()
