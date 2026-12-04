from __future__ import annotations

import hashlib
import warnings
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string


CASH_SETTING_CELLS = (
    ("M19", "cash.fondo_cassa", "Fondo cassa"),
    ("P14", "cash.acconto_bet1", "Acconto BET1"),
    ("P15", "cash.acconto_bet2", "Acconto BET2"),
    ("P16", "cash.acconto_bet3", "Acconto BET3"),
    ("P17", "cash.acconto_vlt", "Acconto VLT"),
    ("P18", "cash.acconto_bar", "Acconto Bar"),
    ("M24", "cash.stefano", "Stefano"),
    ("M25", "cash.problemi_tecnici", "Problemi tecnici"),
    ("M26", "cash.sovvenzione_sede", "Sovvenzione da sede"),
)

# Cached results exported by Excel for the read-only cells that currently
# block Conta Cassa.  These values form the migration baseline; live module
# snapshots take precedence as soon as the owning module publishes one for
# the selected operational day.
CASH_AUTOMATIC_BASELINE_CELLS = (
    ("AJ12", "vlt", "Bill-ticket dopo le 2", '=LOOKUP(2,1/(VLT!C9:C383<>""),VLT!AS9:AS383)'),
    ("M13", "esattore", "Cassetto VLT", "=ESATTORE!W384"),
    ("M14", "bar-pos", "Cassetto sigarette", "='BAR - POS - SIGARETTE'!Q384-'BAR - POS - SIGARETTE'!R384+'DISTRIBUTORE SIGA'!J3"),
    ("M15", "bar-pos", "Cassetto bar", "='BAR - POS - SIGARETTE'!C384-'BAR - POS - SIGARETTE'!E384-'BAR - POS - SIGARETTE'!F384"),
    ("M16", "fastbet", "Cassetto Fastbet", "='FASTBET-TICKET STAMPATI'!H384"),
    ("M17", "esattore", "Cassetto Sport/VR/Ippica", "=ESATTORE!V384"),
    ("M23", "refill", "Conta refill", "=REFILL!F384"),
)


def _columns(start: str, end: str) -> tuple[str, ...]:
    first = column_index_from_string(start)
    last = column_index_from_string(end)
    from openpyxl.utils import get_column_letter

    return tuple(get_column_letter(index) for index in range(first, last + 1))


SHEET_SPECS = (
    {
        "module": "vlt",
        "sheet": "VLT",
        "date_column": "B",
        "input_columns": (
            "C", "D", "E", "F", "G", "H", "J", "K", "M", "N", "Q", "R", "S",
            "T", "U", "V", "X", "Y", "Z", "AA", "AB", "AC", "AE", "AF", "AG",
            "AH", "AI", "AJ",
        ),
    },
    {
        "module": "bar-pos",
        "sheet": "BAR - POS - SIGARETTE",
        "date_column": "B",
        "input_columns": ("C", "D", "E", "F", "I", "J", "K", "L", "Q", "R"),
    },
    {"module": "distributore-sigarette", "sheet": "DISTRIBUTORE SIGA", "date_column": "B", "input_columns": _columns("C", "F")},
    {
        "module": "sport",
        "sheet": "SPORT-VR-IPPICA",
        "date_column": "H",
        "input_columns": ("D", "E", "I", "J", "K", "L", "O", "P", "Q", "U", "V", "W"),
    },
    {"module": "fastbet", "sheet": "FASTBET-TICKET STAMPATI", "date_column": "B", "input_columns": ("C", "D", "F", "J")},
    {
        "module": "esattore",
        "sheet": "ESATTORE",
        "date_column": "B",
        "input_columns": ("D", "E", "F", "O", "P", "R", "V", "W", "X", "Y"),
    },
    {"module": "refill", "sheet": "REFILL", "date_column": "C", "input_columns": ("E",) + _columns("J", "AV")},
    {
        "module": "spese-fiches",
        "sheet": "SPESE $ FICHES",
        "date_column": "B",
        "input_columns": ("D", "F", "G", "I", "J", "L", "M", "O", "P", "R", "S", "U", "V", "X", "Y"),
    },
)


def _day(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def _is_activity(value: Any) -> bool:
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip() not in {"", "-", "0", "0.0", "0.00"}


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _audit_sheet(formula_sheet: Any, value_sheet: Any, spec: dict[str, Any]) -> dict[str, Any]:
    dated_rows: list[tuple[int, date]] = []
    activity_rows = 0
    literal_input_cells = 0
    date_index = column_index_from_string(spec["date_column"]) - 1
    input_indexes = tuple(
        index
        for index in (column_index_from_string(column) - 1 for column in spec["input_columns"])
        if index != date_index
    )
    max_column = max((date_index, *input_indexes)) + 1
    with warnings.catch_warnings():
        # openpyxl warns that unsupported drawing extensions would be removed
        # on save. This audit never saves the source workbook.
        warnings.filterwarnings("ignore", message="Conditional Formatting extension is not supported.*")
        warnings.filterwarnings("ignore", message="Sparkline Group extension is not supported.*")
        formula_rows = formula_sheet.iter_rows(min_row=1, max_col=max_column)
        value_rows = value_sheet.iter_rows(min_row=1, max_col=max_column)
        for row, (formula_cells, value_cells) in enumerate(zip(formula_rows, value_rows), start=1):
            row_day = _day(value_cells[date_index].value)
            if row_day is None:
                continue
            dated_rows.append((row, row_day))
            row_has_activity = False
            for index in input_indexes:
                formula_cell = formula_cells[index]
                if formula_cell.data_type == "f":
                    continue
                value = value_cells[index].value
                if _is_activity(value):
                    literal_input_cells += 1
                    row_has_activity = True
            if row_has_activity:
                activity_rows += 1

    days = [item[1] for item in dated_rows]
    duplicate_days = sorted({day.isoformat() for day in days if days.count(day) > 1})
    out_of_order = any(days[index] < days[index - 1] for index in range(1, len(days)))
    issues: list[str] = []
    if duplicate_days:
        issues.append(f"Date duplicate: {', '.join(duplicate_days[:10])}")
    if out_of_order:
        issues.append("Date non ordinate cronologicamente")

    return {
        "module": spec["module"],
        "sheet": spec["sheet"],
        "date_column": spec["date_column"],
        "dated_rows": len(dated_rows),
        "activity_rows": activity_rows,
        "empty_dated_rows": len(dated_rows) - activity_rows,
        "literal_input_cells": literal_input_cells,
        "first_day": min(days).isoformat() if days else None,
        "last_day": max(days).isoformat() if days else None,
        "status": "REVIEW_REQUIRED" if activity_rows else "EMPTY",
        "issues": issues,
    }


def audit_excel_history(path: str | Path, specs: Iterable[dict[str, Any]] = SHEET_SPECS) -> dict[str, Any]:
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(source)

    formula_book = load_workbook(source, read_only=True, data_only=False)
    value_book = load_workbook(source, read_only=True, data_only=True)
    try:
        sheets: list[dict[str, Any]] = []
        for spec in specs:
            sheet_name = spec["sheet"]
            if sheet_name not in formula_book.sheetnames:
                sheets.append({
                    "module": spec["module"],
                    "sheet": sheet_name,
                    "date_column": spec["date_column"],
                    "dated_rows": 0,
                    "activity_rows": 0,
                    "empty_dated_rows": 0,
                    "literal_input_cells": 0,
                    "first_day": None,
                    "last_day": None,
                    "status": "MISSING_SHEET",
                    "issues": ["Foglio non presente"],
                })
                continue
            sheets.append(_audit_sheet(formula_book[sheet_name], value_book[sheet_name], spec))
    finally:
        formula_book.close()
        value_book.close()

    return {
        "source": {
            "file_name": source.name,
            "size_bytes": source.stat().st_size,
            "sha256": _sha256(source),
        },
        "mode": "DRY_RUN",
        "database_writes": 0,
        "status": "REVIEW_REQUIRED",
        "totals": {
            "sheets": len(sheets),
            "dated_rows": sum(item["dated_rows"] for item in sheets),
            "activity_rows": sum(item["activity_rows"] for item in sheets),
            "literal_input_cells": sum(item["literal_input_cells"] for item in sheets),
            "missing_sheets": sum(item["status"] == "MISSING_SHEET" for item in sheets),
        },
        "sheets": sheets,
        "next_step": "Convalidare le mappature riga per riga prima di abilitare qualsiasi scrittura nel database.",
    }


def preview_cash_setting_literals(path: str | Path) -> dict[str, Any]:
    """Read administrative Conta Cassa literals without applying defaults or writes."""
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(source)

    formula_book = load_workbook(source, read_only=True, data_only=False)
    value_book = load_workbook(source, read_only=True, data_only=True)
    try:
        if "CONTA CASSA" not in formula_book.sheetnames:
            raise ValueError("Foglio CONTA CASSA non presente")
        formula_sheet = formula_book["CONTA CASSA"]
        value_sheet = value_book["CONTA CASSA"]
        entries: list[dict[str, Any]] = []
        for coordinate, key, label in CASH_SETTING_CELLS:
            formula_value = formula_sheet[coordinate].value
            observed = value_sheet[coordinate].value
            is_formula = isinstance(formula_value, str) and formula_value.startswith("=")
            suggested_value: str | None = None
            state = "BLANK"
            if is_formula:
                state = "FORMULA_NOT_APPLICABLE"
            elif coordinate == "M26" and observed in (None, ""):
                # In J22 Excel treats the empty literal cell as numeric zero.
                # Persisting that interpretation makes the web calculation
                # explicit and auditable without changing the formula.
                suggested_value = "0.00"
                state = "BLANK_FORMULA_ZERO"
            elif observed not in (None, "") and not isinstance(observed, bool):
                try:
                    number = Decimal(str(observed).strip().replace(",", "."))
                    if number.is_finite():
                        suggested_value = format(number.quantize(Decimal("0.01")), ".2f")
                        state = "OBSERVED_LITERAL"
                    else:
                        state = "INVALID"
                except (InvalidOperation, AttributeError):
                    state = "INVALID"
            entries.append({
                "coordinate": coordinate,
                "key": key,
                "label": label,
                "suggested_value": suggested_value,
                "state": state,
            })

        automatic_entries: list[dict[str, Any]] = []
        for coordinate, module, label, expected_formula in CASH_AUTOMATIC_BASELINE_CELLS:
            observed = value_sheet[coordinate].value
            value: str | None = None
            state = "MISSING_CACHED_VALUE"
            if observed not in (None, "") and not isinstance(observed, bool):
                try:
                    number = Decimal(str(observed).strip().replace(",", "."))
                    if number.is_finite():
                        value = format(number.quantize(Decimal("0.01")), ".2f")
                        state = "OBSERVED_CACHED_RESULT"
                    else:
                        state = "INVALID"
                except (InvalidOperation, AttributeError):
                    state = "INVALID"
            automatic_entries.append({
                "coordinate": coordinate,
                "module": module,
                "label": label,
                "value": value,
                "state": state,
                "source_sheet": "CONTA CASSA",
                "source_cell": coordinate,
                "source_formula": expected_formula,
            })
    finally:
        formula_book.close()
        value_book.close()

    return {
        "source": {"file_name": source.name, "size_bytes": source.stat().st_size, "sha256": _sha256(source)},
        "sheet": "CONTA CASSA",
        "mode": "DRY_RUN",
        "database_writes": 0,
        "entries": entries,
        "observed_literals": sum(item["state"] == "OBSERVED_LITERAL" for item in entries),
        "requires_manual_decision": [item["coordinate"] for item in entries if item["suggested_value"] is None],
        "automatic_entries": automatic_entries,
        "automatic_values": sum(item["state"] == "OBSERVED_CACHED_RESULT" for item in automatic_entries),
        "ready_to_apply": all(item["suggested_value"] is not None for item in entries)
        and all(item["value"] is not None for item in automatic_entries),
    }
