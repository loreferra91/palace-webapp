from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
FORMULA_VERSION = "conta-cassa-approved-2026-v2"
COMPATIBLE_CASH_SOURCE_VERSIONS = frozenset({"conta-cassa-excel-2026-v1", FORMULA_VERSION})

COIN_DENOMINATIONS = {
    "D10": Decimal("0.01"),
    "D11": Decimal("0.02"),
    "D12": Decimal("0.05"),
    "D13": Decimal("0.10"),
    "D14": Decimal("0.20"),
    "D15": Decimal("2.00"),
    "D16": Decimal("1.00"),
    "D17": Decimal("0.50"),
    "D18": Decimal("2.00"),
    "D19": Decimal("1.00"),
    "D20": Decimal("0.50"),
    "D21": Decimal("0.20"),
    "D22": Decimal("0.10"),
    "D23": Decimal("0.05"),
    "D24": Decimal("0.02"),
    "D25": Decimal("0.01"),
}

BANKNOTE_DENOMINATIONS = {
    "I10": Decimal("500.00"),
    "I11": Decimal("200.00"),
    "I12": Decimal("100.00"),
    "I13": Decimal("50.00"),
    "I14": Decimal("20.00"),
    "I15": Decimal("10.00"),
    "I16": Decimal("5.00"),
}

MONEY_INPUTS = {
    "M10": "NOVOCASH",
    "M11": "TICKET VLT/POS",
    "P9": "SCHEDINE DA REF.",
    "P10": "TKT PAGATI",
    "P11": "SCASS. VLT/SELF",
    "P12": "DIFF VLT",
    "P20": "REFILL/SCASS. BET1",
    "P21": "REFILL/SCASS. BET2",
    "P22": "REFILL/SCASS. BET3",
    "P23": "REFILL VLT",
    "P24": "NOVO BLOCCATA",
}

EDITABLE_CELLS = frozenset((*COIN_DENOMINATIONS, *BANKNOTE_DENOMINATIONS, *MONEY_INPUTS))
YELLOW_CELLS = frozenset((*EDITABLE_CELLS, "U17"))

FORMULAS = {
    "J19": "=J17+E26+M10+P9+P10+P12+P14+P15+P16+P17+P18+P21+P22+P23+P20+M25+M11+P24",
    "M20": "=M13+M15+M16+M17-M23-M22+AJ12+M14-M21-M24",
    "J22": "=M19+M20+P11+M26",
    "J25": "=J19-J22",
}

# Read-only cells that feed the four binding formulas.  These are source
# contracts, not alternative calculations: the owning module must reproduce
# the referenced Excel result before publishing the value to Conta Cassa.
AUTOMATIC_SOURCE_CONTRACT = {
    "M13": {"label": "VLT", "module": "esattore", "excel_formula": "=ESATTORE!W384", "status": "verified_backend_mapping"},
    "M14": {
        "label": "SIGARETTE",
        "module": "bar-pos",
        "excel_formula": "='BAR - POS - SIGARETTE'!Q384-'BAR - POS - SIGARETTE'!R384+'DISTRIBUTORE SIGA'!J3",
        "status": "verified_backend_mapping",
    },
    "M15": {
        "label": "BAR",
        "module": "bar-pos",
        "excel_formula": "='BAR - POS - SIGARETTE'!C384-'BAR - POS - SIGARETTE'!E384-'BAR - POS - SIGARETTE'!F384",
        "status": "verified_backend_mapping",
    },
    "M16": {"label": "FASTBET", "module": "fastbet", "excel_formula": "='FASTBET-TICKET STAMPATI'!H384", "status": "verified_backend_mapping"},
    "M17": {"label": "SPORT/VR/IPP.", "module": "esattore", "excel_formula": "=ESATTORE!V384", "status": "verified_backend_mapping"},
    "M21": {"label": "FICHES", "module": "spese-fiches", "excel_formula": "='SPESE $ FICHES'!B2-'SPESE $ FICHES'!C2", "status": "verified_expenses_fiches_excel_2026_v1"},
    "M22": {"label": "CONTA SPESE", "module": "spese-fiches", "excel_formula": "='SPESE $ FICHES'!C384-'SPESE $ FICHES'!D384", "status": "verified_expenses_fiches_excel_2026_v1"},
    "M23": {"label": "CONTA REFILL", "module": "refill", "excel_formula": "=REFILL!F384", "status": "verified_refill_excel_2026_v1"},
    "AJ12": {
        "label": "BILL-TICKET DOPO LE 2",
        "module": "vlt",
        "excel_formula": '=LOOKUP(2,1/(VLT!C9:C383<>""),VLT!AS9:AS383)',
        "status": "verified_backend_mapping",
    },
}

UNRESOLVED_READ_ONLY_CELLS = {
    "U17": "Formula storica VLT su colonne di appoggio",
}

SETTING_SOURCE_CONTRACT = {
    "M19": {
        "label": "FONDO CASSA",
        "setting": "cash.fondo_cassa",
        "default_policy": "forbidden",
        "status": "requires_configured_setting",
    },
    "P14": {"label": "ACCONTO BET1", "setting": "cash.acconto_bet1", "excel_literal": "2000.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "P15": {"label": "ACCONTO BET2", "setting": "cash.acconto_bet2", "excel_literal": "240.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "P16": {"label": "ACCONTO BET3", "setting": "cash.acconto_bet3", "excel_literal": "2000.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "P17": {"label": "ACCONTO VLT", "setting": "cash.acconto_vlt", "excel_literal": "3000.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "P18": {"label": "ACCONTO BAR", "setting": "cash.acconto_bar", "excel_literal": "500.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "M24": {"label": "STEFANO", "setting": "cash.stefano", "excel_literal": "0.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "M25": {"label": "PROBL. TECNICI", "setting": "cash.problemi_tecnici", "excel_literal": "0.00", "default_policy": "forbidden", "status": "requires_configured_setting"},
    "M26": {"label": "SOVVENZIONE DA SEDE", "setting": "cash.sovvenzione_sede", "excel_literal": None, "default_policy": "forbidden", "status": "requires_configured_setting"},
}

def _decimal(value: Any, *, coordinate: str) -> Decimal:
    if value in (None, ""):
        return Decimal("0")
    if isinstance(value, bool):
        raise ValueError(f"{coordinate}: valore booleano non ammesso")
    try:
        number = Decimal(str(value).strip().replace(",", "."))
    except (InvalidOperation, AttributeError) as exc:
        raise ValueError(f"{coordinate}: valore numerico non valido") from exc
    if not number.is_finite():
        raise ValueError(f"{coordinate}: valore non finito non ammesso")
    return number


def _money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def decimal_string(value: Decimal) -> str:
    return format(_money(value), "f")


def validate_editable_fields(fields: dict[str, Any]) -> dict[str, Decimal]:
    unknown = sorted(set(fields) - EDITABLE_CELLS)
    if unknown:
        raise ValueError(f"Celle non modificabili: {', '.join(unknown)}")

    normalized: dict[str, Decimal] = {}
    for coordinate in EDITABLE_CELLS:
        number = _decimal(fields.get(coordinate), coordinate=coordinate)
        if coordinate in COIN_DENOMINATIONS or coordinate in BANKNOTE_DENOMINATIONS:
            if number < 0 or number != number.to_integral_value():
                raise ValueError(f"{coordinate}: la quantità deve essere un intero maggiore o uguale a zero")
        normalized[coordinate] = number
    return normalized


def manifest() -> dict[str, Any]:
    fields: list[dict[str, Any]] = []
    for coordinate, denomination in COIN_DENOMINATIONS.items():
        fields.append({
            "excel_cell": coordinate,
            "label": f"Monete {denomination}",
            "datatype": "integer",
            "editable": True,
            "denomination_eur": decimal_string(denomination),
        })
    for coordinate, denomination in BANKNOTE_DENOMINATIONS.items():
        fields.append({
            "excel_cell": coordinate,
            "label": f"Banconote {denomination}",
            "datatype": "integer",
            "editable": True,
            "denomination_eur": decimal_string(denomination),
        })
    for coordinate, label in MONEY_INPUTS.items():
        fields.append({
            "excel_cell": coordinate,
            "label": label,
            "datatype": "decimal",
            "editable": True,
        })
    fields.append({
        "excel_cell": "U17",
        "label": "Formula storica VLT",
        "datatype": "decimal",
        "editable": False,
        "warning": "La cella è gialla ma contiene una formula nell'originale; mantenuta in sola lettura.",
    })
    return {
        "excel_sheet": "CONTA CASSA",
        "formula_version": FORMULA_VERSION,
        "yellow_cell_count": len(YELLOW_CELLS),
        "editable_cell_count": len(EDITABLE_CELLS),
        "fields": fields,
        "formulas": FORMULAS,
        "automatic_source_contract": AUTOMATIC_SOURCE_CONTRACT,
        "setting_source_contract": SETTING_SOURCE_CONTRACT,
        "unresolved_read_only_cells": UNRESOLVED_READ_ONLY_CELLS,
    }


def calculate_cash(
    fields: dict[str, Any],
    system_cells: dict[str, Any] | None = None,
    *,
    missing_sources: list[str] | None = None,
) -> dict[str, Any]:
    inputs = validate_editable_fields(fields)
    cells: dict[str, Decimal] = {}
    cells.update(inputs)
    for coordinate, value in (system_cells or {}).items():
        cells[coordinate] = _decimal(value, coordinate=coordinate)

    for index, (coordinate, denomination) in enumerate(COIN_DENOMINATIONS.items(), start=10):
        cells[f"E{index}"] = _money(inputs[coordinate] * denomination)
    cells["E26"] = _money(sum((cells[f"E{index}"] for index in range(10, 26)), Decimal("0")))

    for index, (coordinate, denomination) in enumerate(BANKNOTE_DENOMINATIONS.items(), start=10):
        cells[f"J{index}"] = _money(inputs[coordinate] * denomination)
    cells["J17"] = _money(sum((cells[f"J{index}"] for index in range(10, 17)), Decimal("0")))

    def value(coordinate: str) -> Decimal:
        return cells.get(coordinate, Decimal("0"))

    cells["J19"] = _money(sum((value(c) for c in (
        "J17", "E26", "M10", "P9", "P10", "P12", "P14", "P15", "P16",
        "P17", "P18", "P21", "P22", "P23", "P20", "M25", "M11", "P24",
    )), Decimal("0")))
    cells["M20"] = _money(
        value("M13") + value("M15") + value("M16") + value("M17")
        - value("M23") - value("M22") + value("AJ12") + value("M14")
        - value("M21") - value("M24")
    )
    cells["J22"] = _money(value("M19") + value("M20") + value("P11") + value("M26"))
    cells["J25"] = _money(value("J19") - value("J22"))

    unresolved = sorted(set(missing_sources or []))
    if unresolved:
        reconciliation_status = "INCOMPLETE"
    elif cells["J25"] == Decimal("0.00"):
        reconciliation_status = "BALANCED"
    else:
        reconciliation_status = "UNBALANCED"

    return {
        "formula_version": FORMULA_VERSION,
        "fields": {coordinate: decimal_string(number) for coordinate, number in inputs.items()},
        "cells": {coordinate: decimal_string(number) for coordinate, number in cells.items()},
        "computed": {
            "total_coins": decimal_string(cells["E26"]),
            "total_banknotes": decimal_string(cells["J17"]),
            "cash_total": decimal_string(cells["J19"]),
            "amount_to_deposit": decimal_string(cells["M20"]),
            "expected_total": decimal_string(cells["J22"]),
            "difference": decimal_string(cells["J25"]),
        },
        "status": reconciliation_status,
        "missing_sources": unresolved,
    }
