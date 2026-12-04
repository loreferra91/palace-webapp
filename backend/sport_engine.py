from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
SPORT_FORMULA_VERSION = "sport-vr-ippica-operational-2026-v2"
SPORT_REPORT_COMPATIBLE_VERSIONS = frozenset({
    "sport-vr-ippica-excel-2026-v1",
    SPORT_FORMULA_VERSION,
})

PRODUCTS = ("sport", "virtual", "ippica")
MONEY_FIELDS = tuple(
    f"{product}_{field}"
    for product in PRODUCTS
    for field in ("net", "voided", "paid")
) + ("operator_previous", "operator_current")


def _decimal(value: Any, *, field: str) -> Decimal:
    if value in (None, ""):
        return Decimal("0.00")
    if isinstance(value, bool):
        raise ValueError(f"{field}: valore booleano non ammesso")
    try:
        number = Decimal(str(value).strip().replace(",", "."))
    except (InvalidOperation, AttributeError) as exc:
        raise ValueError(f"{field}: valore numerico non valido") from exc
    if not number.is_finite():
        raise ValueError(f"{field}: valore non finito non ammesso")
    return number.quantize(CENT, rounding=ROUND_HALF_UP)


def _required_decimal(value: Any, *, field: str) -> Decimal | None:
    if value in (None, ""):
        return None
    return _decimal(value, field=field)


def _money(value: Decimal | None) -> str | None:
    return None if value is None else format(value.quantize(CENT, rounding=ROUND_HALF_UP), ".2f")


def calculate_sport(
    raw_payload: dict[str, Any],
    *,
    previous_operator_current: Any = None,
) -> dict[str, Any]:
    """Reproduce the approved daily SPORT-VR-IPPICA workflow.

    F is the accounting daily amount and feeds Esattore. I:W and AA remain
    informational. Voided amounts are retained for historical compatibility
    but do not participate in AA.
    """

    raw = {field: _decimal(raw_payload.get(field), field=field) for field in MONEY_FIELDS}
    reported = _required_decimal(raw_payload.get("reported_balance"), field="reported_balance")
    previous_current = _required_decimal(previous_operator_current, field="previous_operator_current")

    product_totals: dict[str, Decimal] = {}
    for product in PRODUCTS:
        product_totals[product] = raw[f"{product}_net"] - raw[f"{product}_paid"]

    calculated_balance = sum(product_totals.values(), Decimal("0.00"))
    voided_total = sum((raw[f"{product}_voided"] for product in PRODUCTS), Decimal("0.00"))
    operator_balance = None
    if previous_current is not None:
        operator_balance = raw["operator_previous"] - previous_current + raw["operator_current"]

    delta = None if reported is None else calculated_balance - reported
    if operator_balance is None:
        status = "INCOMPLETE"
        check = "DATO CONTABILE MANCANTE"
        missing = ["F: manca E della giornata precedente"]
    else:
        status = "COMPLETE"
        check = "DISPONIBILE PER ESATTORE"
        missing = []

    excel_cells = {
        "D": _money(raw["operator_previous"]),
        "E": _money(raw["operator_current"]),
        "F": _money(operator_balance),
        "I": _money(raw["sport_net"]),
        "J": _money(raw["sport_voided"]),
        "K": _money(raw["sport_paid"]),
        "L": _money(reported),
        "O": _money(raw["virtual_net"]),
        "P": _money(raw["virtual_voided"]),
        "Q": _money(raw["virtual_paid"]),
        "U": _money(raw["ippica_net"]),
        "V": _money(raw["ippica_voided"]),
        "W": _money(raw["ippica_paid"]),
        "AA": _money(calculated_balance),
        "AJ": check,
    }

    esattore_cells: dict[str, str] = {}
    if operator_balance is not None:
        esattore_cells["SPORT"] = _money(operator_balance) or "0.00"

    result = {
        "sport_formula_version": SPORT_FORMULA_VERSION,
        "raw_inputs": {field: _money(value) for field, value in raw.items()} | {
            "reported_balance": _money(reported),
        },
        "previous_operator_current": _money(previous_current),
        "excel_cells": excel_cells,
        "computed": {
            "sport_balance": _money(product_totals["sport"]),
            "virtual_balance": _money(product_totals["virtual"]),
            "ippica_balance": _money(product_totals["ippica"]),
            "virtual_ippica_balance": _money(product_totals["virtual"] + product_totals["ippica"]),
            "calculated_balance": _money(calculated_balance),
            "reported_balance": _money(reported),
            "delta": _money(delta),
            "voided_total": _money(voided_total),
            "operator_balance": _money(operator_balance),
            "balance_for_esattore": _money(operator_balance),
        },
        "reconciliation": {
            "expected": _money(calculated_balance),
            "actual": _money(reported),
            "delta": _money(delta),
            "check": check,
        },
        "esattore_cells": esattore_cells,
        "status": status,
        "missing_sources": missing,
    }
    if raw_payload.get("preserve_missing_products"):
        missing_products = [key for key in MONEY_FIELDS if key not in ("operator_previous", "operator_current") and raw_payload.get(key) in (None, "")]
        for key in missing_products:
            result["raw_inputs"][key] = None
        for product, columns in zip(PRODUCTS, ("IJK", "OPQ", "UVW")):
            for suffix, column in zip(("net", "voided", "paid"), columns):
                if f"{product}_{suffix}" in missing_products:
                    result["excel_cells"][column] = None
            if any(f"{product}_{suffix}" in missing_products for suffix in ("net", "paid")):
                result["computed"][f"{product}_balance"] = None
        if missing_products:
            result["excel_cells"]["AA"] = None
            result["computed"]["calculated_balance"] = None
            result["computed"]["virtual_ippica_balance"] = None
            result["computed"]["voided_total"] = None
            result["computed"]["delta"] = None
            result["reconciliation"] = {"expected": None, "actual": _money(reported), "delta": None, "check": "DATI PRODOTTO DA COMPLETARE"}
        result["missing_product_fields"] = missing_products
    return result


def manifest() -> dict[str, Any]:
    return {
        "formula_version": SPORT_FORMULA_VERSION,
        "products": list(PRODUCTS),
        "raw_money_fields": list(MONEY_FIELDS),
        "optional_legacy_fields": ["reported_balance"],
        "automatic_fields": ["F", "AA", "AJ"],
        "formulas": {
            "F": "=D-E precedente+E",
            "AA": "=I+O+U-K-Q-W",
            "AJ": "confronto informativo AA/L quando L è presente nello storico",
            "ESATTORE.J": "='SPORT-VR-IPPICA'!F (regola operativa approvata)",
        },
        "notes": {
            "voided": "J/P/V sono conservate ma non partecipano alla formula AA originale",
            "accounting": "F è il giornaliero contabile e alimenta Esattore",
            "informational": "I:W e AA restano informativi e non alimentano il versamento Sport",
            "reported_balance": "L è conservato soltanto negli snapshot storici che lo contengono",
        },
    }
