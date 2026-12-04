from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
REFILL_FORMULA_VERSION = "refill-excel-2026-v1"
OPERATION_TYPES = frozenset({"ISSUED", "RECEIVED"})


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
    number = number.quantize(CENT, rounding=ROUND_HALF_UP)
    if number < 0:
        raise ValueError(f"{field}: l'importo non può essere negativo")
    return number


def _money(value: Decimal) -> str:
    return format(value.quantize(CENT, rounding=ROUND_HALF_UP), ".2f")


def empty_cumulative() -> dict[str, str]:
    return {"issued": "0.00", "received": "0.00"}


def add_to_cumulative(cumulative: dict[str, Any] | None, raw_totals: dict[str, Any]) -> dict[str, str]:
    base = cumulative or {}
    return {
        "issued": _money(
            _decimal(base.get("issued"), field="cumulative.issued")
            + _decimal(raw_totals.get("issued"), field="totals.issued")
        ),
        "received": _money(
            _decimal(base.get("received"), field="cumulative.received")
            + _decimal(raw_totals.get("received"), field="totals.received")
        ),
    }


def calculate_refill(
    raw_payload: dict[str, Any],
    *,
    prior_cumulative: dict[str, Any] | None = None,
    cumulative_is_trusted: bool = True,
) -> dict[str, Any]:
    """Reproduce REFILL columns D:F and row 384 without the Excel ten-entry limit.

    Each operation maps to one Excel refill block. ISSUED amounts feed FATTI (D),
    RECEIVED amounts feed RICEVUTI (E), and F is always D-E.
    """

    operations_input = raw_payload.get("operations", [])
    if not isinstance(operations_input, list):
        raise ValueError("operations: deve essere una lista")
    if not operations_input:
        raise ValueError("operations: inserire almeno un movimento")

    operations: list[dict[str, str]] = []
    issued = Decimal("0.00")
    received = Decimal("0.00")
    for index, item in enumerate(operations_input):
        if not isinstance(item, dict):
            raise ValueError(f"operations[{index}]: movimento non valido")
        operation_type = str(item.get("type", "")).strip().upper()
        if operation_type not in OPERATION_TYPES:
            raise ValueError(f"operations[{index}].type: usare ISSUED o RECEIVED")
        machine_code = str(item.get("machine_code", "")).strip()
        operator = str(item.get("operator", "")).strip()
        if not machine_code:
            raise ValueError(f"operations[{index}].machine_code: codice macchina obbligatorio")
        if not operator:
            raise ValueError(f"operations[{index}].operator: operatore obbligatorio")
        amount = _decimal(item.get("amount"), field=f"operations[{index}].amount")
        if amount == 0:
            raise ValueError(f"operations[{index}].amount: l'importo deve essere maggiore di zero")
        if operation_type == "ISSUED":
            issued += amount
        else:
            received += amount
        operations.append(
            {
                "type": operation_type,
                "machine_code": machine_code,
                "operator": operator,
                "amount": _money(amount),
                "reason": str(item.get("reason", "")).strip(),
            }
        )

    daily_balance = issued - received
    cumulative = add_to_cumulative(prior_cumulative, {"issued": issued, "received": received})
    cumulative_issued = _decimal(cumulative["issued"], field="cumulative.issued")
    cumulative_received = _decimal(cumulative["received"], field="cumulative.received")
    cumulative_balance = cumulative_issued - cumulative_received

    missing_sources: list[str] = []
    if not cumulative_is_trusted:
        missing_sources.append("storico REFILL precedente non convalidato")

    trusted_totals = {
        "D384": cumulative["issued"],
        "E384": cumulative["received"],
        "F384": _money(cumulative_balance),
    } if cumulative_is_trusted else {}
    trusted_cumulative = cumulative if cumulative_is_trusted else {}

    return {
        "refill_formula_version": REFILL_FORMULA_VERSION,
        "raw_inputs": {"operations": operations},
        "raw_totals": {"issued": _money(issued), "received": _money(received)},
        "computed": {
            "daily_balance": _money(daily_balance),
            "cumulative_balance": _money(cumulative_balance) if cumulative_is_trusted else None,
            "operation_count": len(operations),
        },
        "excel_cells": {"D": _money(issued), "E": _money(received), "F": _money(daily_balance)},
        "excel_totals": trusted_totals,
        "cumulative": trusted_cumulative,
        "cash_cells": {"M23": _money(cumulative_balance)} if cumulative_is_trusted else {},
        "status": "COMPLETE" if cumulative_is_trusted else "INCOMPLETE",
        "missing_sources": missing_sources,
    }


def manifest() -> dict[str, Any]:
    return {
        "formula_version": REFILL_FORMULA_VERSION,
        "operation_types": sorted(OPERATION_TYPES),
        "formulas": {
            "D": "=SUM(importi ISSUED del giorno)",
            "E": "=SUM(importi RECEIVED del giorno)",
            "F": "=D-E",
            "D384": "=SUM(D6:D383)",
            "E384": "=SUM(E6:E383)",
            "F384": "=SUM(F6:F383)",
            "CONTA CASSA.M23": "=REFILL!F384",
        },
        "notes": {"operations": "Nessun limite numerico applicativo ai movimenti giornalieri"},
    }
