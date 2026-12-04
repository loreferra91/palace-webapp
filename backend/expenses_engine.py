from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Iterable


CENT = Decimal("0.01")
EXPENSES_FORMULA_VERSION = "expenses-fiches-excel-2026-v1"
EXPENSE_DIRECTIONS = frozenset({"OUTFLOW", "INFLOW"})
CHIPS_MOVEMENT_TYPES = frozenset({"BALANCE", "REIMBURSEMENT"})
EXPENSE_CATEGORIES = frozenset({
    "REAL_EXPENSE",
    "ADVANCE",
    "RETURN",
    "INTERNAL_TRANSFER",
    "ADJUSTMENT",
})


def _decimal(value: Any, *, field: str) -> Decimal:
    if isinstance(value, bool) or value in (None, ""):
        raise ValueError(f"{field}: importo obbligatorio")
    try:
        number = Decimal(str(value).strip().replace(",", "."))
    except (InvalidOperation, AttributeError) as exc:
        raise ValueError(f"{field}: valore numerico non valido") from exc
    if not number.is_finite():
        raise ValueError(f"{field}: valore non finito non ammesso")
    number = number.quantize(CENT, rounding=ROUND_HALF_UP)
    if number <= 0:
        raise ValueError(f"{field}: l'importo deve essere maggiore di zero")
    return number


def _money(value: Decimal) -> str:
    return format(value.quantize(CENT, rounding=ROUND_HALF_UP), ".2f")


def calculate_expense_entry(raw_payload: dict[str, Any]) -> dict[str, Any]:
    direction = str(raw_payload.get("direction", "")).strip().upper()
    if direction not in EXPENSE_DIRECTIONS:
        raise ValueError("direction: usare OUTFLOW o INFLOW")
    category = str(raw_payload.get("category", "")).strip().upper()
    if category not in EXPENSE_CATEGORIES:
        raise ValueError(f"category: usare una categoria prevista ({', '.join(sorted(EXPENSE_CATEGORIES))})")
    description = str(raw_payload.get("description", "")).strip()
    operator = str(raw_payload.get("operator", "")).strip()
    if not description:
        raise ValueError("description: descrizione obbligatoria")
    if not operator:
        raise ValueError("operator: operatore obbligatorio")
    amount = _decimal(raw_payload.get("amount"), field="amount")
    outflow = amount if direction == "OUTFLOW" else Decimal("0.00")
    inflow = amount if direction == "INFLOW" else Decimal("0.00")
    signed_amount = inflow - outflow
    return {
        "expenses_formula_version": EXPENSES_FORMULA_VERSION,
        "record_kind": "EXPENSE_ENTRY",
        "raw_input": {
            "direction": direction,
            "category": category,
            "amount": _money(amount),
            "description": description,
            "cash_account": str(raw_payload.get("cash_account", "cassa_principale")).strip() or "cassa_principale",
            "document": str(raw_payload.get("document", "")).strip(),
            "operator": operator,
            "notes": str(raw_payload.get("notes", "")).strip(),
        },
        "excel_cells": {"C": _money(outflow), "D": _money(inflow)},
        "computed": {
            "outflow": _money(outflow),
            "inflow": _money(inflow),
            "net_expenses": _money(outflow - inflow),
            "signed_amount": _money(signed_amount),
        },
        "status": "CONFIRMED",
        "missing_sources": [],
    }


def calculate_chips_movement(raw_payload: dict[str, Any]) -> dict[str, Any]:
    movement_type = str(raw_payload.get("movement_type", "")).strip().upper()
    if movement_type not in CHIPS_MOVEMENT_TYPES:
        raise ValueError("movement_type: usare BALANCE o REIMBURSEMENT")
    operator = str(raw_payload.get("operator", "")).strip()
    if not operator:
        raise ValueError("operator: operatore obbligatorio")
    amount = _decimal(raw_payload.get("amount"), field="amount")
    return {
        "expenses_formula_version": EXPENSES_FORMULA_VERSION,
        "record_kind": "CHIPS_MOVEMENT",
        "raw_input": {
            "movement_type": movement_type,
            "amount": _money(amount),
            "description": str(raw_payload.get("description", "")).strip(),
            "source_ref": str(raw_payload.get("source_ref", raw_payload.get("document", ""))).strip(),
            "operator": operator,
            "notes": str(raw_payload.get("notes", "")).strip(),
        },
        "excel_cells": {
            "B2": _money(amount) if movement_type == "BALANCE" else "0.00",
            "C2": _money(amount) if movement_type == "REIMBURSEMENT" else "0.00",
        },
        "computed": {
            "balance_observation": _money(amount) if movement_type == "BALANCE" else "0.00",
            "reimbursement": _money(amount) if movement_type == "REIMBURSEMENT" else "0.00",
        },
        "status": "CONFIRMED",
        "missing_sources": [],
    }


def summarize_expenses(rows: Iterable[dict[str, Any]]) -> dict[str, Any]:
    outflows = Decimal("0.00")
    inflows = Decimal("0.00")
    reimbursements = Decimal("0.00")
    latest_balance: Decimal | None = None
    latest_balance_day: str | None = None
    missing: list[str] = []
    count = 0
    for row in rows:
        count += 1
        day = str(row.get("day", ""))
        payload = row.get("payload")
        if not isinstance(payload, dict) or payload.get("expenses_formula_version") != EXPENSES_FORMULA_VERSION:
            missing.append(f"{day or 'data sconosciuta'}: registrazione Spese/Fiches non convalidata")
            continue
        try:
            kind = payload.get("record_kind")
            if kind == "EXPENSE_ENTRY":
                computed = payload.get("computed") or {}
                outflows += Decimal(str(computed.get("outflow", "0")))
                inflows += Decimal(str(computed.get("inflow", "0")))
            elif kind == "CHIPS_MOVEMENT":
                raw = payload.get("raw_input") or {}
                amount = Decimal(str(raw.get("amount", "0")))
                if raw.get("movement_type") == "BALANCE":
                    latest_balance = amount
                    latest_balance_day = day
                elif raw.get("movement_type") == "REIMBURSEMENT":
                    reimbursements += amount
                else:
                    raise ValueError
            else:
                raise ValueError
        except (InvalidOperation, TypeError, ValueError):
            missing.append(f"{day or 'data sconosciuta'}: registrazione Spese/Fiches non valida")

    trusted = not missing
    net_expenses = outflows - inflows
    chips_balance = latest_balance - reimbursements if latest_balance is not None else None
    cash_cells: dict[str, str] = {}
    if trusted:
        cash_cells["M22"] = _money(net_expenses)
        if chips_balance is not None:
            cash_cells["M21"] = _money(chips_balance)
    missing_sources = list(dict.fromkeys(missing))
    if latest_balance is None:
        missing_sources.append("M21: saldo fiches B2 non registrato")
    return {
        "expenses_formula_version": EXPENSES_FORMULA_VERSION,
        "record_count": count,
        "totals": {
            "outflows": _money(outflows) if trusted else None,
            "inflows": _money(inflows) if trusted else None,
            "net_expenses": _money(net_expenses) if trusted else None,
            "fiches_balance_observation": _money(latest_balance) if trusted and latest_balance is not None else None,
            "fiches_reimbursements": _money(reimbursements) if trusted else None,
            "net_fiches": _money(chips_balance) if trusted and chips_balance is not None else None,
        },
        "excel_totals": {
            "C384": _money(outflows),
            "D384": _money(inflows),
        } if trusted else {},
        "cash_cells": cash_cells,
        "latest_balance_day": latest_balance_day,
        "status": "COMPLETE" if trusted and latest_balance is not None else "INCOMPLETE",
        "missing_sources": missing_sources,
    }


def manifest() -> dict[str, Any]:
    return {
        "formula_version": EXPENSES_FORMULA_VERSION,
        "expense_directions": sorted(EXPENSE_DIRECTIONS),
        "chips_movement_types": sorted(CHIPS_MOVEMENT_TYPES),
        "expense_categories": sorted(EXPENSE_CATEGORIES),
        "formulas": {
            "daily.C": "=SUM(importi OUTFLOW del giorno)",
            "daily.D": "=SUM(importi INFLOW del giorno)",
            "C384": "=SUM(C6:C383)",
            "D384": "=SUM(D6:D383)",
            "CONTA CASSA.M21": "='SPESE $ FICHES'!B2-'SPESE $ FICHES'!C2",
            "CONTA CASSA.M22": "='SPESE $ FICHES'!C384-'SPESE $ FICHES'!D384",
        },
    }
