from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
FASTBET_FORMULA_VERSION = "fastbet-excel-2026-v1"

RAW_MONEY_FIELDS = ("ricarica", "prelievo", "versamento", "ticket_vlt_stampati")
CUMULATIVE_KEYS = RAW_MONEY_FIELDS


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


def _money(value: Decimal) -> str:
    return format(value.quantize(CENT, rounding=ROUND_HALF_UP), ".2f")


def empty_cumulative() -> dict[str, str]:
    return {key: "0.00" for key in CUMULATIVE_KEYS}


def add_to_cumulative(cumulative: dict[str, Any] | None, raw: dict[str, Any]) -> dict[str, str]:
    base = cumulative or {}
    return {
        key: _money(_decimal(base.get(key), field=f"cumulative.{key}") + _decimal(raw.get(key), field=key))
        for key in CUMULATIVE_KEYS
    }


def calculate_fastbet(
    raw_payload: dict[str, Any],
    *,
    prior_cumulative: dict[str, Any] | None = None,
    cumulative_is_trusted: bool = True,
) -> dict[str, Any]:
    """Reproduce FASTBET-TICKET STAMPATI columns C:F, H and J.

    H384 is cumulative: SUM(C-D)-SUM(F). Ticket VLT printed in J is
    tracked separately and does not participate in the Fastbet drawer balance.
    """

    raw = {key: _decimal(raw_payload.get(key), field=key) for key in RAW_MONEY_FIELDS}
    daily_difference = raw["ricarica"] - raw["prelievo"]
    daily_balance = daily_difference - raw["versamento"]

    cumulative = add_to_cumulative(prior_cumulative, raw)
    cumulative_decimals = {key: _decimal(value, field=f"cumulative.{key}") for key, value in cumulative.items()}
    total_difference = cumulative_decimals["ricarica"] - cumulative_decimals["prelievo"]
    total_versamenti_signed = -cumulative_decimals["versamento"]
    drawer_balance = total_difference + total_versamenti_signed

    missing_sources: list[str] = []
    if not cumulative_is_trusted:
        missing_sources.append("storico FASTBET-TICKET STAMPATI precedente non convalidato")

    cash_cells = {"M16": _money(drawer_balance)} if cumulative_is_trusted else {}
    return {
        "fastbet_formula_version": FASTBET_FORMULA_VERSION,
        "raw_inputs": {key: _money(value) for key, value in raw.items()},
        "computed": {
            "daily_difference": _money(daily_difference),
            "daily_balance": _money(daily_balance),
            "drawer_balance": _money(drawer_balance),
            "tickets_printed_total": cumulative["ticket_vlt_stampati"],
        },
        "excel_cells": {
            "C": _money(raw["ricarica"]),
            "D": _money(raw["prelievo"]),
            "E": _money(daily_difference),
            "F": _money(raw["versamento"]),
            "J": _money(raw["ticket_vlt_stampati"]),
        },
        "excel_totals": {
            "C384": cumulative["ricarica"],
            "D384": cumulative["prelievo"],
            "E384": _money(total_difference),
            "F384": _money(total_versamenti_signed),
            "H384": _money(drawer_balance),
            "J384": cumulative["ticket_vlt_stampati"],
        },
        "cumulative": cumulative,
        "cash_cells": cash_cells,
        "status": "COMPLETE" if cumulative_is_trusted else "INCOMPLETE",
        "missing_sources": missing_sources,
    }


def manifest() -> dict[str, Any]:
    return {
        "formula_version": FASTBET_FORMULA_VERSION,
        "raw_money_fields": list(RAW_MONEY_FIELDS),
        "formulas": {
            "E": "=C-D",
            "C384": "=SUM(C6:C383)",
            "D384": "=SUM(D6:D383)",
            "E384": "=SUM(E6:E383)",
            "F384": "=-SUM(F6:F383)",
            "H384": "=E384+F384",
            "J384": "=SUM(J6:J383)",
            "CONTA CASSA.M16": "='FASTBET-TICKET STAMPATI'!H384",
        },
        "notes": {
            "tickets": "J384 resta separato e non partecipa a H384",
        },
    }
