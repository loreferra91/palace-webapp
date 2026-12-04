from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
BAR_POS_FORMULA_VERSION = "bar-pos-excel-2026-v1"

RAW_MONEY_FIELDS = (
    "bar_venduto",
    "bar_omaggio",
    "bar_versamento",
    "bar_pos",
    "pos2_prima_00",
    "pos3_prima_00",
    "pos4_prima_00",
    "pos4_dopo_00",
    "sigarette_venduto",
    "sigarette_versamento",
    "distributore_venduto",
    "distributore_scontrini_resto",
    "distributore_prelievo",
    "distributore_pos",
)

CUMULATIVE_KEYS = (
    "bar_venduto",
    "bar_versamento",
    "bar_pos",
    "sigarette_venduto",
    "sigarette_versamento",
    "distributore_scontrini_resto",
    "distributore_prelievo",
)


def _decimal(value: Any, *, field: str) -> Decimal:
    if value in (None, ""):
        return Decimal("0")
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
    return {
        **{key: "0.00" for key in CUMULATIVE_KEYS},
        "pos_total_per_shift": "0.00",
        "pos_total_for_esattore": "0.00",
    }


def add_to_cumulative(cumulative: dict[str, Any] | None, raw: dict[str, Any]) -> dict[str, str]:
    base = cumulative or {}
    return {
        key: _money(_decimal(base.get(key), field=f"cumulative.{key}") + _decimal(raw.get(key), field=key))
        for key in CUMULATIVE_KEYS
    } | {
        "pos_total_per_shift": _money(_decimal(base.get("pos_total_per_shift"), field="cumulative.pos_total_per_shift")),
        "pos_total_for_esattore": _money(_decimal(base.get("pos_total_for_esattore"), field="cumulative.pos_total_for_esattore")),
    }


def calculate_bar_pos(
    raw_payload: dict[str, Any],
    *,
    previous_pos4_after: Any | None,
    prior_cumulative: dict[str, Any] | None = None,
    cumulative_is_trusted: bool = True,
) -> dict[str, Any]:
    """Reproduce the BAR/POS/SIGARETTE and DISTRIBUTORE Excel contracts.

    The current row uses M = I+J+K+L and N = I+J+K+L(previous row).
    Conta Cassa reads cumulative row 384 balances, so those totals are derived
    from the latest immutable snapshot for every earlier operational day plus
    the submitted current row.
    """

    raw = {key: _decimal(raw_payload.get(key), field=key) for key in RAW_MONEY_FIELDS}
    previous = None if previous_pos4_after is None else _decimal(previous_pos4_after, field="previous_pos4_dopo_00")

    total_per_shift = raw["pos2_prima_00"] + raw["pos3_prima_00"] + raw["pos4_prima_00"] + raw["pos4_dopo_00"]
    total_for_esattore = None
    if previous is not None:
        total_for_esattore = raw["pos2_prima_00"] + raw["pos3_prima_00"] + raw["pos4_prima_00"] + previous

    cumulative = add_to_cumulative(prior_cumulative, raw)
    cumulative["pos_total_per_shift"] = _money(
        _decimal(cumulative.get("pos_total_per_shift"), field="cumulative.pos_total_per_shift") + total_per_shift
    )
    if total_for_esattore is not None:
        cumulative["pos_total_for_esattore"] = _money(
            _decimal(cumulative.get("pos_total_for_esattore"), field="cumulative.pos_total_for_esattore") + total_for_esattore
        )
    cumulative_decimals = {key: _decimal(value, field=f"cumulative.{key}") for key, value in cumulative.items()}
    bar_balance = cumulative_decimals["bar_venduto"] - cumulative_decimals["bar_versamento"] - cumulative_decimals["bar_pos"]
    cigarette_balance = (
        cumulative_decimals["sigarette_venduto"]
        - cumulative_decimals["sigarette_versamento"]
        + cumulative_decimals["distributore_prelievo"]
        - cumulative_decimals["distributore_scontrini_resto"]
    )

    missing_sources: list[str] = []
    if previous is None:
        missing_sources.append("BAR - POS - SIGARETTE!L giorno operativo precedente")
    if not cumulative_is_trusted:
        missing_sources.append("storico BAR/POS precedente non convalidato")

    cash_cells = {}
    if cumulative_is_trusted:
        cash_cells = {"M14": _money(cigarette_balance), "M15": _money(bar_balance)}

    return {
        "raw_inputs": {key: _money(value) for key, value in raw.items()},
        "computed": {
            "total_per_shift": _money(total_per_shift),
            "total_for_esattore": None if total_for_esattore is None else _money(total_for_esattore),
            "total_versamenti": _money(raw["bar_versamento"] + raw["sigarette_versamento"]),
            "bar_balance": _money(bar_balance),
            "cigarette_balance": _money(cigarette_balance),
        },
        "excel_cells": {
            "C": _money(raw["bar_venduto"]),
            "D": _money(raw["bar_omaggio"]),
            "E": _money(raw["bar_versamento"]),
            "F": _money(raw["bar_pos"]),
            "I": _money(raw["pos2_prima_00"]),
            "J": _money(raw["pos3_prima_00"]),
            "K": _money(raw["pos4_prima_00"]),
            "L": _money(raw["pos4_dopo_00"]),
            "M": _money(total_per_shift),
            "N": None if total_for_esattore is None else _money(total_for_esattore),
            "Q": _money(raw["sigarette_venduto"]),
            "R": _money(raw["sigarette_versamento"]),
        },
        "excel_totals": {
            "C384": cumulative["bar_venduto"],
            "E384": cumulative["bar_versamento"],
            "F384": cumulative["bar_pos"],
            "Q384": cumulative["sigarette_venduto"],
            "R384": cumulative["sigarette_versamento"],
            "M384": cumulative["pos_total_per_shift"],
            "N384": cumulative["pos_total_for_esattore"],
            "DISTRIBUTORE_D384": cumulative["distributore_scontrini_resto"],
            "DISTRIBUTORE_E384": cumulative["distributore_prelievo"],
            "DISTRIBUTORE_J3": _money(
                cumulative_decimals["distributore_prelievo"] - cumulative_decimals["distributore_scontrini_resto"]
            ),
        },
        "cumulative": cumulative,
        "previous_day_after": {"pos4_dopo_00": None if previous is None else _money(previous)},
        "cash_cells": cash_cells,
        "esattore_cells": {
            "POS": None if total_for_esattore is None else _money(total_for_esattore),
            "POS_TOTAL": cumulative["pos_total_for_esattore"],
        },
        "status": "COMPLETE" if not missing_sources else "INCOMPLETE",
        "missing_sources": missing_sources,
        "bar_pos_formula_version": BAR_POS_FORMULA_VERSION,
    }


def manifest() -> dict[str, Any]:
    return {
        "formula_version": BAR_POS_FORMULA_VERSION,
        "raw_money_fields": list(RAW_MONEY_FIELDS),
        "formulas": {
            "M": "=I(current)+J(current)+K(current)+L(current)",
            "N": "=I(current)+J(current)+K(current)+L(previous operational day)",
            "M14": "=Q384-R384+DISTRIBUTORE SIGA!J3",
            "M15": "=C384-E384-F384",
            "DISTRIBUTORE SIGA!J3": "=E4-D4",
        },
    }
