from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
SPIELO_BET_MULTIPLIER = Decimal("2.3")
VLT_FORMULA_VERSION = "vlt-excel-2026-v1"
BI_AFTER_BILL_BOOTSTRAP_DATES = frozenset({
    "2025-12-23", "2025-12-24", "2025-12-25", "2025-12-26",
})

PROVIDER_FIELDS = {
    "novomatic": {
        "before": ("bill_in", "total_payout", "bet"),
        "after": ("bill_in", "total_payout", "bet"),
    },
    "spielo": {
        "before": ("incasso_den", "paga"),
        "after": ("incasso_den", "paga"),
    },
    "inspired": {
        "before": ("banconote_in", "biglietti_riscossi", "bet"),
        "after": ("banconote_in", "biglietti_riscossi", "bet"),
    },
    "wmg": {
        "before": ("note_in", "total_paid", "total_bet"),
        "after": ("note_in", "total_paid", "total_bet"),
    },
    "ares": {
        "before": ("bill_in", "redeemed_tickets", "total_bet"),
        "after": ("bill_in", "redeemed_tickets", "total_bet"),
    },
}


def _decimal(value: Any, *, field: str, allow_negative: bool = False) -> Decimal:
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
    if number < 0 and not allow_negative:
        raise ValueError(f"{field}: il contatore non può essere negativo")
    return number


def _money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def _string(value: Decimal) -> str:
    return format(_money(value), "f")


def _normalized_providers(raw: Any) -> tuple[dict[str, Any], dict[tuple[str, str, str], Decimal]]:
    if not isinstance(raw, dict):
        raise ValueError("providers: deve essere un oggetto")
    unknown_providers = sorted(set(raw) - set(PROVIDER_FIELDS))
    if unknown_providers:
        raise ValueError(f"Provider VLT non riconosciuti: {', '.join(unknown_providers)}")

    values: dict[tuple[str, str, str], Decimal] = {}
    normalized: dict[str, Any] = {}
    for provider, periods in PROVIDER_FIELDS.items():
        provider_raw = raw.get(provider, {})
        if not isinstance(provider_raw, dict):
            raise ValueError(f"providers.{provider}: deve essere un oggetto")
        unknown_periods = sorted(set(provider_raw) - {"before", "after", "label", "bet_multiplier"})
        if unknown_periods:
            raise ValueError(f"providers.{provider}: sezioni non riconosciute: {', '.join(unknown_periods)}")
        normalized[provider] = {}
        for period, allowed_fields in periods.items():
            period_raw = provider_raw.get(period, {})
            if not isinstance(period_raw, dict):
                raise ValueError(f"providers.{provider}.{period}: deve essere un oggetto")
            unknown_fields = sorted(set(period_raw) - set(allowed_fields) - {"cutoff", "bet"})
            if unknown_fields:
                raise ValueError(
                    f"providers.{provider}.{period}: campi non riconosciuti: {', '.join(unknown_fields)}"
                )
            normalized[provider][period] = {}
            for field in allowed_fields:
                path = f"providers.{provider}.{period}.{field}"
                number = _decimal(period_raw.get(field), field=path)
                values[(provider, period, field)] = number
                normalized[provider][period][field] = _string(number)

            if provider == "spielo":
                bet = values[(provider, period, "incasso_den")] * SPIELO_BET_MULTIPLIER
                values[(provider, period, "bet")] = bet
                normalized[provider][period]["bet"] = _string(bet)

            normalized[provider][period]["cutoff"] = (
                "00:00" if provider in {"inspired", "ares"} else "02:00"
            )
    normalized["ares"]["label"] = "ARES/NEXT"
    normalized["spielo"]["bet_multiplier"] = format(SPIELO_BET_MULTIPLIER, "f")
    return normalized, values


def calculate_vlt(
    payload: dict[str, Any],
    previous_after: dict[str, Any] | None = None,
    *,
    operational_day: str | None = None,
) -> dict[str, Any]:
    """Reproduce VLT AL:AV/BI using Decimal values and the prior day's AS balance."""
    providers, value = _normalized_providers(payload.get("providers", {}))

    before_bill = sum((
        value[("novomatic", "before", "bill_in")],
        value[("spielo", "before", "incasso_den")],
        value[("inspired", "before", "banconote_in")],
        value[("wmg", "before", "note_in")],
        value[("ares", "before", "bill_in")],
    ), Decimal("0"))
    before_paid = sum((
        value[("novomatic", "before", "total_payout")],
        value[("spielo", "before", "paga")],
        value[("inspired", "before", "biglietti_riscossi")],
        value[("wmg", "before", "total_paid")],
        value[("ares", "before", "redeemed_tickets")],
    ), Decimal("0"))
    before_bet = sum((
        value[("novomatic", "before", "bet")],
        value[("spielo", "before", "bet")],
        value[("inspired", "before", "bet")],
        value[("wmg", "before", "total_bet")],
        value[("ares", "before", "total_bet")],
    ), Decimal("0"))
    after_bill = sum((
        value[("novomatic", "after", "bill_in")],
        value[("spielo", "after", "incasso_den")],
        value[("inspired", "after", "banconote_in")],
        value[("wmg", "after", "note_in")],
        value[("ares", "after", "bill_in")],
    ), Decimal("0"))
    after_paid = sum((
        value[("novomatic", "after", "total_payout")],
        value[("spielo", "after", "paga")],
        value[("inspired", "after", "biglietti_riscossi")],
        value[("wmg", "after", "total_paid")],
        value[("ares", "after", "redeemed_tickets")],
    ), Decimal("0"))
    after_bet = sum((
        value[("novomatic", "after", "bet")],
        value[("spielo", "after", "bet")],
        value[("inspired", "after", "bet")],
        value[("wmg", "after", "total_bet")],
        value[("ares", "after", "total_bet")],
    ), Decimal("0"))

    before = {"bill_in": _money(before_bill), "paid": _money(before_paid), "bet": _money(before_bet)}
    after = {"bill_in": _money(after_bill), "paid": _money(after_paid), "bet": _money(after_bet)}
    bill_ticket_before = _money(before["bill_in"] - before["paid"])
    bill_ticket_after = _money(after["bill_in"] - after["paid"])

    missing_sources: list[str] = []
    netwin: Decimal | None = None
    previous_balance: Decimal | None = None
    if previous_after is None:
        missing_sources.append("VLT!AS giorno operativo precedente")
    else:
        previous_balance = _decimal(
            previous_after.get("bill_ticket_after"),
            field="previous_day_after.bill_ticket_after",
            allow_negative=True,
        )
        netwin = _money(bill_ticket_before - previous_balance + bill_ticket_after)

    computed: dict[str, Any] = {
        "total_before": {key: _string(number) for key, number in before.items()},
        "total_after": {key: _string(number) for key, number in after.items()},
        "bill_ticket_before": _string(bill_ticket_before),
        "bill_ticket_after": _string(bill_ticket_after),
        "netwin": _string(netwin) if netwin is not None else None,
        "total_for_esattore": _string(bill_ticket_before),
        "total_inserted": _string(before["bill_in"] + after["bill_in"]),
        "total_paid": _string(before["paid"] + after["paid"]),
        "total_bet": _string(before["bet"] + after["bet"]),
    }
    # The workbook has a four-day historical bootstrap where BI7:BI10 links
    # to AO instead of AS. From BI11 onward, including all 2026 rows, BI=AS.
    bi_value = after["bill_in"] if operational_day in BI_AFTER_BILL_BOOTSTRAP_DATES else bill_ticket_after
    return {
        "vlt_formula_version": VLT_FORMULA_VERSION,
        "excel_cells": {
            "AL": computed["total_before"]["bill_in"],
            "AM": computed["total_before"]["paid"],
            "AN": computed["total_before"]["bet"],
            "AO": computed["total_after"]["bill_in"],
            "AP": computed["total_after"]["paid"],
            "AQ": computed["total_after"]["bet"],
            "AR": computed["bill_ticket_before"],
            "AS": computed["bill_ticket_after"],
            "AU": computed["netwin"],
            "AV": computed["total_for_esattore"],
            "BI": _string(bi_value),
        },
        "providers": providers,
        "computed": computed,
        "previous_day_after": {
            "bill_ticket_after": _string(previous_balance) if previous_balance is not None else None,
        },
        "status": "COMPLETE" if not missing_sources else "INCOMPLETE",
        "missing_sources": missing_sources,
    }
