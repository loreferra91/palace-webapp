from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any


CENT = Decimal("0.01")
ESATTORE_FORMULA_VERSION = "esattore-excel-2026-v1"

RAW_MONEY_FIELDS = (
    "versa_bar",
    "refill_slot",
    "versa_online",
    "versato_vlt",
    "versato_sport",
    "varie",
    "bonifico_sport_1",
    "bonifico_sport_2",
    "bonifico_vlt_1",
    "bonifico_vlt_2",
)

TOTAL_KEYS = ("C384", "D384", "E384", "F384", "H384", "I384", "K384", "M384", "O384", "P384")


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


def _optional_decimal(value: Any, *, field: str) -> Decimal | None:
    if value in (None, ""):
        return None
    return _decimal(value, field=field)


def _money(value: Decimal | None) -> str | None:
    return None if value is None else format(value.quantize(CENT, rounding=ROUND_HALF_UP), ".2f")


def _dates(start: date, end: date) -> list[date]:
    return [start + timedelta(days=offset) for offset in range((end - start).days + 1)]


def settlement_windows(operational_day: str) -> dict[str, dict[str, Any] | None]:
    current = date.fromisoformat(operational_day)
    vlt: dict[str, Any] | None = None
    sport: dict[str, Any] | None = None
    if current.weekday() == 0:  # Monday: Thursday through Saturday.
        vlt = {"kind": "VLT", "from": current - timedelta(days=4), "to": current - timedelta(days=2)}
    elif current.weekday() == 3:  # Thursday: Sunday through Wednesday.
        vlt = {"kind": "VLT", "from": current - timedelta(days=4), "to": current - timedelta(days=1)}
    if current.weekday() == 1:  # Tuesday: prior Tuesday through Monday.
        sport = {"kind": "SPORT", "from": current - timedelta(days=7), "to": current - timedelta(days=1)}
    return {"vlt": vlt, "sport": sport}


def _period_amount(
    window: dict[str, Any] | None,
    rows: list[dict[str, Any]],
    *,
    stream: str,
    adjustment: Decimal,
    zero_if_first_zero: bool = False,
) -> tuple[Decimal | None, list[str]]:
    if window is None:
        return None, []
    indexed = {str(row.get("day")): row for row in rows}
    expected = _dates(window["from"], window["to"])
    if zero_if_first_zero and expected:
        first_key = expected[0].isoformat()
        first_row = indexed.get(first_key)
        if first_row is not None and first_row.get("balance") not in (None, ""):
            first_balance = _decimal(first_row.get("balance"), field=f"{stream}.{first_key}.balance")
            if first_balance == 0:
                return Decimal("0.00"), []
    missing: list[str] = []
    parsed: list[tuple[Decimal, Decimal]] = []
    for expected_day in expected:
        key = expected_day.isoformat()
        row = indexed.get(key)
        if row is None or row.get("balance") in (None, ""):
            missing.append(f"{stream}: sorgente giornaliera mancante {key}")
            continue
        parsed.append(
            (
                _decimal(row.get("balance"), field=f"{stream}.{key}.balance"),
                _decimal(row.get("bonifico"), field=f"{stream}.{key}.bonifico"),
            )
        )
    if missing:
        return None, missing
    return sum((balance + bonifico for balance, bonifico in parsed), adjustment), []


def calculate_esattore(
    raw_payload: dict[str, Any],
    *,
    operational_day: str,
    current_sources: dict[str, Any] | None = None,
    vlt_period_rows: list[dict[str, Any]] | None = None,
    sport_period_rows: list[dict[str, Any]] | None = None,
    prior_totals: dict[str, Any] | None = None,
    previous_settlements: dict[str, Any] | None = None,
    prior_stream_trust: dict[str, bool] | None = None,
) -> dict[str, Any]:
    """Reproduce the ESATTORE schedule and row-384 reconciliation.

    Only primitive payment/adjustment fields are accepted here. VLT, POS,
    Sport, period amounts, carries, totals and Conta Cassa cells are derived.
    """

    raw = {field: _decimal(raw_payload.get(field), field=field) for field in RAW_MONEY_FIELDS}
    sources = current_sources or {}
    c_vlt = _optional_decimal(sources.get("vlt"), field="sources.vlt")
    h_pos = _optional_decimal(sources.get("pos"), field="sources.pos")
    j_sport = _optional_decimal(sources.get("sport"), field="sources.sport")
    i_vlt = None if c_vlt is None or h_pos is None else c_vlt - h_pos

    missing: list[str] = []
    if c_vlt is None:
        missing.append("C: VLT!AV della giornata non disponibile")
    if h_pos is None:
        missing.append("H: BAR - POS - SIGARETTE!N della giornata non disponibile")
    if j_sport is None:
        missing.append("J: SPORT-VR-IPPICA!F della giornata non convalidato")

    windows = settlement_windows(operational_day)
    bonifico_vlt = raw["bonifico_vlt_1"] + raw["bonifico_vlt_2"]
    bonifico_sport = raw["bonifico_sport_1"] + raw["bonifico_sport_2"]
    k_due, vlt_missing = _period_amount(
        windows["vlt"],
        vlt_period_rows or [],
        stream="VLT",
        adjustment=raw["varie"],
    )
    m_due, sport_missing = _period_amount(
        windows["sport"],
        sport_period_rows or [],
        stream="SPORT",
        adjustment=raw["varie"],
        zero_if_first_zero=True,
    )
    missing.extend(vlt_missing)
    missing.extend(sport_missing)

    previous = previous_settlements or {}
    previous_k = _optional_decimal(previous.get("K"), field="previous_settlements.K")
    previous_m = _optional_decimal(previous.get("M"), field="previous_settlements.M")
    l_versa_vlt = None if k_due is None else k_due + (previous_k if previous_k is not None and previous_k < 0 else 0)
    n_versa_sport = None if m_due is None else m_due + (previous_m if previous_m is not None and previous_m < 0 else 0)

    base = {key: _decimal((prior_totals or {}).get(key), field=f"prior_totals.{key}") for key in TOTAL_KEYS}
    totals = {
        "C384": base["C384"] + (c_vlt or 0),
        "D384": base["D384"] + raw["versa_bar"],
        "E384": base["E384"] + raw["refill_slot"],
        "F384": base["F384"] + raw["versa_online"],
        "H384": base["H384"] + (h_pos or 0),
        "I384": base["I384"] + (i_vlt or 0),
        "K384": base["K384"] + (k_due or 0),
        "M384": base["M384"] + (m_due or 0),
        "O384": base["O384"] + raw["versato_vlt"],
        "P384": base["P384"] + raw["versato_sport"],
    }

    trust = prior_stream_trust or {"vlt": False, "sport": False}
    vlt_trusted = bool(trust.get("vlt")) and not vlt_missing
    sport_trusted = bool(trust.get("sport")) and not sport_missing
    w384 = totals["K384"] - totals["O384"] if vlt_trusted else None
    v384 = totals["M384"] - totals["P384"] if sport_trusted else None

    cash_cells: dict[str, str] = {}
    if w384 is not None:
        cash_cells["M13"] = _money(w384) or "0.00"
    if v384 is not None:
        cash_cells["M17"] = _money(v384) or "0.00"

    excel_cells = {
        "C": _money(c_vlt),
        "D": _money(raw["versa_bar"]),
        "E": _money(raw["refill_slot"]),
        "F": _money(raw["versa_online"]),
        "H": _money(h_pos),
        "I": _money(i_vlt),
        "J": _money(j_sport),
        "K": _money(k_due),
        "L": _money(l_versa_vlt),
        "M": _money(m_due),
        "N": _money(n_versa_sport),
        "O": _money(raw["versato_vlt"]),
        "P": _money(raw["versato_sport"]),
        "R": _money(raw["varie"]),
        "V": _money(raw["bonifico_sport_1"]),
        "W": _money(raw["bonifico_sport_2"]),
        "X": _money(raw["bonifico_vlt_1"]),
        "Y": _money(raw["bonifico_vlt_2"]),
        "Z": _money(bonifico_vlt),
        "AA": _money(bonifico_sport),
    }
    excel_totals = {key: _money(value) for key, value in totals.items()} | {
        "V384": _money(v384),
        "W384": _money(w384),
    }
    return {
        "esattore_formula_version": ESATTORE_FORMULA_VERSION,
        "raw_inputs": {key: _money(value) for key, value in raw.items()},
        "excel_cells": excel_cells,
        "excel_totals": excel_totals,
        "computed": {
            "saldo_vlt_giornaliero": _money(i_vlt),
            "dovuto_vlt_periodo": _money(k_due),
            "versa_vlt_con_carry": _money(l_versa_vlt),
            "dovuto_sport_periodo": _money(m_due),
            "versa_sport_con_carry": _money(n_versa_sport),
            "residuo_vlt": _money(w384),
            "residuo_sport": _money(v384),
            "versato_corrente": _money(raw["versato_vlt"] + raw["versato_sport"]),
        },
        "settlement_windows": {
            key: None if value is None else {**value, "from": value["from"].isoformat(), "to": value["to"].isoformat()}
            for key, value in windows.items()
        },
        "last_settlements": {
            "K": _money(k_due if k_due is not None else previous_k),
            "M": _money(m_due if m_due is not None else previous_m),
        },
        "stream_status": {
            "vlt": "COMPLETE" if vlt_trusted else "INCOMPLETE",
            "sport": "COMPLETE" if sport_trusted else "INCOMPLETE",
        },
        "cash_cells": cash_cells,
        "status": "COMPLETE" if not missing and vlt_trusted and sport_trusted else "INCOMPLETE",
        "missing_sources": list(dict.fromkeys(missing)),
    }


def manifest() -> dict[str, Any]:
    return {
        "formula_version": ESATTORE_FORMULA_VERSION,
        "raw_money_fields": list(RAW_MONEY_FIELDS),
        "automatic_fields": ["C", "H", "I", "J", "K", "L", "M", "N", "Z", "AA", "V384", "W384"],
        "formulas": {
            "I": "=C-H",
            "J": "Giornaliero contabile da SPORT-VR-IPPICA!F",
            "K": "Somma I del periodo VLT + bonifici VLT del periodo + R del giorno di regolazione",
            "L": "=IF(K precedente<0,K precedente+K corrente,K corrente)",
            "M": "Somma J dei sette giorni precedenti + bonifici Sport del periodo + R del giorno di regolazione",
            "N": "=IF(M precedente<0,M precedente+M corrente,M corrente)",
            "V384": "=M384-P384",
            "W384": "=K384-O384",
        },
        "schedule": {"vlt": ["monday", "thursday"], "sport": ["tuesday"]},
    }
