from decimal import Decimal

import pytest

from backend.expenses_engine import calculate_chips_movement, calculate_expense_entry, summarize_expenses


def test_expense_entry_maps_direction_and_rounds_half_up():
    result = calculate_expense_entry({
        "direction": "outflow",
        "category": "real_expense",
        "amount": "10.005",
        "description": "Acquisto",
        "operator": "Giulia",
    })
    assert result["record_kind"] == "EXPENSE_ENTRY"
    assert result["excel_cells"] == {"C": "10.01", "D": "0.00"}
    assert result["computed"]["signed_amount"] == "-10.01"


def test_expense_entry_rejects_invalid_category_and_amount():
    with pytest.raises(ValueError, match="category"):
        calculate_expense_entry({"direction": "OUTFLOW", "category": "BANCO", "amount": 1, "description": "x", "operator": "y"})
    with pytest.raises(ValueError, match="amount"):
        calculate_expense_entry({"direction": "OUTFLOW", "category": "REAL_EXPENSE", "amount": 0, "description": "x", "operator": "y"})


def test_chips_movement_maps_balance_and_requires_operator():
    result = calculate_chips_movement({"movement_type": "BALANCE", "amount": "86.00", "operator": "Giulia"})
    assert result["record_kind"] == "CHIPS_MOVEMENT"
    assert result["excel_cells"] == {"B2": "86.00", "C2": "0.00"}
    with pytest.raises(ValueError, match="operator"):
        calculate_chips_movement({"movement_type": "REIMBURSEMENT", "amount": 1})


def test_annual_summary_reproduces_m21_and_m22():
    rows = [
        {"day": "2026-01-02", "payload": calculate_chips_movement({"movement_type": "BALANCE", "amount": "4340", "operator": "Giulia"})},
        {"day": "2026-01-03", "payload": calculate_chips_movement({"movement_type": "REIMBURSEMENT", "amount": "1275", "operator": "Giulia"})},
        {"day": "2026-01-03", "payload": calculate_expense_entry({"direction": "OUTFLOW", "category": "REAL_EXPENSE", "amount": "100.10", "description": "Uscita", "operator": "Giulia"})},
        {"day": "2026-01-04", "payload": calculate_expense_entry({"direction": "INFLOW", "category": "RETURN", "amount": "20.05", "description": "Rientro", "operator": "Giulia"})},
    ]
    summary = summarize_expenses(rows)
    assert summary["status"] == "COMPLETE"
    assert summary["excel_totals"] == {"C384": "100.10", "D384": "20.05"}
    assert summary["cash_cells"] == {"M22": "80.05", "M21": "3065.00"}


def test_annual_summary_fails_closed_for_legacy_record():
    summary = summarize_expenses([{"day": "2026-01-02", "payload": {"tipo": "spesa", "amount": 10}}])
    assert summary["status"] == "INCOMPLETE"
    assert summary["totals"]["outflows"] is None
    assert summary["cash_cells"] == {}
    assert any("non convalidata" in item for item in summary["missing_sources"])
