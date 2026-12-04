import json
from datetime import date

import pytest
from fastapi.testclient import TestClient
from backend import main
from backend.daily_entry import archive_inputs


@pytest.fixture
def daily(tmp_path, monkeypatch):
    monkeypatch.setattr(main, "DATABASE_PATH", tmp_path / "daily.db")
    monkeypatch.setattr(main, "DEFAULT_ADMIN_EMAIL", "daily@test.local")
    monkeypatch.setattr(main, "DEFAULT_ADMIN_PASSWORD", "daily-test-password")
    monkeypatch.setenv("PALACE_BUSINESS_TODAY", "2026-11-20")
    main.init_db()
    client = TestClient(main.app)
    login = client.post("/auth/login", json={"email": "daily@test.local", "password": "daily-test-password"})
    headers = {"Authorization": "Bearer " + login.json()["access_token"]}
    with main.db() as conn:
        conn.execute("""INSERT INTO excel_history_imports
            (source_file,source_sha256,import_version,sheet_count,row_count,cell_count,excluded_sheets,created_at)
            VALUES ('test.xlsx','test','test',2,4,10,'[]','2026-11-20')""")
        for sheet, row, values in [
            ("SPORT-VR-IPPICA", 7, {"C": "2026-11-18T00:00:00", "D": 100, "E": 20}),
            ("SPORT-VR-IPPICA", 8, {"C": "2026-11-19T00:00:00", "D": 90, "E": 15}),
            ("FASTBET-TICKET STAMPATI", 7, {"B": "2026-11-18T00:00:00", "C": 100, "D": 20, "F": 10}),
            ("FASTBET-TICKET STAMPATI", 384, {"C": 99999}),
        ]:
            conn.execute("""INSERT INTO excel_history_rows
                (import_id,sheet_name,sheet_index,sheet_state,row_number,values_json,formulas_json,record_hash)
                VALUES (1,?,0,'visible',?,?,'{}','test')""", (sheet, row, json.dumps(values)))
    return client, headers


def test_date_projection_excludes_current_future_footer_and_preserves_missing(daily):
    c, h = daily
    response = c.get("/daily-entry/sport/2026-11-19", headers=h)
    assert response.status_code == 200, response.text
    data = response.json()
    assert [r["day"] for r in data["history"]] == ["2026-11-18"]
    assert data["values"] == {"operator_previous": "90", "operator_current": "15"}
    assert data["origins"]["operator_previous"] == "SPORT-VR-IPPICA!D8"
    assert "sport_net" in data["missing"]
    with main.db() as conn:
        total, trusted = main.fastbet_history(conn, "2026-11-19")
        assert trusted
        assert total["ricarica"] == "100.00"
        assert main.previous_sport_operator_current(conn, "2026-11-19") == ("20", "2026-11-18")


def test_drafts_are_versioned_do_not_publish_and_reject_stale_updates(daily):
    c, h = daily
    url = "/daily-entry/sport/2026-11-19/draft"
    body = {"expected_version": 0, "values": {"operator_previous": "0", "operator_current": ""}}
    first = c.put(url, json=body, headers=h)
    assert first.status_code == 200, first.text
    assert "operator_current" in first.json()["missing"]
    assert c.put(url, json=body, headers=h).status_code == 409
    assert c.get("/sport", headers=h).json() == []
    data = c.get("/daily-entry/sport/2026-11-19", headers=h).json()
    assert data["values"] == {"operator_previous": "0"}
    assert c.put("/daily-entry/sport/2026-11-18/draft", json=body, headers=h).status_code == 422
    assert c.put("/daily-entry/sport/2026-11-21/draft", json=body, headers=h).status_code == 200
    assert c.put("/daily-entry/sport/2026-11-20/draft", json={"expected_version": 0, "values": {"M17": "5"}}, headers=h).status_code == 422


def test_night_then_morning_publish_is_idempotent_and_keeps_missing_reports(daily):
    c, h = daily
    values = {"operator_previous": "100", "operator_current": "25"}
    assert c.put("/daily-entry/sport/2026-11-19/draft", json={"expected_version": 0, "values": values}, headers=h).status_code == 200
    day_id = c.post("/operational-days", json={"day": "2026-11-19"}, headers=h).json()["id"]
    body = {"operational_day_id": day_id, "daily_version": 1, "payload": {"operator_previous": "99999"}}
    saved = c.post("/sport", json=body, headers=h)
    assert saved.status_code == 201, saved.text
    payload = saved.json()["payload"]
    if isinstance(payload, str): payload = json.loads(payload)
    assert payload["excel_cells"]["F"] == "105.00"
    assert payload["excel_cells"]["I"] is None
    assert main.build_excel_sport_report(payload, date(2026, 11, 19))["status"] == "INCOMPLETE"
    assert c.post("/sport", json=body, headers=h).json()["id"] == saved.json()["id"]
    assert len(c.get("/sport", headers=h).json()) == 1
    values.update({f["key"]: "0" for f in main.DAILY_SCHEMAS["sport"]["fields"] if f["key"] not in values})
    values["sport_net"] = "50"
    c.put("/daily-entry/sport/2026-11-19/draft", json={"expected_version": 1, "values": values}, headers=h)
    body.update(daily_version=2, daily_snapshot_id=saved.json()["id"])
    updated = c.post("/sport", json=body, headers=h)
    assert updated.status_code == 201, updated.text
    payload = updated.json()["payload"]
    if isinstance(payload, str): payload = json.loads(payload)
    assert payload["excel_cells"]["AA"] == "50.00"
    assert payload["excel_cells"]["F"] == "105.00"


def test_closed_day_rejects_draft_and_incomplete_fastbet_cannot_publish(daily):
    c, h = daily
    day_id = c.post("/operational-days", json={"day": "2026-11-20"}, headers=h).json()["id"]
    c.put("/daily-entry/fastbet/2026-11-20/draft", json={"expected_version": 0, "values": {"ricarica": "0"}}, headers=h)
    result = c.post("/fastbet", json={"operational_day_id": day_id, "daily_version": 1}, headers=h)
    assert result.status_code == 422, result.text
    c.patch(f"/operational-days/{day_id}", json={"status": "closed"}, headers=h)
    result = c.put("/daily-entry/fastbet/2026-11-20/draft", json={"expected_version": 1, "values": {}}, headers=h)
    assert result.status_code == 409
    assert not c.get("/daily-entry/fastbet/2026-11-20", headers=h).json()["editable"]
