"""Tests for backend settings (`app.config`) and schemas (`app.schemas`)."""
import os

import app.config as config
import app.schemas as schemas


def _clear_llm_env():
    for key in ("LLM_BASE_URL", "LLM_MODEL", "LLM_API_KEY"):
        os.environ.pop(key, None)


def test_load_settings_defaults():
    _clear_llm_env()
    s = config.load_settings()
    assert s.llm_base_url == "http://172.168.100.146:4000/v1"
    assert s.llm_model == "smbs/LLM-284B-MXFP4"
    assert s.llm_api_key == ""


def test_load_settings_env_override(monkeypatch):
    _clear_llm_env()
    monkeypatch.setenv("LLM_MODEL", "my-model")
    monkeypatch.setenv("LLM_API_KEY", "sk-test")
    s = config.load_settings()
    assert s.llm_model == "my-model"
    assert s.llm_api_key == "sk-test"


def test_allow_origions_includes_dev_frontend():
    origins = config.allow_origins()
    assert "http://127.0.0.1:5177" in origins


def test_agent_request_defaults():
    r = schemas.AgentRequest(message="hello")
    assert r.sheets == []
    assert r.columns == []
    assert r.sample_rows == []
    assert r.total_rows == 0


def test_sheet_snapshot_roundtrip():
    s = schemas.SheetSnapshot(
        name="Sheet1", header=["a", "b"], sample_rows=[[1, 2], [3, 4]], total_rows=2
    )
    assert s.name == "Sheet1"
    assert s.header == ["a", "b"]
    assert s.sample_rows[0] == [1, 2]
    assert s.total_rows == 2


def test_agent_response_roundtrip():
    action = schemas.AgentAction(type="edit_cell", sheet="Sheet1", cell="B2", value="Ada")
    resp = schemas.AgentResponse(text="ok", actions=[action])
    assert resp.text == "ok"
    assert resp.actions[0].sheet == "Sheet1"
    assert resp.actions[0].cell == "B2"
    assert resp.actions[0].value == "Ada"


def test_csv_import_response():
    resp = schemas.CsvImportResponse(
        columns=["name", "age"], rows=[{"id": "1", "name": "Ada", "age": 36}]
    )
    assert resp.columns == ["name", "age"]
    assert resp.rows[0]["id"] == "1"
