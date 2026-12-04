"""Tests for the FastAPI app and its routes."""
import io

from fastapi.testclient import TestClient

import app.main as main

client = TestClient(main.app)


def test_health_returns_ok():
    resp = client.get("/api/health")
    assert resp.status_code == 200
    body = resp.json()
    assert body["ok"] is True
    assert "model" in body


def test_csv_import_returns_columns_and_rows():
    content = "name,age\nAda,36\nLinus,55\n".encode("utf-8")
    resp = client.post(
        "/api/csv/import",
        files={"file": ("data.csv", io.BytesIO(content), "text/csv")},
        data={"delimiter": ",", "encoding": "utf-8", "has_header": "true"},
    )
    assert resp.status_code == 200
    body = resp.json()
    assert body["columns"] == ["name", "age"]
    assert body["rows"][0]["name"] == "Ada"
    assert body["rows"][0]["id"] == "1"


def test_agent_returns_body_and_never_500(monkeypatch):
    from app.schemas import AgentResponse

    def fake_run(settings, request):
        return AgentResponse(text="hello", actions=[])

    monkeypatch.setattr(main, "run_agent", fake_run)
    resp = client.post("/api/agent", json={"message": "hi", "columns": ["a"]})
    assert resp.status_code == 200
    body = resp.json()
    assert body["text"] == "hello"
    assert body["actions"] == []


def test_agent_invalid_body_returns_422():
    resp = client.post("/api/agent", json={"columns": ["a"]})
    assert resp.status_code == 422
