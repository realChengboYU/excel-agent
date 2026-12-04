"""Tests for the agent: prompt, tool-call parsing, and run_agent branches."""
import app.agent as agent
from app.config import load_settings
from app.schemas import AgentRequest


def test_build_system_prompt_mentions_columns_and_actions():
    prompt = agent.build_system_prompt(["name", "age"], [{"id": "1", "name": "Ada"}], 5)
    assert "name" in prompt
    assert "age" in prompt
    assert "edit_cell" in prompt
    assert "add_row" in prompt


def test_parse_actions_valid_edit_cell():
    calls = [
        {
            "name": "edit_cell",
            "args": {"row_id": "1", "column": "name", "value": "Ada"},
        }
    ]
    actions = agent.parse_actions(calls, ["name", "age"])
    assert len(actions) == 1
    assert actions[0].type == "edit_cell"
    assert actions[0].row_id == "1"
    assert actions[0].column == "name"
    assert actions[0].value == "Ada"


def test_parse_actions_drops_unknown_column():
    calls = [{"name": "edit_cell", "args": {"row_id": "1", "column": "nope", "value": "x"}}]
    assert agent.parse_actions(calls, ["name"]) == []


def test_parse_actions_drops_missing_required():
    calls = [{"name": "delete_row", "args": {}}]
    assert agent.parse_actions(calls, ["name"]) == []


def test_parse_actions_sort():
    calls = [{"name": "sort", "args": {"column": "age", "direction": "desc"}}]
    actions = agent.parse_actions(calls, ["name", "age"])
    assert len(actions) == 1
    assert actions[0].type == "sort"
    assert actions[0].column == "age"
    assert actions[0].direction == "desc"


def test_run_agent_unavailable_returns_text(monkeypatch):
    def boom(settings, messages, tools):
        raise agent.AgentUnavailable("down")
    monkeypatch.setattr(agent, "call_model", boom)
    resp = agent.run_agent(load_settings(), AgentRequest(message="hi", columns=["a"]))
    assert resp.actions == []
    assert "model" in resp.text.lower()


def test_run_agent_no_tool_call_returns_empty_actions(monkeypatch):
    def noop(settings, messages, tools):
        return "okay", []
    monkeypatch.setattr(agent, "call_model", noop)
    resp = agent.run_agent(load_settings(), AgentRequest(message="hi", columns=["a"]))
    assert resp.text == "okay"
    assert resp.actions == []
