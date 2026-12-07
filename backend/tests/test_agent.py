"""Tests for the agent: prompt, tool-call parsing, and run_agent branches."""
import app.agent as agent
from app.config import load_settings
from app.schemas import AgentRequest, SheetSnapshot

SHEETS = [
    SheetSnapshot(name="Sheet1", header=["name", "age"], sample_rows=[["Ada", 36]], total_rows=1),
]


def test_build_system_prompt_mentions_sheets_and_actions():
    prompt = agent.build_system_prompt(SHEETS)
    assert "Sheet1" in prompt
    assert "name" in prompt
    assert "edit_cell" in prompt
    assert "add_row" in prompt


def test_build_system_prompt_handles_no_sheets():
    prompt = agent.build_system_prompt([])
    assert "no workbook snapshot" in prompt
    assert "edit_cell" in prompt


def test_parse_actions_valid_edit_cell():
    calls = [{"name": "edit_cell", "args": {"sheet": "Sheet1", "cell": "B2", "value": "Ada"}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].type == "edit_cell"
    assert actions[0].sheet == "Sheet1"
    assert actions[0].cell == "B2"
    assert actions[0].value == "Ada"


def test_parse_actions_edit_cell_by_index():
    calls = [{"name": "edit_cell", "args": {"sheet": 0, "cell": "$A$1", "value": 9}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].sheet == 0
    assert actions[0].cell == "A1"
    assert actions[0].value == 9


def test_parse_actions_drops_invalid_cell():
    calls = [{"name": "edit_cell", "args": {"sheet": "Sheet1", "cell": "B", "value": "x"}}]
    assert agent.parse_actions(calls, SHEETS) == []


def test_parse_actions_drops_unknown_sheet():
    calls = [{"name": "edit_cell", "args": {"sheet": "Nope", "cell": "A1", "value": "x"}}]
    assert agent.parse_actions(calls, SHEETS) == []


def test_parse_actions_drops_missing_required():
    calls = [{"name": "delete_row", "args": {}}]
    assert agent.parse_actions(calls, SHEETS) == []


def test_parse_actions_sort_range():
    calls = [{"name": "sort_range", "args": {"sheet": 0, "range": "A1:B10", "column": "A", "direction": "desc"}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].type == "sort_range"
    assert actions[0].sheet == 0
    assert actions[0].range == "A1:B10"
    assert actions[0].direction == "desc"


def test_parse_actions_add_row():
    calls = [{"name": "add_row", "args": {"sheet": "Sheet1", "at": 2, "values": ["Bob", 25]}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].type == "add_row"
    assert actions[0].at == 2
    assert actions[0].values == ["Bob", 25]


def test_parse_actions_delete_row():
    calls = [{"name": "delete_row", "args": {"sheet": "Sheet1", "row": 3}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].type == "delete_row"
    assert actions[0].row == 3


def test_parse_actions_filter():
    calls = [{"name": "filter", "args": {"sheet": 0, "range": "A1:B10", "column": "B", "value": 36}}]
    actions = agent.parse_actions(calls, SHEETS)
    assert len(actions) == 1
    assert actions[0].type == "filter"
    assert actions[0].column == "B"
    assert actions[0].value == 36


def test_run_agent_unavailable_returns_text(monkeypatch):
    def boom(settings, messages, tools):
        raise agent.AgentUnavailable("down")
    monkeypatch.setattr(agent, "call_model", boom)
    resp = agent.run_agent(load_settings(), AgentRequest(message="hi"))
    assert resp.actions == []
    assert "model" in resp.text.lower()


def test_run_agent_no_tool_call_returns_empty_actions(monkeypatch):
    def noop(settings, messages, tools):
        return "okay", []
    monkeypatch.setattr(agent, "call_model", noop)
    resp = agent.run_agent(load_settings(), AgentRequest(message="hi", sheets=SHEETS))
    assert resp.text == "okay"
    assert resp.actions == []


def test_tools_validate_cell_and_return_confirmation():
    from agent_graph.tools import edit_cell

    # A valid A1 cell returns a confirmation string.
    out = edit_cell.invoke({"sheet": "Sheet1", "cell": "A1", "value": 1})
    assert isinstance(out, str)
    assert "OK:" in out

    # An ill-formed cell reference is rejected.
    try:
        edit_cell.invoke({"sheet": "Sheet1", "cell": "B", "value": 1})
        raised = False
    except ValueError:
        raised = True
    assert raised
