"""The agent: build a prompt, call the OpenAI-compatible model, parse actions.

The model is reached through the configured OpenAI-compatible endpoint
(vLLM/LiteLLM proxy). It returns a text reply plus optional tool calls, which
are validated and mapped to `AgentAction` objects the frontend applies.
"""
from __future__ import annotations

import json

import httpx

from .config import Settings
from .schemas import AgentAction, AgentRequest, AgentResponse


class AgentUnavailable(Exception):
    """Raised when the model endpoint cannot be reached or errors."""


TOOL_DEFS = [
    {
        "type": "function",
        "function": {
            "name": "edit_cell",
            "description": "Set one cell of the table to a new value.",
            "parameters": {
                "type": "object",
                "properties": {
                    "row_id": {"type": "string", "description": "The row's id"},
                    "column": {"type": "string", "description": "An existing column key"},
                    "value": {"description": "The new value (string/number/boolean)"},
                },
                "required": ["row_id", "column", "value"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "add_row",
            "description": "Append a new row to the table.",
            "parameters": {
                "type": "object",
                "properties": {
                    "row": {
                        "type": "object",
                        "description": "A map of column key to value for the new row",
                    }
                },
                "required": ["row"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "delete_row",
            "description": "Delete one row by id.",
            "parameters": {
                "type": "object",
                "properties": {
                    "row_id": {"type": "string", "description": "The row's id"},
                },
                "required": ["row_id"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "sort",
            "description": "Sort rows by a column.",
            "parameters": {
                "type": "object",
                "properties": {
                    "column": {"type": "string", "description": "An existing column key"},
                    "direction": {"type": "string", "enum": ["asc", "desc"]},
                },
                "required": ["column", "direction"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "filter",
            "description": "Keep only rows where a column equals the given value.",
            "parameters": {
                "type": "object",
                "properties": {
                    "column": {"type": "string", "description": "An existing column key"},
                    "value": {"description": "The value to match"},
                },
                "required": ["column", "value"],
            },
        },
    },
]


def build_system_prompt(columns: list[str], sample_rows: list[dict], total_rows: int) -> str:
    col_list = ", ".join(columns) if columns else "(none)"
    sample = (
        json.dumps(sample_rows, ensure_ascii=False)[:2000]
        if sample_rows
        else "(no sample rows)"
    )
    return (
        "You are an assistant that operates on a data table shown to a user.\n"
        f"The table's columns are: {col_list}. It currently has {total_rows} rows.\n"
        f"Here are a few sample rows:\n{sample}\n"
        "You may change the table by returning these actions: "
        "edit_cell, add_row, delete_row, sort, filter.\n"
        "Only use columns that actually exist in the table, and only real row ids.\n"
        "When you change the data, return the actions rather than describing them. "
        "When you only answer a question, return text with no actions. "
        "Reply in the same language as the user."
    )


def parse_actions(tool_calls: list[dict], columns: list[str]) -> list[AgentAction]:
    """Map validated model tool calls to `AgentAction`s, dropping invalid ones."""
    actions: list[AgentAction] = []
    columns_set = set(columns)
    for call in tool_calls:
        name = call.get("name")
        args = call.get("args") or {}
        if name == "edit_cell":
            row_id = args.get("row_id")
            column = args.get("column")
            if row_id and column and column in columns_set:
                actions.append(
                    AgentAction(
                        type="edit_cell", row_id=row_id, column=column, value=args.get("value")
                    )
                )
        elif name == "add_row":
            row = args.get("row")
            if isinstance(row, dict):
                actions.append(AgentAction(type="add_row", row=row))
        elif name == "delete_row":
            row_id = args.get("row_id")
            if row_id:
                actions.append(AgentAction(type="delete_row", row_id=row_id))
        elif name == "sort":
            column = args.get("column")
            if column and column in columns_set:
                actions.append(
                    AgentAction(
                        type="sort", column=column, direction=args.get("direction") or "asc"
                    )
                )
        elif name == "filter":
            column = args.get("column")
            if column and column in columns_set:
                actions.append(AgentAction(type="filter", column=column, value=args.get("value")))
    return actions


def call_model(settings: Settings, messages: list[dict], tools: list[dict]) -> tuple[str | None, list]:
    """POST to the OpenAI-compatible chat completions endpoint.

    Returns `(content, tool_calls)` where tool_calls is normalized to a list
    of `{"name": ..., "args": {...}}`.
    """
    url = settings.llm_base_url.rstrip("/") + "/chat/completions"
    payload = {"model": settings.llm_model, "messages": messages, "tools": tools}
    headers = {
        "Authorization": f"Bearer {settings.llm_api_key}",
        "Content-Type": "application/json",
    }
    try:
        resp = httpx.post(url, json=payload, headers=headers, timeout=60.0)
        resp.raise_for_status()
        data = resp.json()
    except Exception as exc:  # noqa: BLE001 — surface any transport/model error as unavailable
        raise AgentUnavailable(str(exc)) from exc

    message = data["choices"][0]["message"]
    content = message.get("content")
    tool_calls: list[dict] = []
    for call in message.get("tool_calls", []) or []:
        fn = call.get("function", {})
        try:
            args = json.loads(fn.get("arguments") or "{}")
        except json.JSONDecodeError:
            args = {}
        if isinstance(args, dict):
            tool_calls.append({"name": fn.get("name"), "args": args})
    return content, tool_calls


def run_agent(settings: Settings, request: AgentRequest) -> AgentResponse:
    messages = [
        {
            "role": "system",
            "content": build_system_prompt(request.columns, request.sample_rows, request.total_rows),
        },
        {"role": "user", "content": request.message},
    ]
    try:
        content, tool_calls = call_model(settings, messages, TOOL_DEFS)
    except AgentUnavailable as exc:
        return AgentResponse(text=f"Could not reach the model: {exc}", actions=[])

    actions = parse_actions(tool_calls, request.columns)
    text = content or ("Done." if actions else "I have nothing to change.")
    return AgentResponse(text=text, actions=actions)
