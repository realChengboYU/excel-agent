"""The agent: build a prompt, call the OpenAI-compatible model, parse actions.

The model is reached through the configured OpenAI-compatible endpoint
(vLLM/LiteLLM proxy). It returns a text reply plus optional tool calls, which
are validated and mapped to `AgentAction` objects the frontend applies. The
actions are declarative: the frontend executes them on its own workbook, so the
backend only sanity-checks the arguments (valid A1 refs, existing sheets).
"""
from __future__ import annotations

import json
import re

import httpx

from .config import Settings
from .schemas import AgentAction, AgentRequest, AgentResponse, SheetSnapshot


class AgentUnavailable(Exception):
    """Raised when the model endpoint cannot be reached or errors."""


TOOL_DEFS = [
    {
        "type": "function",
        "function": {
            "name": "edit_cell",
            "description": "Set one cell of a sheet to a new value.",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet": {"description": "Sheet index (0-based) or name"},
                    "cell": {"type": "string", "description": "A1 cell reference (e.g. B2)"},
                    "value": {"description": "The new value (string/number/boolean)"},
                },
                "required": ["sheet", "cell", "value"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "add_row",
            "description": "Insert a new row after a 1-based Excel row number.",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet": {"description": "Sheet index (0-based) or name"},
                    "at": {"type": "integer", "description": "1-based Excel row after which to insert"},
                    "values": {"type": "array", "description": "Cell values of the new row"},
                },
                "required": ["sheet", "at", "values"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "delete_row",
            "description": "Delete a row by 1-based Excel row number.",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet": {"description": "Sheet index (0-based) or name"},
                    "row": {"type": "integer", "description": "1-based Excel row number to delete"},
                },
                "required": ["sheet", "row"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "sort_range",
            "description": "Sort a range of a sheet by a column.",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet": {"description": "Sheet index (0-based) or name"},
                    "range": {"type": "string", "description": "A1 range to sort (e.g. A1:C10)"},
                    "column": {"type": "string", "description": "Column letter to sort by (e.g. A)"},
                    "direction": {"type": "string", "enum": ["asc", "desc"]},
                },
                "required": ["sheet", "range", "column"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "filter",
            "description": "Filter a range of a sheet to rows matching a value.",
            "parameters": {
                "type": "object",
                "properties": {
                    "sheet": {"description": "Sheet index (0-based) or name"},
                    "range": {"type": "string", "description": "A1 range to filter (e.g. A1:C10)"},
                    "column": {"type": "string", "description": "Column letter to filter on (e.g. B)"},
                    "value": {"description": "The value to match"},
                },
                "required": ["sheet", "range", "column", "value"],
            },
        },
    },
]

_A1_RE = re.compile(r"^[A-Za-z]+[0-9]+$")
_RANGE_RE = re.compile(r"^[A-Za-z]+[0-9]+(:[A-Za-z]+[0-9]+)?$")
_COL_RE = re.compile(r"^[A-Za-z]+$")


def _strip_dollar(ref: str) -> str:
    return ref.replace("$", "").strip()


def _is_a1_cell(cell: object) -> bool:
    return isinstance(cell, str) and bool(_A1_RE.match(_strip_dollar(cell)))


def _is_a1_range(rng: object) -> bool:
    return isinstance(rng, str) and bool(_RANGE_RE.match(_strip_dollar(rng)))


def _is_column(col: object) -> bool:
    return isinstance(col, str) and bool(_COL_RE.match(_strip_dollar(col)))


def _resolve_sheet(sheets: list[SheetSnapshot], sheet: object) -> SheetSnapshot | None:
    """Resolve a sheet by 0-based index or name. Numeric strings count as indices."""
    if isinstance(sheet, int) and not isinstance(sheet, bool):
        return sheets[sheet] if 0 <= sheet < len(sheets) else None
    if isinstance(sheet, str):
        s = sheet.strip()
        if s.isdigit():
            idx = int(s)
            return sheets[idx] if 0 <= idx < len(sheets) else None
        for sh in sheets:
            if sh.name == s:
                return sh
        return None
    return None


def build_system_prompt(sheets: list[SheetSnapshot]) -> str:
    if not sheets:
        sheet_desc = "(no workbook snapshot)"
    else:
        parts: list[str] = []
        for i, s in enumerate(sheets):
            header = ", ".join(s.header) if s.header else "(none)"
            samples = (
                json.dumps(s.sample_rows[:5], ensure_ascii=False)[:1000]
                if s.sample_rows
                else "(no sample rows)"
            )
            parts.append(f'Sheet {i}: "{s.name}" — {s.total_rows} rows; header: {header}; samples: {samples}')
        sheet_desc = "\n".join(parts)
    return (
        "You are an assistant that operates on an Excel workbook shown to a user.\n"
        f"Workbook sheets:\n{sheet_desc}\n"
        "Cells use A1 notation (e.g. A1, B2); row numbers start at 1; columns are letters. "
        "Sheets are identified by a 0-based index or name.\n"
        "You may change the workbook by returning these actions: "
        "edit_cell, add_row, delete_row, sort_range, filter.\n"
        "Only reference sheets that exist, valid A1 cells, and real columns.\n"
        "When you change the data, return the actions rather than describing them. "
        "When you only answer a question, return text with no actions. "
        "Reply in the same language as the user."
    )


def parse_actions(tool_calls: list[dict], sheets: list[SheetSnapshot]) -> list[AgentAction]:
    """Map validated model tool calls to `AgentAction`s, dropping invalid ones."""
    actions: list[AgentAction] = []
    for call in tool_calls:
        name = call.get("name")
        args = call.get("args") or {}
        sheet = args.get("sheet")
        if name == "edit_cell":
            cell = args.get("cell")
            if _resolve_sheet(sheets, sheet) is not None and _is_a1_cell(cell):
                actions.append(
                    AgentAction(
                        type="edit_cell",
                        sheet=_normalize_sheet(sheet),
                        cell=_strip_dollar(cell),
                        value=args.get("value"),
                    )
                )
        elif name == "add_row":
            at = args.get("at")
            values = args.get("values")
            if (
                _resolve_sheet(sheets, sheet) is not None
                and isinstance(at, int)
                and not isinstance(at, bool)
                and isinstance(values, list)
            ):
                actions.append(
                    AgentAction(type="add_row", sheet=_normalize_sheet(sheet), at=at, values=values)
                )
        elif name == "delete_row":
            row = args.get("row")
            if (
                _resolve_sheet(sheets, sheet) is not None
                and isinstance(row, int)
                and not isinstance(row, bool)
            ):
                actions.append(AgentAction(type="delete_row", sheet=_normalize_sheet(sheet), row=row))
        elif name == "sort_range":
            rng = args.get("range")
            column = args.get("column")
            if (
                _resolve_sheet(sheets, sheet) is not None
                and _is_a1_range(rng)
                and _is_column(column)
            ):
                actions.append(
                    AgentAction(
                        type="sort_range",
                        sheet=_normalize_sheet(sheet),
                        range=_strip_dollar(rng),
                        column=column,
                        direction=args.get("direction") or "asc",
                    )
                )
        elif name == "filter":
            rng = args.get("range")
            column = args.get("column")
            if (
                _resolve_sheet(sheets, sheet) is not None
                and _is_a1_range(rng)
                and _is_column(column)
            ):
                actions.append(
                    AgentAction(
                        type="filter",
                        sheet=_normalize_sheet(sheet),
                        range=_strip_dollar(rng),
                        column=column,
                        value=args.get("value"),
                    )
                )
    return actions


def _normalize_sheet(sheet: object) -> int | str | None:
    """Keep int indices as ints; for string names, strip numeric strings to int."""
    if isinstance(sheet, str):
        s = sheet.strip()
        if s.isdigit():
            return int(s)
        return s
    return sheet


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
            "content": build_system_prompt(request.sheets),
        },
        {"role": "user", "content": request.message},
    ]
    try:
        content, tool_calls = call_model(settings, messages, TOOL_DEFS)
    except AgentUnavailable as exc:
        return AgentResponse(text=f"Could not reach the model: {exc}", actions=[])

    actions = parse_actions(tool_calls, request.sheets)
    text = content or ("Done." if actions else "I have nothing to change.")
    return AgentResponse(text=text, actions=actions)
