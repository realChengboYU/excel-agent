"""Declarative table tools.

The tools validate their arguments and return a short confirmation. They do
NOT mutate any persistent table: the *arguments* of each tool call are the
action the frontend applies to its own table (the chosen "backend decides via
tools, frontend executes" model). The agent reasons about the table from a
snapshot supplied in `config.configurable`.
"""
from __future__ import annotations

import json
from typing import Any

from langchain_core.tools import tool


@tool
def edit_cell(row_id: str, column: str, value: Any) -> str:
    """Set one cell of the visible table to a new value.

    Args:
        row_id: The id of the row to edit.
        column: An existing column key of the table.
        value: The new value (string, number or boolean).
    """
    return f"OK: edit row {row_id!r}, column {column!r} -> {json.dumps(value, ensure_ascii=False, default=str)}"


@tool
def add_row(row: dict[str, Any]) -> str:
    """Append a new row to the table.

    Args:
        row: A map of column key to value for the new row.
    """
    return f"OK: add row {json.dumps(row, ensure_ascii=False, default=str)}"


@tool
def delete_row(row_id: str) -> str:
    """Delete a row by id.

    Args:
        row_id: The id of the row to delete.
    """
    return f"OK: delete row {row_id!r}"


@tool
def sort(column: str, direction: str = "asc") -> str:
    """Sort rows by a column.

    Args:
        column: An existing column key to sort by.
        direction: 'asc' or 'desc'.
    """
    return f"OK: sort by {column!r} {direction}"


@tool
def filter(column: str, value: Any) -> str:
    """Keep only rows where a column equals the given value.

    Args:
        column: An existing column key to filter on.
        value: The value to match (string or number).
    """
    return f"OK: filter {column!r} = {json.dumps(value, ensure_ascii=False, default=str)}"


tools = [edit_cell, add_row, delete_row, sort, filter]
