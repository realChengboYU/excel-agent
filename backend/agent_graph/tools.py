"""Declarative workbook tools (sheet + A1 addressing).

The tools validate their arguments and return a short confirmation. They do
NOT mutate any persistent workbook: the *arguments* of each tool call are the
actions the frontend applies to its own workbook (the chosen "backend decides
via tools, frontend executes" model). The agent reasons about the workbook from
a snapshot supplied in `config.configurable`.
"""
from __future__ import annotations

import json
import re
from typing import Any

from langchain_core.tools import tool

_A1_RE = re.compile(r"^[A-Za-z]+[0-9]+$")
_RANGE_RE = re.compile(r"^[A-Za-z]+[0-9]+(:[A-Za-z]+[0-9]+)?$")
_COL_RE = re.compile(r"^[A-Za-z]+$")


def _strip_dollar(ref: str) -> str:
    """Remove `$` absolute markers and surrounding whitespace from an A1 ref."""
    return ref.replace("$", "").strip()


def _is_a1_cell(cell: Any) -> bool:
    """A single A1 cell ref, e.g. 'B2' (or 'b2', '$B$2')."""
    return isinstance(cell, str) and bool(_A1_RE.match(_strip_dollar(cell)))


def _is_a1_range(rng: Any) -> bool:
    """A range ref, e.g. 'A1' or 'A1:C10'."""
    return isinstance(rng, str) and bool(_RANGE_RE.match(_strip_dollar(rng)))


def _is_column(col: Any) -> bool:
    """A column letter, e.g. 'A' or 'AA'."""
    return isinstance(col, str) and bool(_COL_RE.match(_strip_dollar(col)))


def _sheet_ok(sheet: Any) -> bool:
    """A sheet reference: a 0-based index or a non-empty name."""
    return isinstance(sheet, int) or (isinstance(sheet, str) and sheet.strip() != "")


@tool
def edit_cell(sheet: str | int, cell: str, value: Any) -> str:
    """Set one cell of a sheet to a new value.

    Args:
        sheet: The sheet index (0-based) or name.
        cell: The A1 cell reference to edit (e.g. 'B2').
        value: The new value (string, number or boolean).
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_cell(cell):
        raise ValueError(f"invalid A1 cell reference: {cell!r}")
    return (
        f"OK: edit sheet {sheet!r} cell {_strip_dollar(cell)} -> "
        f"{json.dumps(value, ensure_ascii=False, default=str)}"
    )


@tool
def add_row(sheet: str | int, at: int, values: list[Any]) -> str:
    """Insert a new row after the given 1-based Excel row number.

    Args:
        sheet: The sheet index (0-based) or name.
        at: The 1-based Excel row number after which to insert.
        values: The cell values of the new row.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not isinstance(at, int) or isinstance(at, bool):
        raise ValueError(f"invalid row position: {at!r}")
    if not isinstance(values, list):
        raise ValueError(f"row values must be a list: {values!r}")
    return f"OK: add row after sheet {sheet!r} row {at} with {len(values)} cells"


@tool
def delete_row(sheet: str | int, row: int) -> str:
    """Delete a row by 1-based Excel row number.

    Args:
        sheet: The sheet index (0-based) or name.
        row: The 1-based Excel row number to delete.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not isinstance(row, int) or isinstance(row, bool):
        raise ValueError(f"invalid row number: {row!r}")
    return f"OK: delete sheet {sheet!r} row {row}"


@tool
def sort_range(sheet: str | int, range: str, column: str, direction: str = "asc") -> str:
    """Sort a range of a sheet by a column.

    Args:
        sheet: The sheet index (0-based) or name.
        range: The A1 range to sort (e.g. 'A1:C10').
        column: The column letter to sort by (e.g. 'A').
        direction: 'asc' or 'desc'.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_range(range):
        raise ValueError(f"invalid A1 range: {range!r}")
    if not _is_column(column):
        raise ValueError(f"invalid column reference: {column!r}")
    if direction not in ("asc", "desc"):
        raise ValueError(f"invalid direction: {direction!r}")
    return f"OK: sort sheet {sheet!r} range {_strip_dollar(range)} by {column} {direction}"


@tool
def filter(sheet: str | int, range: str, column: str, value: Any) -> str:
    """Filter a range of a sheet to rows matching a value.

    Args:
        sheet: The sheet index (0-based) or name.
        range: The A1 range to filter (e.g. 'A1:C10').
        column: The column letter to filter on (e.g. 'B').
        value: The value to match.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_range(range):
        raise ValueError(f"invalid A1 range: {range!r}")
    if not _is_column(column):
        raise ValueError(f"invalid column reference: {column!r}")
    return (
        f"OK: filter sheet {sheet!r} range {_strip_dollar(range)} "
        f"{_strip_dollar(column)} = {json.dumps(value, ensure_ascii=False, default=str)}"
    )


tools = [edit_cell, add_row, delete_row, sort_range, filter]
