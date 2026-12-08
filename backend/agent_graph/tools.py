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

from langchain_core.runnables import RunnableConfig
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


@tool
def set_range(sheet: str | int, start: str, data: list[list[Any]]) -> str:
    """Write a rectangular block of values starting at a top-left A1 cell.

    Args:
        sheet: The sheet index (0-based) or name.
        start: The top-left A1 cell reference (e.g. 'A2').
        data: 2D array of cell values (each sub-array is a row).
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_cell(start):
        raise ValueError(f"invalid A1 start reference: {start!r}")
    if not isinstance(data, list) or not all(isinstance(r, list) for r in data):
        raise ValueError(f"data must be a 2D array: {data!r}")
    rows = len(data)
    cols = max((len(r) for r in data), default=0)
    return f"OK: set sheet {sheet!r} range from {_strip_dollar(start)} ({rows}x{cols})"


@tool
def clear_cells(sheet: str | int, range: str) -> str:
    """Clear the contents of a rectangular A1 range.

    Args:
        sheet: The sheet index (0-based) or name.
        range: The A1 range to clear (e.g. 'A1:D10').
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_range(range):
        raise ValueError(f"invalid A1 range: {range!r}")
    return f"OK: clear sheet {sheet!r} range {_strip_dollar(range)}"


@tool
def add_column(sheet: str | int, at: str, values: list[Any] | None = None) -> str:
    """Insert a new blank column after the given column letter.

    Args:
        sheet: The sheet index (0-based) or name.
        at: The column letter after which to insert (e.g. 'B').
        values: Optional top-to-bottom cell values of the new column.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_column(at):
        raise ValueError(f"invalid column reference: {at!r}")
    if values is not None and not isinstance(values, list):
        raise ValueError(f"column values must be a list: {values!r}")
    n = len(values) if values else 0
    return f"OK: add column after sheet {sheet!r} {_strip_dollar(at)} with {n} cells"


@tool
def delete_column(sheet: str | int, col: str) -> str:
    """Delete a column by column letter.

    Args:
        sheet: The sheet index (0-based) or name.
        col: The column letter to delete (e.g. 'B').
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_column(col):
        raise ValueError(f"invalid column reference: {col!r}")
    return f"OK: delete sheet {sheet!r} column {_strip_dollar(col)}"


@tool
def format_cells(sheet: str | int, range: str, format: dict[str, Any]) -> str:
    """Apply display format properties to a rectangular A1 range.

    Args:
        sheet: The sheet index (0-based) or name.
        range: The A1 range to format (e.g. 'A1:B2').
        format: A dict of format properties, e.g. {'bold': True, 'align': 'center', 'numFmt': '#,##0'}.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_range(range):
        raise ValueError(f"invalid A1 range: {range!r}")
    if not isinstance(format, dict):
        raise ValueError(f"format must be a dict: {format!r}")
    return f"OK: format sheet {sheet!r} range {_strip_dollar(range)} with {len(format)} props"


@tool
def set_formula(sheet: str | int, cell: str, formula: str) -> str:
    """Set a formula on a single cell.

    Args:
        sheet: The sheet index (0-based) or name.
        cell: The A1 cell reference (e.g. 'C1').
        formula: The formula text without a leading '=' (e.g. 'SUM(A1:B1)').
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not _is_a1_cell(cell):
        raise ValueError(f"invalid A1 cell reference: {cell!r}")
    if not isinstance(formula, str) or formula.strip() == "":
        raise ValueError(f"invalid formula: {formula!r}")
    return f"OK: set sheet {sheet!r} {_strip_dollar(cell)} formula {formula}"


@tool
def get_sheet_data(
    sheet: str | int,
    start_row: int = 0,
    max_rows: int = 50,
    max_cols: int = 26,
    config: RunnableConfig = None,
) -> str:
    """Read a block of cell data from the workbook snapshot.

    Reads the rows the frontend injects into the current workbook snapshot.
    Read-only; does not mutate anything.

    Args:
        sheet: The sheet index (0-based) or name.
        start_row: The 0-based first row index to read.
        max_rows: How many rows to read from start_row.
        max_cols: How many columns (left to right) to read.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not isinstance(start_row, int) or start_row < 0:
        raise ValueError(f"invalid start_row: {start_row!r}")
    table = ((config or {}).get("configurable") or {}).get("table") or {}
    sheets = table.get("sheets") or []
    if not sheets:
        return "OK: no snapshot table provided (no sheet data available)"
    target = None
    if isinstance(sheet, int):
        if 0 <= sheet < len(sheets):
            target = sheets[sheet]
    else:
        for s in sheets:
            if s.get("name") == sheet:
                target = s
                break
    if target is None:
        target = sheets[0]
    rows = target.get("rows") or []
    out = []
    for r in rows[start_row : start_row + max_rows]:
        cells = r[:max_cols]
        out.append("\t".join("" if c is None else str(c) for c in cells))
    return "OK: sheet data:\n" + ("\n".join(out) if out else "(empty)")


@tool
def create_sheet(name: str) -> str:
    """Create a new empty sheet with the given name (appended after the last sheet).

    Args:
        name: The name of the new sheet.
    """
    if not isinstance(name, str) or name.strip() == "":
        raise ValueError(f"invalid sheet name: {name!r}")
    return f"OK: create a new sheet named {name!r}"


@tool
def activate_sheet(sheet: str | int) -> str:
    """Switch the active sheet to the given sheet index (0-based) or name.

    Args:
        sheet: The sheet index (0-based) or name to make active.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    return f"OK: activate sheet {sheet!r}"


@tool
def rename_sheet(sheet: str | int, name: str) -> str:
    """Rename a sheet.

    Args:
        sheet: The sheet index (0-based) or name of the sheet to rename.
        name: The new name.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if not isinstance(name, str) or name.strip() == "":
        raise ValueError(f"invalid new name: {name!r}")
    return f"OK: rename sheet {sheet!r} to {name!r}"


@tool
def duplicate_sheet(sheet: str | int, new_name: str | None = None) -> str:
    """Duplicate a sheet.

    Args:
        sheet: The sheet index (0-based) or name of the sheet to duplicate.
        new_name: An optional new name for the duplicate.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    return f"OK: duplicate sheet {sheet!r}" + (f" as {new_name!r}" if new_name else "")


@tool
def delete_sheet(sheet: str | int) -> str:
    """Delete a sheet by index (0-based) or name.

    Args:
        sheet: The sheet index (0-based) or name of the sheet to delete.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    return f"OK: delete sheet {sheet!r}"


@tool
def summarize_sheet(
    sheet: str | int,
    columns: list | None = None,
    config: RunnableConfig = None,
) -> str:
    """Return numeric statistics (count/min/max/sum/mean) for the sheet's columns.

    Reads the rows the frontend injects into the workbook snapshot. Read-only;
    does not mutate anything. Cells that are not numeric are ignored for stats.

    Args:
        sheet: The sheet index (0-based) or name.
        columns: Optional list of column names (e.g. ['Age']) or 0-based indexes.
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    table = ((config or {}).get("configurable") or {}).get("table") or {}
    sheets = table.get("sheets") or []
    if not sheets:
        return "OK: no snapshot table provided (no sheet data available)"
    target = None
    if isinstance(sheet, int):
        if 0 <= sheet < len(sheets):
            target = sheets[sheet]
    else:
        for s in sheets:
            if s.get("name") == sheet:
                target = s
                break
    if target is None:
        target = sheets[0]
    rows = target.get("rows") or []
    if not rows:
        return "OK: sheet summary (empty sheet)"
    header = rows[0]
    data = rows[1:]
    col_indexes: list[int] = []
    if columns:
        for col in columns:
            if isinstance(col, int) and not isinstance(col, bool):
                col_indexes.append(col)
            else:
                for i, h in enumerate(header):
                    if str(h) == str(col):
                        col_indexes.append(i)
                        break
    else:
        col_indexes = list(range(len(header)))
    lines = []
    for i in col_indexes:
        if i >= len(header):
            continue
        name = str(header[i])
        vals = []
        for row in data:
            if i < len(row):
                v = row[i]
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    vals.append(v)
        if not vals:
            continue
        count = len(vals)
        s = sum(vals)
        lines.append(
            f"{name}: count={count} min={min(vals)} max={max(vals)} "
            f"sum={s} mean={s / count:.4g}"
        )
    if not lines:
        return "OK: sheet summary (no numeric columns)"
    return "OK: sheet summary:\n" + "\n".join(lines)


@tool
def create_chart(sheet: str | int, chart_type: str, x_col: str, y_col: str) -> str:
    """Create a chart from two columns of a sheet.

    Declarative: validates the arguments and returns a confirmation. It does
    NOT mutate any persistent workbook — the frontend renders the chart from
    the injected snapshot.

    Args:
        sheet: The sheet index (0-based) or name.
        chart_type: 'bar', 'line' or 'pie'.
        x_col: The column letter for the x-axis labels (e.g. 'A').
        y_col: The column letter for the y-axis values (e.g. 'B').
    """
    if not _sheet_ok(sheet):
        raise ValueError(f"invalid sheet: {sheet!r}")
    if chart_type not in ("bar", "line", "pie"):
        raise ValueError(f"invalid chart type: {chart_type!r}")
    if not _is_column(x_col):
        raise ValueError(f"invalid x column reference: {x_col!r}")
    if not _is_column(y_col):
        raise ValueError(f"invalid y column reference: {y_col!r}")
    return f"OK: create {chart_type} chart with x={x_col} y={y_col}"


tools = [
    edit_cell, add_row, delete_row, sort_range, filter,
    set_range, clear_cells, add_column, delete_column, format_cells,
    set_formula, get_sheet_data, summarize_sheet, create_chart,
    create_sheet, activate_sheet, rename_sheet, duplicate_sheet,
    delete_sheet,
]
