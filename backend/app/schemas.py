"""Pydantic models for the CSV-import and agent HTTP contract."""
from typing import Any

from pydantic import BaseModel, Field


class CsvImportResponse(BaseModel):
    columns: list[str]
    rows: list[dict]


class SheetSnapshot(BaseModel):
    """A lightweight, capped view of a single sheet for the agent context."""
    name: str
    header: list[str] = Field(default_factory=list)
    sample_rows: list[list[Any]] = Field(default_factory=list)
    total_rows: int = 0


class AgentRequest(BaseModel):
    message: str
    # The workbook snapshot the agent reasons about (multi-sheet + A1 contract).
    sheets: list[SheetSnapshot] = Field(default_factory=list)
    # Legacy single-table snapshot fields, kept optional for backward-compat.
    columns: list[str] = Field(default_factory=list)
    sample_rows: list[dict] = Field(default_factory=list)
    total_rows: int = 0


class AgentAction(BaseModel):
    type: str
    # sheet + A1 addressing (the current contract)
    sheet: int | str | None = None
    cell: str | None = None
    at: int | None = None
    range: str | None = None
    row: int | None = None
    column: str | None = None
    value: Any = None
    values: list[Any] | None = None
    direction: str | None = None
    # legacy single-table fields, kept nullable for backward-compat
    row_id: str | None = None


class AgentResponse(BaseModel):
    text: str
    actions: list[AgentAction] = Field(default_factory=list)
