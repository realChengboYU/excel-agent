"""Pydantic models for the CSV-import and agent HTTP contract."""
from typing import Any

from pydantic import BaseModel, Field


class CsvImportResponse(BaseModel):
    columns: list[str]
    rows: list[dict]


class AgentRequest(BaseModel):
    message: str
    columns: list[str]
    sample_rows: list[dict] = Field(default_factory=list)
    total_rows: int = 0


class AgentAction(BaseModel):
    type: str
    row_id: str | None = None
    column: str | None = None
    value: Any = None
    direction: str | None = None
    row: dict | None = None


class AgentResponse(BaseModel):
    text: str
    actions: list[AgentAction] = Field(default_factory=list)
