"""Custom-style CSV import: parse uploaded bytes into columns + rows.

Supports a chosen delimiter and encoding, and a "first row is a header" flag.
Every returned row gets a stable `id`.
"""
from __future__ import annotations

import csv
import io

from .schemas import CsvImportResponse


def decode(content: bytes, encoding: str) -> str:
    try:
        return content.decode(encoding)
    except (UnicodeDecodeError, LookupError):
        return content.decode(encoding, errors="replace")


def parse_csv(
    content: bytes, delim: str, encoding: str, has_header: bool
) -> CsvImportResponse:
    """Parse CSV bytes into columns and rows.

    - `has_header` True: the first non-empty record is the column names.
    - `has_header` False: columns are generated as `col_1..col_n`.
    - Rows shorter than the column count get ``""`` for missing cells;
      rows longer than it are silently truncated.
    """
    text = decode(content, encoding)
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    # Drop fully-blank records (e.g. trailing empty lines).
    records = [row for row in reader if any(cell.strip() for cell in row)]

    if has_header and records:
        columns = [c.strip() for c in records[0]] if records[0] else []
        data = records[1:]
    else:
        width = max((len(r) for r in records), default=0)
        columns = [f"col_{i + 1}" for i in range(width)]
        data = records

    rows: list[dict] = []
    for i, record in enumerate(data, start=1):
        row: dict = {"id": str(i)}
        for j, col in enumerate(columns):
            row[col] = record[j] if j < len(record) else ""
        rows.append(row)

    return CsvImportResponse(columns=columns, rows=rows)


def detect_encoding(content: bytes) -> str:
    """A small heuristic: try utf-8, then gbk, then fall back to latin-1."""
    for enc in ("utf-8", "gbk", "latin-1"):
        try:
            content.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "utf-8"
